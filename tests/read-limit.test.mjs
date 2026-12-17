// AI에게 돌려주는 결과 글의 상한(24,000자)과 Claude Code 열기의 앱 몫(읽기 도구 목록·첫 부탁·메뉴·단추).
// Claude Code는 기본 25,000토큰을 넘는 도구 결과를 통째로 버리므로, 길면 줄 경계에서 자르고 이어 읽는 법을 알려 줘야 한다.
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import { spawnSync } from "node:child_process";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { READ_LIMIT, readRange } from "../desktop/xlsx/read.js";
import { parseRangeA1 as parseRange } from "../desktop/xlsx/formula/refs.js";
import { capOutput } from "../desktop/mcp/sheetTools.mjs";

const require = createRequire(import.meta.url);
const { createServer, TOOLS } = require("../desktop/mcp/server.cjs");

const tempDir = (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wesheet-limit-"));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  return dir;
};

/** 행마다 긴 글이 든 시트: rows행 × 4열, 칸마다 length자 */
const longBook = (rows, length = 120) => {
  const wb = createBlankWorkbook();
  const values = Array.from({ length: rows }, (_, row) => Array.from({ length: 4 }, (_, col) => `${row + 1}행${col + 1}열 ${"가".repeat(length)}`));
  runCommand(wb, "write_values", { start: "A1", values });
  return wb;
};

const serverFor = (t, files) => {
  const root = tempDir(t);
  const userDataDir = path.join(root, "user");
  const docs = path.join(root, "docs");
  fs.mkdirSync(userDataDir);
  fs.mkdirSync(docs);
  fs.writeFileSync(path.join(userDataDir, "settings.json"), JSON.stringify({ aiFolders: [docs] }));
  for (const [name, bytes] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(docs, name)), { recursive: true });
    fs.writeFileSync(path.join(docs, name), bytes);
  }
  const messages = [];
  const server = createServer({ userDataDir, live: false, write: (message) => messages.push(message) });
  let id = 0;
  const call = async (name, args = {}) => {
    id += 1;
    await server.handle({ jsonrpc: "2.0", id, method: "tools/call", params: { name, arguments: args } });
    const result = messages.find((message) => message.id === id).result;
    assert.equal(!!result.isError, false, result.content[0].text);
    return result.content[0].text;
  };
  return { docs, call };
};

test("범위 읽기: 글이 많으면 행 경계에서 멈추고, 알려 준 range로 이어 읽으면 빠지는 행이 없다", () => {
  const wb = longBook(400);
  const sheet = wb.worksheets[0];
  const seen = new Set();
  let range = sheet.usedRange();
  let pages = 0;
  while (range) {
    const { text } = readRange(wb, sheet, range, { maxCells: 5000 });
    assert.ok(text.length <= READ_LIMIT, `${text.length}자`);
    for (const [, row] of text.matchAll(/^(\d+) \| /gm)) {
      assert.ok(!seen.has(row), `${row}행을 두 번 읽음`);
      seen.add(row);
    }
    const next = text.match(/이어서 읽으려면 range: "([^"]+)"/);
    if (next) assert.match(text, /글이 많아 \d+행까지만 읽었어요/);
    range = next ? parseRange(next[1]) : null;
    pages += 1;
    assert.ok(pages < 50);
  }
  assert.ok(pages > 1, "한 번에 다 읽지 않았다");
  assert.equal(seen.size, 400);
});

test("범위 읽기: 한 행이 한도를 넘으면 들어가는 열까지 주고 나머지 열 범위를 알려 준다. 긴 칸은 앞부분만", () => {
  const wb = createBlankWorkbook();
  runCommand(wb, "write_values", { start: "A1", values: [Array.from({ length: 30 }, (_, col) => `${col}:${"나".repeat(5000)}`)] });
  const sheet = wb.worksheets[0];
  const { text } = readRange(wb, sheet, sheet.usedRange());
  assert.ok(text.length <= READ_LIMIT, `${text.length}자`);
  assert.match(text, /5,002자 중 앞부분/);
  assert.match(text, /1행은 [A-Z]+열까지만 읽었어요\. 나머지 열은 range: "[A-Z]+1:AD1"/);
});

test("결과 상한: 24,000자를 넘으면 줄 경계에서 자르고 좁히는 법을 알린다. 짧으면 그대로", () => {
  assert.equal(capOutput("짧은 글", "read_range"), "짧은 글");
  const long = Array.from({ length: 3000 }, (_, i) => `${i}번째 줄 ${"x".repeat(20)}`).join("\n");
  const cut = capOutput(long, "list_workbooks");
  assert.ok(cut.length <= READ_LIMIT, `${cut.length}자`);
  assert.match(cut, /folder에 하위 폴더를 주어 좁혀 주세요/);
  const kept = cut.split("\n\n(결과가")[0].split("\n");
  assert.equal(kept.at(-1), long.split("\n")[kept.length - 1], "마지막 줄이 중간에서 잘리지 않는다");
  // 줄 바꿈 없는 아주 긴 한 줄도 한도 안으로
  assert.ok(capOutput("y".repeat(100_000)).length <= READ_LIMIT);
});

test("MCP: 큰 시트를 read_range·describe_sheet·find_cells로 읽어도 24,000자를 넘지 않는다", async (t) => {
  const { call } = serverFor(t, { "큰 시트.xlsx": saveWorkbook(longBook(600), "xlsx") });
  const read = await call("read_range", { path: "큰 시트.xlsx", max_cells: 5000 });
  assert.ok(read.length <= READ_LIMIT, `read_range ${read.length}자`);
  assert.match(read, /이어서 읽으려면 range: "A\d+:D600"/);
  const described = await call("describe_sheet", { path: "큰 시트.xlsx" });
  assert.ok(described.length <= READ_LIMIT, `describe_sheet ${described.length}자`);
  const found = await call("find_cells", { path: "큰 시트.xlsx", query: "가가가", limit: 600 });
  assert.ok(found.length <= READ_LIMIT, `find_cells ${found.length}자`);
});

test("MCP: 시트 파일이 아주 많은 폴더도 list_workbooks 결과가 24,000자를 넘지 않고 좁히는 법을 알린다", async (t) => {
  const files = {};
  for (let i = 0; i < 500; i += 1) files[path.join(`아주 긴 하위 폴더 이름 ${i % 7}`, `분기별 매출 정리 파일 — 영업 본부 지역별 실적과 다음 분기 목표 ${String(i).padStart(3, "0")}.csv`)] = "a,b\n1,2\n";
  const { call } = serverFor(t, files);
  const listed = await call("list_workbooks");
  assert.ok(listed.length <= READ_LIMIT, `${listed.length}자`);
  assert.match(listed, /folder에 하위 폴더를 주어 좁혀 주세요/);
});

test("Claude Code 열기: 읽기 도구는 readOnlyHint가 참인 것만, 첫 부탁이 부르는 도구는 그 안에 있다", () => {
  const readOnly = TOOLS.filter((tool) => tool.annotations?.readOnlyHint === true).map((tool) => tool.name);
  assert.ok(readOnly.includes("get_open_workbooks"));
  for (const name of ["write_values", "write_formulas", "clear_range", "delete_sheet", "save_workbook", "request_folder_access", "create_workbook"]) assert.ok(!readOnly.includes(name), name);
  const main = fs.readFileSync(new URL("../desktop/main/main.cjs", import.meta.url), "utf8");
  const prompt = main.match(/const CLAUDE_CODE_PROMPT = "([^"]+)"/)[1];
  const called = [...prompt.matchAll(/\(([a-z_]+)\)/g)].map((match) => match[1]);
  assert.deepEqual(called, ["get_open_workbooks"], "앱에 열린 파일만 확인한다 (내용을 읽지 않는다)");
  const actions = main.match(/if \(\[("connectClaude"[^\n]+)\]\.includes\(action\)/)?.[1];
  assert.ok(actions, "AI 패널의 메뉴 동작을 받는다");
  for (const action of ["connectClaude", "connectChatGPT", "connectClaudeCode", "openClaudeCode", "connectCodex", "openCodex", "chooseAiFolders"]) assert.ok(JSON.parse(`[${actions}]`).includes(action), action);
  assert.match(main, /openClaudeCode,\n/);
});

test("Claude Code 열기: 메뉴는 연결 바로 다음 줄, AI 패널에도 단추가 있다", () => {
  const menu = fs.readFileSync(new URL("../desktop/main/menu.cjs", import.meta.url), "utf8");
  assert.match(menu, /click: actions\.connectClaudeCode \},\n\s+\{ label: "Claude Code 열기", click: actions\.openClaudeCode \},/);
  const panel = fs.readFileSync(new URL("../desktop/renderer/components/AiPanel.jsx", import.meta.url), "utf8");
  assert.ok((panel.match(/onConnect\("openClaudeCode"\)/g) || []).length >= 1);
});

test("MCP 서버 파일은 require로 읽어도 서버를 돌리지 않는다 (main이 TOOLS만 읽는다)", () => {
  // 서버가 돌면 표준 입력을 기다리며 끝나지 않는다. 바로 끝나고 아무것도 쓰지 않아야 한다
  const server = fileURLToPath(new URL("../desktop/mcp/server.cjs", import.meta.url));
  const result = spawnSync(process.execPath, ["-e", `const s = require(${JSON.stringify(server)}); console.log(Array.isArray(s.TOOLS))`], { encoding: "utf8", timeout: 10_000, input: "" });
  assert.equal(result.status, 0, result.stderr);
  assert.equal(result.stdout.trim(), "true");
});
