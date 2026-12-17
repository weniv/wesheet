// AI가 볼 폴더 허락 요청(main/folderAccess.cjs, MCP request_folder_access), 웹판의 PC 설치형 안내, AI 통로 보안.
// (예전 tests/claude-code.test.mjs에 함께 있던 앱 몫 시험. Claude Code 연결 시험은 가족 앱 공통 tests/claude-code.test.mjs로 옮겼다)
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import { createRequire } from "node:module";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";

const require = createRequire(import.meta.url);
const { requestFolderAccess, folderOfRequest } = require("../desktop/main/folderAccess.cjs");
const { createServer, TOOLS } = require("../desktop/mcp/server.cjs");
const { startBridge } = require("../desktop/main/aiBridge.cjs");

const tempDir = (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wesheet-ai-"));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  return dir;
};

test("폴더 허락 요청: 이미 볼 수 있으면 묻지 않고, [허락]을 눌러야만 더한다", async (t) => {
  const dir = tempDir(t);
  const seen = path.join(dir, "본 폴더");
  const other = path.join(dir, "다른 폴더");
  fs.mkdirSync(path.join(seen, "안쪽"), { recursive: true });
  fs.mkdirSync(other);
  fs.writeFileSync(path.join(other, "a.xlsx"), "");
  let folders = [seen];
  const asked = [];
  const env = (answer) => ({
    getFolders: () => folders,
    setFolders: (list) => {
      folders = list;
    },
    ask: async (question) => {
      asked.push(question);
      return answer;
    },
  });
  assert.deepEqual(await requestFolderAccess({ path: path.join(seen, "안쪽"), ...env(true) }), { status: "already", folder: path.join(seen, "안쪽") });
  assert.equal(asked.length, 0, "이미 볼 수 있으면 묻지 않는다");
  // 거절
  assert.deepEqual(await requestFolderAccess({ path: path.join(other, "a.xlsx"), reason: "견적서를 고치려고", ...env(false) }), { status: "denied", folder: other });
  assert.deepEqual(folders, [seen], "거절하면 그대로");
  assert.deepEqual(asked[0], { folder: other, reason: "견적서를 고치려고" }, "파일 경로를 주면 그 폴더를 묻는다");
  // 확인 창이 true 말고 다른 것을 돌려줘도 더하지 않는다
  assert.equal((await requestFolderAccess({ path: other, ...env(1) })).status, "denied");
  // 허락
  assert.deepEqual(await requestFolderAccess({ path: other, ...env(true) }), { status: "granted", folder: other });
  assert.deepEqual(folders, [seen, other]);
  // 아직 없는 시트 파일 이름은 그 폴더를, 없는 폴더·상대 경로는 거절
  assert.equal(folderOfRequest(path.join(other, "새 파일.xlsx")), other);
  assert.throws(() => folderOfRequest(path.join(dir, "없는 폴더")), /그런 폴더가 없어요/);
  assert.throws(() => folderOfRequest("상대/경로"), /절대 경로/);
});

const sampleBytes = () => {
  const wb = createBlankWorkbook();
  runCommand(wb, "write_values", { start: "A1", values: [["이름", "점수"], ["김하늘", 90]] });
  return saveWorkbook(wb, "xlsx");
};

test("MCP: 폴더 밖 오류에 등록 방법과 request_folder_access를 알려 주고, 앱 창에서 허락하면 바로 다룬다", async (t) => {
  const root = tempDir(t);
  const userDataDir = path.join(root, "user");
  const docs = path.join(root, "docs");
  const outside = path.join(root, "바깥");
  for (const folder of [userDataDir, docs, outside]) fs.mkdirSync(folder);
  const settingsFile = path.join(userDataDir, "settings.json");
  fs.writeFileSync(settingsFile, JSON.stringify({ aiFolders: [docs] }));
  fs.writeFileSync(path.join(outside, "견적.xlsx"), sampleBytes());
  assert.ok(TOOLS.some((tool) => tool.name === "request_folder_access"), "도구 목록에 있다");

  const messages = [];
  const server = createServer({ userDataDir, live: true, write: (message) => messages.push(message) });
  let id = 0;
  const call = async (name, args = {}) => {
    id += 1;
    await server.handle({ jsonrpc: "2.0", id, method: "tools/call", params: { name, arguments: args } });
    const result = messages.find((message) => message.id === id).result;
    return { text: result.content[0].text, error: !!result.isError };
  };
  await server.handle({ jsonrpc: "2.0", id: 900, method: "initialize", params: {} });
  assert.match(messages.find((message) => message.id === 900).result.instructions, /request_folder_access/);

  const file = path.join(outside, "견적.xlsx");
  const denied = await call("read_range", { path: file });
  assert.equal(denied.error, true);
  assert.match(denied.text, /AI가 볼 수 있는 폴더 밖/);
  assert.match(denied.text, /request_folder_access/);
  assert.match(denied.text, /메뉴 AI → 'AI가 볼 폴더…'/);

  // 앱이 꺼져 있으면 허락을 물을 수 없다고 알린다 (앱을 몰래 켜지 않는다)
  const off = await call("request_folder_access", { path: file });
  assert.equal(off.error, true);
  assert.match(off.text, /꺼져 있어/);
  assert.match((await call("request_folder_access", { path: path.join(docs, "x.xlsx") })).text, /이미 볼 수 있어요/);

  // 가짜 앱: main.cjs와 같은 requestFolderAccess, 확인 창 대신 정해 둔 답
  const answers = [false, true];
  const questions = [];
  const bridge = startBridge({
    userDataDir,
    version: "test",
    handlers: {
      ping: async () => ({ version: "test" }),
      list: async () => [],
      requestFolder: ({ path: target, reason }) =>
        requestFolderAccess({
          path: target,
          reason,
          getFolders: () => JSON.parse(fs.readFileSync(settingsFile, "utf8")).aiFolders,
          setFolders: (aiFolders) => fs.writeFileSync(settingsFile, JSON.stringify({ aiFolders })),
          ask: async (question) => {
            questions.push(question);
            return answers.shift();
          },
        }),
    },
  });
  t.after(() => bridge.stop());
  for (let i = 0; i < 100 && !fs.existsSync(path.join(userDataDir, "ai-session.json")); i += 1) await new Promise((resolve) => setTimeout(resolve, 20));

  const no = await call("request_folder_access", { path: file, reason: "견적서 합계를 고치려고" });
  assert.equal(no.error, false, no.text);
  assert.match(no.text, /거절했어요/);
  assert.deepEqual(questions[0], { folder: outside, reason: "견적서 합계를 고치려고" });
  assert.deepEqual(JSON.parse(fs.readFileSync(settingsFile, "utf8")).aiFolders, [docs], "거절하면 더하지 않는다");

  const yes = await call("request_folder_access", { path: file });
  assert.match(yes.text, /허락했어요/);
  assert.deepEqual(JSON.parse(fs.readFileSync(settingsFile, "utf8")).aiFolders, [docs, outside]);
  const now = await call("describe_sheet", { path: file });
  assert.equal(now.error, false, now.text);
  assert.match(now.text, /점수/);
  assert.match((await call("request_folder_access", { path: outside })).text, /이미 볼 수 있어요/);
  assert.equal(questions.length, 2, "이미 볼 수 있으면 다시 묻지 않는다");
});

test("고침: 웹판에서 AI 패널의 'Claude Code에 연결'·'Claude Code 열기'를 누르면 PC 설치형 안내 (예전에는 아무 일도 없었다)", async () => {
  const { desktopOnlyLabel } = await import("../web/client/host/desktopOnly.js");
  assert.equal(desktopOnlyLabel("connectClaudeCode"), "Claude Code 연결");
  assert.equal(desktopOnlyLabel("openClaudeCode"), "Claude Code 열기");
  assert.equal(desktopOnlyLabel("connectClaude"), "Claude Desktop 연결");
  assert.equal(desktopOnlyLabel("connectChatGPT"), "ChatGPT Desktop 연결");
  assert.equal(desktopOnlyLabel("toString"), null);
  // 화면의 AI 패널에 있는 연결 단추는 모두 웹판에서 안내가 뜬다
  const panel = await import("node:fs").then((fs) => fs.readFileSync(new URL("../desktop/renderer/components/AiPanel.jsx", import.meta.url), "utf8"));
  for (const [, action] of panel.matchAll(/onConnect\("(\w+)"\)/g)) assert.ok(desktopOnlyLabel(action), action);
});

test("보안: AI 통로 이름은 켤 때마다 바뀌고(미리 짐작할 수 없게), 통로를 연 뒤에만 열쇠를 적는다", async (t) => {
  const { pipePath } = require("../desktop/main/aiBridge.cjs");
  const dir = tempDir(t);
  const a = pipePath(dir);
  const b = pipePath(dir);
  // Windows 파이프 이름은 누구나 먼저 만들 수 있어 무작위 값을 붙인다. Mac·Linux는 사용자 폴더 안의 소켓 파일이라 그대로 둔다
  if (process.platform === "win32") {
    assert.notEqual(a, b, "무작위 값");
    assert.match(a, /pipe.wesheet-[0-9a-f]{12}-[0-9a-f]{16}$/);
  } else assert.equal(a, path.join(dir, "ai.sock"));
  const sessionFile = path.join(dir, "ai-session.json");
  const bridge = startBridge({ userDataDir: dir, version: "test", handlers: { ping: async () => ({}) } });
  t.after(() => bridge.stop());
  bridge.setDocuments([{ tab: 1, path: "x.xlsx" }]);
  assert.equal(fs.existsSync(sessionFile), false, "아직 통로를 열기 전에는 적지 않는다");
  for (let i = 0; i < 100 && !fs.existsSync(sessionFile); i += 1) await new Promise((resolve) => setTimeout(resolve, 20));
  const session = JSON.parse(fs.readFileSync(sessionFile, "utf8"));
  assert.deepEqual(session.documents, [{ tab: 1, path: "x.xlsx" }]);
  const { callApp } = await import("../desktop/mcp/bridge.mjs");
  assert.deepEqual(await callApp(session, "ping"), {}, "적힌 통로가 실제로 열려 있다");
});
