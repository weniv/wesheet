require("./smoke-errors.cjs");
// Electron 안에서 도는 점검 (scripts/smoke.mjs가 띄운다).
// 임시 사용자 폴더에서 시트 파일을 만들어 열고, 사람처럼 키보드로 치고, MCP 서버(AI 연결)로 고친 뒤 저장해 다시 읽어 본다.
// 끝으로 AI → Claude Code 열기를 claude가 없는 환경에서 눌러 등록 요청이 복사되는지 본다 (실제 claude·터미널은 부르지 않는다).
// WESHEET_SMOKE_SHOT에 경로를 주면 화면을 PNG로 남긴다.
const { app, BrowserWindow, Menu, clipboard, dialog, shell, webContents } = require("electron");
const { spawn } = require("node:child_process");
const fs = require("node:fs");
const path = require("node:path");
const { pathToFileURL } = require("node:url");
const assert = require("node:assert/strict");

const root = process.env.WESHEET_SMOKE_ROOT;
const appDir = process.env.WESHEET_SMOKE_APP;
if (!root || !appDir) throw new Error("Run npm run smoke.");
const userData = path.join(root, "user-data");
const docs = path.join(root, "docs");
fs.mkdirSync(userData, { recursive: true });
fs.mkdirSync(docs, { recursive: true });
fs.writeFileSync(path.join(userData, "settings.json"), JSON.stringify({ aiFolders: [docs] }));
process.env.WESHEET_USER_DATA = userData;
process.env.WESHEET_SMOKE = "1";
process.env.CODEX_HOME = path.join(root, "codex");
app.setPath("userData", userData);
app.setAppPath(appDir);
app.commandLine.appendSwitch("disable-features", "CalculateNativeWinOcclusion");

const failures = [];
app.on("web-contents-created", (_event, contents) => {
  contents.on("console-message", (event) => {
    if (event.level === "error" && !/Autofill/.test(event.message)) failures.push(event.message);
  });
  contents.on("render-process-gone", (_event, details) => failures.push(JSON.stringify(details)));
});
dialog.showMessageBox = async (_win, options) => {
  const value = options || _win;
  if (value.type === "error") failures.push(`${value.message} ${value.detail || ""}`);
  // Claude Code를 못 찾았을 때는 [등록 요청 복사]를 누른다 ([설치 안내 열기]로 브라우저를 띄우지 않게)
  if (value.buttons?.[0] === "등록 요청 복사") return { response: 0 };
  return { response: 1 };
};
// 클립보드와 바깥 주소 열기는 점검 안에서만 본다
const copied = [];
clipboard.writeText = (text) => copied.push(text);
shell.openExternal = async (url) => failures.push(`바깥 주소를 열려고 함: ${url}`);

const waitFor = async (fn, label, ms = 30000) => {
  const deadline = Date.now() + ms;
  while (Date.now() < deadline) {
    const value = await fn().catch(() => null);
    if (value) return value;
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  throw new Error(`Smoke test timed out: ${label}`);
};
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

/** MCP 서버를 AI 앱처럼 띄운다 (실행 파일을 Node 모드로) */
const startMcp = () => {
  const env = { ...process.env, ELECTRON_RUN_AS_NODE: "1" };
  const child = spawn(process.execPath, [path.join(appDir, "desktop/mcp/server.cjs").replace(/app\.asar(?=[\\/])/, "app.asar.unpacked"), "--user-data", userData], {
    env,
    stdio: ["pipe", "pipe", "inherit"],
  });
  let buffer = "";
  const waiting = new Map();
  child.stdout.setEncoding("utf8");
  child.stdout.on("data", (chunk) => {
    buffer += chunk;
    let index = buffer.indexOf("\n");
    while (index >= 0) {
      const message = JSON.parse(buffer.slice(0, index));
      buffer = buffer.slice(index + 1);
      index = buffer.indexOf("\n");
      waiting.get(message.id)?.(message);
    }
  });
  let id = 0;
  const call = (method, params) =>
    new Promise((resolve) => {
      id += 1;
      waiting.set(id, resolve);
      child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", id, method, params })}\n`);
    });
  const tool = async (name, args) => {
    const response = await call("tools/call", { name, arguments: args });
    const text = response.result?.content?.[0]?.text || JSON.stringify(response.error);
    if (response.result?.isError) throw new Error(`${name}: ${text}`);
    return text;
  };
  return { call, tool, stop: () => child.kill() };
};

const engine = (name) => import(pathToFileURL(path.join(appDir, "desktop/xlsx", name)).href);

require(path.join(appDir, "desktop/main/main.cjs"));

(async () => {
  const [{ createBlankWorkbook }, { runCommand }, { openWorkbook, saveWorkbook }] = await Promise.all([engine("blank.js"), engine("commands.js"), engine("io.js")]);
  const file = path.join(docs, "점검.xlsx");
  const wb = createBlankWorkbook();
  runCommand(wb, "write_values", { start: "A1", values: [["이름", "부서", "점수"], ["김하늘", "교육", 90], ["이바다", "개발", 75], ["박들판", "교육", 82]] });
  runCommand(wb, "format_range", { range: "A1:C1", bold: true, fill_color: "#EEF2F7", border: "bottom" });
  runCommand(wb, "freeze_panes", { cell: "A2" });
  fs.writeFileSync(file, saveWorkbook(wb, "xlsx"));
  await app.whenReady();

  let mcp = null;
  try {
    const start = await waitFor(async () => {
      const contents = webContents.getAllWebContents().find((item) => /index\.html/.test(item.getURL()));
      return contents && (await contents.executeJavaScript("!!document.querySelector('.start')")) ? contents : null;
    }, "시작 화면");
    await start.executeJavaScript(`window.wsheet.openPaths([${JSON.stringify(file)}])`);
    const view = await waitFor(async () => ((await start.executeJavaScript("!!document.querySelector('.grid .cell') && !!window.__sheetDoc")) ? start : null), "표 화면");
    assert.match(await view.executeJavaScript("document.querySelector('.grid').innerText"), /김하늘/);

    // 사람처럼 친다: A5로 가서 "최구름" Tab "영업" Tab "68" Enter
    view.focus();
    await view.executeJavaScript("document.querySelector('.cell-editor').focus()");
    const key = (keyCode, modifiers = []) => {
      view.sendInputEvent({ type: "keyDown", keyCode, modifiers });
      view.sendInputEvent({ type: "keyUp", keyCode, modifiers });
    };
    const type = (text) => {
      for (const ch of text) view.sendInputEvent({ type: "char", keyCode: ch });
    };
    for (let i = 0; i < 4; i += 1) key("Down");
    await sleep(100);
    type("최구름");
    key("Tab");
    type("영업");
    key("Tab");
    type("68");
    key("Return");
    await sleep(200);
    const typed = await view.executeJavaScript("[0,1,2].map((c) => window.__sheetDoc.wb.worksheets[0].value(4, c))");
    assert.deepEqual(typed, ["최구름", "영업", 68]);
    // 되돌리기와 다시 실행 (Ctrl+Z, Ctrl+Y)
    key("Z", ["control"]);
    await sleep(100);
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(4, 2)"), null);
    key("Y", ["control"]);
    await sleep(100);
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(4, 2)"), 68);

    // AI 연결: MCP 서버 → 앱 통로 → 열린 파일을 그 자리에서 고친다
    mcp = startMcp();
    const init = await mcp.call("initialize", { protocolVersion: "2025-06-18" });
    assert.equal(init.result.serverInfo.name, "wesheet");
    assert.match(await mcp.tool("get_open_workbooks", {}), /점검\.xlsx.*지금 보는 시트 'Sheet1'.*저장하지 않은/);
    assert.match(await mcp.tool("read_range", { path: "점검.xlsx" }), /5 \| 최구름 \| 영업 \| 68/, "저장 안 한 내용까지 읽는다");
    const written = await mcp.tool("write_formulas", { path: "점검.xlsx", cells: [{ cell: "C7", formula: "=AVERAGE(C2:C5)" }] });
    assert.match(written, /C7=78\.75/);
    assert.match(written, /탭에서 바로 고쳤어요/);
    await waitFor(async () => (await view.executeJavaScript("document.querySelectorAll('.ai-flash-cells').length")) > 0 || null, "AI가 고친 칸 표시", 3000);
    assert.match(await mcp.tool("sort_range", { path: "점검.xlsx", range: "A1:C5", by: [{ column: "C", order: "desc" }], has_header: true }), /정렬했어요/);
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(1, 0)"), "김하늘");
    const blocked = await mcp.call("tools/call", { name: "write_formulas", arguments: { path: "점검.xlsx", cells: [{ cell: "D2", formula: '=WEBSERVICE("http://x")' }] } });
    assert.equal(blocked.result.isError, true);
    // 폴더 밖 파일: 오류에 등록 방법을 알리고, request_folder_access는 앱 확인 창을 띄운다 (점검의 확인 창은 늘 '거절')
    const outsideDir = path.join(root, "바깥 폴더");
    fs.mkdirSync(outsideDir, { recursive: true });
    const outsideFile = path.join(outsideDir, "남의 파일.xlsx");
    fs.writeFileSync(outsideFile, saveWorkbook(createBlankWorkbook(), "xlsx"));
    const outside = await mcp.call("tools/call", { name: "read_range", arguments: { path: outsideFile } });
    assert.match(outside.result.content[0].text, /request_folder_access/);
    assert.match(await mcp.tool("request_folder_access", { path: outsideFile, reason: "점검" }), /거절했어요/);
    assert.deepEqual(JSON.parse(fs.readFileSync(path.join(userData, "settings.json"), "utf8")).aiFolders, [docs], "거절하면 더하지 않는다");

    // 끌어서 채우기: AI가 E1:E2에 1, 2를 쓰고(그 범위가 골라진다), 채우기 핸들을 6행까지 끈다 → 3, 4, 5, 6
    await mcp.tool("write_values", { path: "점검.xlsx", start: "E1", values: [[1], [2]] });
    await sleep(300);
    const handle = await waitFor(() => view.executeJavaScript("(() => { const box = document.querySelector('.fill-handle')?.getBoundingClientRect(); return box ? { x: box.x + box.width / 2, y: box.y + box.height / 2 } : null; })()"), "채우기 핸들", 3000);
    const row6 = await view.executeJavaScript("(() => { const head = [...document.querySelectorAll('.head.row')].find((item) => item.textContent === '6').getBoundingClientRect(); return head.y + head.height / 2; })()");
    const mouse = (type, x, y) => view.sendInputEvent({ type, x: Math.round(x), y: Math.round(y), button: "left", clickCount: 1, ...(type === "mouseMove" ? { modifiers: ["leftButtonDown"] } : {}) });
    mouse("mouseDown", handle.x, handle.y);
    mouse("mouseMove", handle.x, (handle.y + row6) / 2);
    mouse("mouseMove", handle.x, row6);
    await sleep(100);
    assert.equal(await view.executeJavaScript("!!document.querySelector('.fill-preview')"), true, "끄는 동안 점선");
    mouse("mouseUp", handle.x, row6);
    await sleep(200);
    assert.deepEqual(await view.executeJavaScript("[0,1,2,3,4,5].map((r) => window.__sheetDoc.wb.worksheets[0].value(r, 4))"), [1, 2, 3, 4, 5, 6]);
    key("Z", ["control"]);
    await sleep(100);
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(2, 4)"), null, "되돌리기 한 번");

    // 수식을 치는 중에 칸을 누르면 주소가 들어간다: G2에서 "=" → C2 누르기 → "+" → ←(B2를 가리킴) → Enter
    await view.executeJavaScript("document.querySelector('.cell-editor').focus()");
    key("Home", ["control"]);
    for (let i = 0; i < 6; i += 1) key("Right");
    await sleep(100);
    // 진단: 수식 가리키기 동안 받은 키·조합 이벤트를 적어 둔다 (Mac CI에서 ←가 커서만 옮기던 문제)
    await view.executeJavaScript("window.__keyLog = []; for (const name of ['keydown', 'compositionstart', 'compositionend', 'beforeinput', 'input']) window.addEventListener(name, (e) => window.__keyLog.push([name, e.key ?? e.inputType ?? e.data, e.isComposing, e.defaultPrevented, e.target?.selectionStart]))");
    type("=");
    await sleep(100);
    const center = (selector, text) =>
      view.executeJavaScript(`(() => { const box = [...document.querySelectorAll(${JSON.stringify(selector)})].find((item) => item.textContent === ${JSON.stringify(text)}).getBoundingClientRect(); return box.${selector.includes("col") ? "x + box.width / 2" : "y + box.height / 2"}; })()`);
    const cx = await center(".head.col", "C");
    const cy = await center(".head.row", "2");
    mouse("mouseDown", cx, cy);
    mouse("mouseUp", cx, cy);
    await sleep(100);
    type("+");
    await waitFor(() => view.executeJavaScript("document.querySelector('.cell-editor')?.value === '=C2+'"), "\"+\" 입력", 3000);
    await sleep(100);
    key("Left");
    // 느린 기계(Mac CI)에서도 기다렸다 본다. 실패하면 편집 상태를 함께 남긴다
    const pointed = await waitFor(() => view.executeJavaScript("document.querySelector('.cell-editor')?.value === '=C2+F2'"), "", 3000).catch(() => false);
    if (!pointed) {
      const state = await view.executeJavaScript("(() => { const el = document.querySelector('.cell-editor'); const a = document.activeElement; return JSON.stringify({ value: el?.value, caret: el?.selectionStart, active: a && (a.className || a.tagName), g2: window.__sheetDoc.wb.worksheets[0].cell(1, 6), platform: navigator.platform, log: window.__keyLog }); })()");
      assert.fail(`← 는 G2 왼쪽 F2를 가리킨다 (${state})`);
    }
    // 편집 상자 안을 누르면 커서만 옮기고 주소를 넣지 않는다
    const editorBox = await view.executeJavaScript("(() => { const b = document.querySelector('.cell-editor').getBoundingClientRect(); return { x: b.x + 6, y: b.y + b.height / 2 }; })()");
    mouse("mouseDown", editorBox.x, editorBox.y);
    mouse("mouseUp", editorBox.x, editorBox.y);
    await sleep(100);
    assert.equal(await view.executeJavaScript("document.querySelector('.cell-editor').value"), "=C2+F2", "편집 상자 안 누르기");
    key("End");
    key("Left");
    key("Left");
    key("Left");
    key("Left");
    await sleep(100);
    key("Return");
    await sleep(200);
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].cell(1, 6).f"), "C2+B2");
    key("Z", ["control"]);
    await sleep(100);

    // 손 편집 기본기 (Electron에서만 다른 길): 오른쪽 클릭 메뉴의 복사·'값만 붙여넣기'는 api.clipboard → main의 webContents.copy()/paste()로
    // 시스템 클립보드를 쓰고 읽는다 (화면의 execCommand("paste")는 막혀 있다). 도구 막대를 마우스로 누른 뒤에도 키보드가 표로 돌아온다
    const cellAt = async (col, row) => ({ x: await center(".head.col", col), y: await center(".head.row", row) });
    const clickAt = async ({ x, y }, button = "left") => {
      view.sendInputEvent({ type: "mouseDown", x: Math.round(x), y: Math.round(y), button, clickCount: 1 });
      view.sendInputEvent({ type: "mouseUp", x: Math.round(x), y: Math.round(y), button, clickCount: 1 });
      await sleep(150);
    };
    const boxOf = (selector) => view.executeJavaScript(`(() => { const b = [...document.querySelectorAll(${JSON.stringify(selector)})].pop().getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; })()`);
    await clickAt(await cellAt("C", "7"), "right");
    await waitFor(() => view.executeJavaScript("!!document.querySelector('.context-menu')"), "오른쪽 클릭 메뉴", 3000);
    await view.executeJavaScript("[...document.querySelectorAll('.context-menu [role=menuitem]')].find((item) => item.textContent.startsWith('복사')).setAttribute('data-smoke', 'copy')");
    await clickAt(await boxOf(".context-menu [data-smoke=copy]"));
    await clickAt(await cellAt("F", "7"), "right");
    await waitFor(() => view.executeJavaScript("!!document.querySelector('.context-menu')"), "오른쪽 클릭 메뉴", 3000);
    await view.executeJavaScript("[...document.querySelectorAll('.context-menu [role=menuitem]')].find((item) => item.textContent.startsWith('값만 붙여넣기')).setAttribute('data-smoke', 'values')");
    await clickAt(await boxOf(".context-menu [data-smoke=values]"));
    await waitFor(() => view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(6, 5) === 78.75"), "값만 붙여넣기", 3000).catch(async (error) => {
      throw new Error(`${error.message} ${await view.executeJavaScript("JSON.stringify({ notice: document.querySelector('.notice')?.textContent, f7: window.__sheetDoc.wb.worksheets[0].cell(6, 5), active: document.activeElement?.className })")}`);
    });
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].cell(6, 5).f"), null, "수식이 아니라 계산한 값");
    await clickAt(await boxOf('[aria-label="굵게 (Ctrl+B)"]'));
    key("Down");
    await sleep(150);
    assert.equal(await view.executeJavaScript("document.querySelector('.name-box').value"), "F8", "도구 막대를 누른 뒤 방향키가 표로 간다");
    key("Z", ["control"]);
    key("Z", ["control"]);
    await sleep(150);
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(6, 5)"), null, "붙여넣기와 굵게가 실행 취소 한 단계씩");
    // 칸을 고치는 중 글 상자를 오른쪽 클릭 → 붙여넣기: 칸 전체가 아니라 친 글의 커서 자리에 (편집은 이어 간다)
    await clickAt(await cellAt("F", "8"));
    type("ab");
    await sleep(100);
    await clickAt(await boxOf(".cell-editor"), "right");
    await waitFor(() => view.executeJavaScript("[...document.querySelectorAll('.context-menu [role=menuitem]')].length === 3 || null"), "글 편집 메뉴", 3000);
    await view.executeJavaScript("[...document.querySelectorAll('.context-menu [role=menuitem]')].find((item) => item.textContent.startsWith('붙여넣기')).setAttribute('data-smoke', 'text-paste')");
    await clickAt(await boxOf(".context-menu [data-smoke=text-paste]"));
    await waitFor(() => view.executeJavaScript("/78\\.75/.test(document.querySelector('.cell-editor').value) || null"), "편집 중 붙여넣기", 3000);
    assert.equal(await view.executeJavaScript("document.querySelector('.cell-editor').classList.contains('is-editing')"), true, "편집을 이어 간다");
    assert.equal(await view.executeJavaScript("window.__sheetDoc.wb.worksheets[0].value(7, 5)"), null, "아직 칸에 넣지 않았다");
    key("Escape");
    await sleep(100);

    // 자동 필터: A1에서 Ctrl+Shift+L로 켜고, 부서 단추를 눌러 '교육'만 고른다
    await view.executeJavaScript("document.querySelector('.cell-editor').focus()");
    key("Home", ["control"]);
    key("Up");
    await sleep(100);
    key("L", ["control", "shift"]);
    await waitFor(async () => (await view.executeJavaScript("document.querySelectorAll('.filter-button').length")) === 3 || null, "필터 단추", 3000);
    await view.executeJavaScript(`document.querySelector('.filter-button[data-filter="sheet|1"]').click()`);
    await waitFor(() => view.executeJavaScript("!!document.querySelector('.filter-menu')"), "필터 메뉴", 3000);
    assert.match(await view.executeJavaScript("document.querySelector('.filter-list').innerText"), /개발[\s\S]*교육[\s\S]*영업/);
    await view.executeJavaScript(
      "[...document.querySelectorAll('.filter-choice:not(.is-all)')].filter((label) => !/교육/.test(label.textContent)).forEach((label) => label.querySelector('input').click())"
    );
    await view.executeJavaScript("[...document.querySelectorAll('.filter-actions button')].pop().click()");
    await sleep(200);
    const hiddenRows = () => view.executeJavaScript("[...window.__sheetDoc.wb.worksheets[0].meta.rows].filter(([, m]) => m.hidden).map(([r]) => r + 1).sort((a, b) => a - b)");
    assert.deepEqual(await hiddenRows(), [4, 5], "개발·영업 행을 거른다");
    assert.equal(await view.executeJavaScript("document.querySelectorAll('.filter-button.is-on').length"), 1);

    // 차트·그림: AI가 차트를 넣고(골라진다), 사람이 도구 막대로 차트를 넣고, 끌어 옮기고, 손잡이로 키우고, Delete로 지우고 되돌린다.
    // 그림은 AI(image_path)·붙여넣기·끌어다 놓기로 넣는다
    const objectCount = () => view.executeJavaScript("new Set([...document.querySelectorAll('.object-hit')].map((el) => el.dataset.object)).size");
    const pngBytes = (await import(pathToFileURL(path.join(appDir, "tests/fixtures.mjs")).href)).makePng;
    fs.writeFileSync(path.join(docs, "로고.png"), pngBytes(120, 60));
    assert.match(await mcp.tool("insert_chart", { path: "점검.xlsx", data_range: "A1:C5", type: "column", title: "점수", cell: "H2" }), /세로 막대 차트 '차트 1'/);
    await waitFor(async () => (await objectCount()) === 1 || null, "AI가 넣은 차트", 3000);
    assert.equal(await view.executeJavaScript("new Set([...document.querySelectorAll('.sheet-chart')].map((el) => el.style.left)).size"), 1);
    assert.equal(await view.executeJavaScript("!!document.querySelector('.object-frame')"), true, "AI가 넣은 차트를 고른다");
    // 사람: 범위(A1)에서 [차트 넣기] → 꺾은선 → 넣기
    await view.executeJavaScript("document.querySelector('.cell-editor').focus()");
    key("Home", ["control"]);
    await sleep(100);
    await view.executeJavaScript(`document.querySelector('.tb-button[aria-label^="차트 넣기"]').click()`);
    await waitFor(() => view.executeJavaScript("!!document.querySelector('.chart-dialog')"), "차트 창", 3000);
    assert.match(await view.executeJavaScript("document.querySelector('.chart-dialog .chart-input').value"), /^A1:[C-G]\d+$/, "지금 칸 둘레의 데이터 덩어리");
    await view.executeJavaScript(`[...document.querySelectorAll('.chart-type')].find((b) => b.textContent.includes('꺾은선')).click()`);
    await view.executeJavaScript(`document.querySelector('.chart-dialog .modal-button.is-primary').click()`);
    await waitFor(async () => (await objectCount()) === 2 || null, "사람이 넣은 차트", 3000);
    const anchors = () =>
      view.executeJavaScript(
        "(() => { const wb = window.__sheetDoc.wb; const rels = wb.pkg.rels(wb.worksheets[0].path); const d = rels.find((r) => r.type.endsWith('/drawing')); const root = wb.pkg.xml(d.path).root; return root.children.filter((n) => n.name && /Anchor$/.test(n.name)).map((n) => { const k = (x, name) => x.children.find((c) => c.name && c.name.endsWith(':' + name)); const from = k(n, 'from'); const ext = k(n, 'ext'); const t = (name) => Number(k(from, name).children[0]); return { col: t('col'), row: t('row'), cx: ext ? Number(ext.attrs.cx) : null }; }); })()"
      );
    const before = (await anchors())[1];
    // 끌어 옮기기 (고른 차트 가운데를 잡고 오른쪽 아래로). 틀 고정이 있으면 틀이 두 구역에 그려지므로 실제로 눌리는 자리를 고른다
    const visibleCenter = (selector) =>
      view.executeJavaScript(`(() => { for (const el of document.querySelectorAll(${JSON.stringify(selector)})) { const b = el.getBoundingClientRect(); const x = b.x + b.width / 2; const y = b.y + b.height / 2; const hit = document.elementFromPoint(x, y); if (hit && (hit === el || el.contains(hit) || hit.dataset?.object === el.dataset?.object)) return { x, y }; } return null; })()`);
    const chosenId = await view.executeJavaScript("document.querySelector('.object-handle')?.dataset.object");
    const body = await waitFor(() => visibleCenter(`.object-hit[data-object="${chosenId}"]`), "고른 차트의 눌리는 자리", 3000);
    mouse("mouseDown", body.x, body.y);
    mouse("mouseMove", body.x + 30, body.y + 20);
    mouse("mouseMove", body.x + 80, body.y + 50);
    await waitFor(() => view.executeJavaScript("!!document.querySelector('.object-frame.is-ghost')"), "끄는 동안 점선 틀", 3000);
    mouse("mouseUp", body.x + 80, body.y + 50);
    const after = await waitFor(async () => {
      const now = (await anchors())[1];
      return now.col > before.col || now.row > before.row ? now : null;
    }, `옮겨졌다 ${JSON.stringify(before)}`, 3000);
    // 왼쪽 위 손잡이를 바깥으로 끌어 키우기
    const nw = await waitFor(() => visibleCenter('.object-handle[data-handle="nw"]'), "왼쪽 위 손잡이", 3000);
    mouse("mouseDown", nw.x, nw.y);
    mouse("mouseMove", nw.x - 15, nw.y - 10);
    mouse("mouseMove", nw.x - 40, nw.y - 25);
    mouse("mouseUp", nw.x - 40, nw.y - 25);
    await waitFor(async () => (await anchors())[1].cx > after.cx || null, "넓어졌다", 3000);
    // Delete로 지우고 Ctrl+Z로 되돌린다
    key("Delete");
    await waitFor(async () => (await objectCount()) === 1 || null, "Delete로 차트 지우기", 3000);
    key("Z", ["control"]);
    await waitFor(async () => (await objectCount()) === 2 || null, "되돌리기", 3000);
    // 그림: AI(image_path), 붙여넣기, 끌어다 놓기
    assert.match(await mcp.tool("insert_image", { path: "점검.xlsx", image_path: "로고.png", cell: "A12" }), /그림 '로고'.*120×60px/);
    await waitFor(async () => (await view.executeJavaScript("document.querySelectorAll('.sheet-picture').length")) === 1 || null, "AI가 넣은 그림", 3000);
    const pngBase64 = Buffer.from(pngBytes(80, 40)).toString("base64");
    await view.executeJavaScript("document.querySelector('.cell-editor').focus()");
    await view.executeJavaScript(
      `(() => { const bytes = Uint8Array.from(atob(${JSON.stringify(pngBase64)}), (c) => c.charCodeAt(0)); const dt = new DataTransfer(); dt.items.add(new File([bytes], "붙인 그림.png", { type: "image/png" })); document.querySelector('.cell-editor').dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); })()`
    );
    await waitFor(async () => (await view.executeJavaScript("document.querySelectorAll('.sheet-picture').length")) === 2 || null, "붙여넣은 그림", 3000);
    await view.executeJavaScript(
      `(() => { const bytes = Uint8Array.from(atob(${JSON.stringify(pngBase64)}), (c) => c.charCodeAt(0)); const dt = new DataTransfer(); dt.items.add(new File([bytes], "놓은 그림.png", { type: "image/png" })); const g = document.querySelector('.grid').getBoundingClientRect(); document.querySelector('.grid').dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true, clientX: g.x + 300, clientY: g.y + 300 })); })()`
    );
    await waitFor(async () => (await view.executeJavaScript("document.querySelectorAll('.sheet-picture').length")) === 3 || null, "끌어다 놓은 그림", 3000);
    assert.match(await mcp.tool("describe_sheet", { path: "점검.xlsx" }), /1\. 차트 '차트 1'[\s\S]*2\. 차트 '차트 2'[\s\S]*그림 '로고'[\s\S]*그림 '붙인 그림'[\s\S]*그림 '놓은 그림'/);
    // 겹친 그림 차례: '붙인 그림'(A12, '로고' 위)을 눌러 고르고 오른쪽 단추 → 맨 뒤로 보내기, 방향키 →로 8px 옮기기
    const objectNames = () => view.executeJavaScript("(() => { const wb = window.__sheetDoc.wb; const d = wb.pkg.rels(wb.worksheets[0].path).find((r) => r.type.endsWith('/drawing')); return wb.pkg.xml(d.path).root.children.filter((n) => n.name && /Anchor$/.test(n.name)).map((n) => JSON.stringify(n).match(/\"name\":\"([^\"]+)\"/g).map((m) => m.slice(8, -1)).find((x) => /그림|로고|차트/.test(x))); })()");
    const pastedIndex = (await objectNames()).indexOf("붙인 그림");
    assert.ok(pastedIndex > (await objectNames()).indexOf("로고"), "붙인 그림이 로고 위");
    const pastedBox = await view.executeJavaScript(`(() => { const ids = [...new Set([...document.querySelectorAll('.object-hit')].map((el) => el.dataset.object))]; const el = [...document.querySelectorAll('.object-hit')].find((e) => e.dataset.object === ids[${pastedIndex}]); const b = el.getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; })()`);
    view.sendInputEvent({ type: "mouseDown", x: Math.round(pastedBox.x), y: Math.round(pastedBox.y), button: "right", clickCount: 1 });
    view.sendInputEvent({ type: "mouseUp", x: Math.round(pastedBox.x), y: Math.round(pastedBox.y), button: "right", clickCount: 1 });
    view.sendInputEvent({ type: "contextMenu", x: Math.round(pastedBox.x), y: Math.round(pastedBox.y) });
    await waitFor(() => view.executeJavaScript("[...document.querySelectorAll('.context-menu button')].some((b) => b.textContent === '맨 뒤로 보내기')"), "개체 오른쪽 단추 메뉴", 3000);
    await view.executeJavaScript("[...document.querySelectorAll('.context-menu button')].find((b) => b.textContent === '맨 뒤로 보내기').click()");
    await waitFor(async () => (await objectNames())[0] === "붙인 그림" || null, "맨 뒤로 보내기", 3000);
    const offBefore = await view.executeJavaScript("(() => { const wb = window.__sheetDoc.wb; const d = wb.pkg.rels(wb.worksheets[0].path).find((r) => r.type.endsWith('/drawing')); const n = wb.pkg.xml(d.path).root.children.filter((c) => c.name && /Anchor$/.test(c.name))[0]; const from = n.children.find((c) => c.name && c.name.endsWith('from')); return Number(from.children.find((c) => c.name && c.name.endsWith('colOff')).children[0]); })()");
    await view.executeJavaScript("document.querySelector('.cell-editor').focus()");
    key("Right");
    await waitFor(async () => {
      const off = await view.executeJavaScript("(() => { const wb = window.__sheetDoc.wb; const d = wb.pkg.rels(wb.worksheets[0].path).find((r) => r.type.endsWith('/drawing')); const n = wb.pkg.xml(d.path).root.children.filter((c) => c.name && /Anchor$/.test(c.name))[0]; const from = n.children.find((c) => c.name && c.name.endsWith('from')); return Number(from.children.find((c) => c.name && c.name.endsWith('colOff')).children[0]); })()");
      return off > offBefore || null;
    }, "방향키로 그림 옮기기", 3000);
    key("Escape");

    if (process.env.WESHEET_SMOKE_SHOT) {
      await sleep(3400);
      const image = await view.capturePage();
      fs.writeFileSync(process.env.WESHEET_SMOKE_SHOT, image.toPNG());
    }

    // 저장(사람이 Ctrl+S) → 파일을 다시 읽어 본다
    const saved = await view.executeJavaScript("window.wsheet.save({ bytes: window.__sheetDoc.toBytes('xlsx') })");
    assert.equal(saved.filePath, file);
    const reopened = openWorkbook(fs.readFileSync(file), "점검.xlsx");
    const sheet = reopened.worksheets[0];
    assert.equal(sheet.value(6, 2), 78.75);
    assert.deepEqual([sheet.value(4, 0), sheet.value(4, 2)], ["최구름", 68]);
    assert.deepEqual(sheet.meta.freeze, { rows: 1, cols: 0 });
    const [{ sheetCharts }, { sheetPictures }] = await Promise.all([engine("charts.js"), engine("drawings.js")]);
    assert.equal(sheetCharts(reopened, sheet).length, 2, "저장한 파일에 차트 둘");
    assert.equal(sheetPictures(reopened, sheet).length, 3, "저장한 파일에 그림 셋");

    // AI가 새 파일을 만들면 앱에서 열린다
    assert.match(await mcp.tool("create_workbook", { title: "새 명단", sheets: [{ name: "명단", values: [["이름"], ["가"]], header: true }] }), /wesheet에서 열었어요/);
    assert.ok(fs.existsSync(path.join(docs, "새 명단.xlsx")));
    assert.equal(BrowserWindow.getAllWindows().length, 1);

    // AI → Claude Code 열기: claude가 없으면 터미널을 띄우지 않고 등록 요청 복사로 간다.
    // 이 컴퓨터의 실제 Claude Code(claude mcp …)와 터미널을 부르지 않게 메뉴를 누르는 동안만 빈 PATH·임시 홈을 준다
    const env = { PATH: process.env.PATH, USERPROFILE: process.env.USERPROFILE, HOME: process.env.HOME };
    const missingCliConfig = require(path.join(appDir, "desktop/main/claudeCodeConfig.cjs"));
    const savedFindClaude = missingCliConfig.findClaude;
    missingCliConfig.findClaude = () => null;
    const emptyHome = path.join(root, "home");
    fs.mkdirSync(path.join(root, "empty-bin"), { recursive: true });
    Object.assign(process.env, { PATH: path.join(root, "empty-bin"), USERPROFILE: emptyHome, HOME: emptyHome });
    try {
      const aiMenu = Menu.getApplicationMenu().items.find((item) => item.label === "AI").submenu.items;
      const labels = aiMenu.map((item) => item.label);
      assert.equal(labels[labels.indexOf("Claude Code에 연결…") + 1], "Claude Code 열기", "연결 바로 다음 줄");
      aiMenu.find((item) => item.label === "Claude Code 열기").click();
      await waitFor(async () => copied.length === 1, "Claude Code 열기 → 등록 요청 복사", 10000);
      assert.match(copied[0], /claude mcp add-json --scope user wesheet '\{"type":"stdio"/);
      // AI 패널 단추도 같은 길(app:menu)로 main에 닿는다
      await view.executeJavaScript("window.wsheet.menu('openClaudeCode')");
      await waitFor(async () => copied.length === 2, "AI 패널 Claude Code 열기", 10000);
    } finally {
      missingCliConfig.findClaude = savedFindClaude;
      for (const [name, value] of Object.entries(env)) {
        if (value === undefined) delete process.env[name];
        else process.env[name] = value;
      }
    }

    if (failures.length) throw new Error(failures.join("\n"));
    await require("./ai-smoke.cjs")({ appDir, root });
    console.log("smoke ok");
    mcp.stop();
    app.exit(0);
  } catch (error) {
    console.error(error);
    if (process.env.WESHEET_SMOKE_SHOT) {
      const contents = webContents.getAllWebContents().find((item) => /index\.html/.test(item.getURL()));
      if (contents) {
        fs.writeFileSync(process.env.WESHEET_SMOKE_SHOT, (await contents.capturePage()).toPNG());
        console.error(await contents.executeJavaScript("JSON.stringify({ active: document.activeElement?.className, value: document.querySelector('.cell-editor')?.value })"));
      }
    }
    if (failures.length) console.error(failures.join("\n"));
    mcp?.stop();
    app.exit(1);
  }
})();
