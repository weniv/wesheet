// wesheet — Electron 메인 프로세스
//
// wenote·wepdf·wedocs와 같은 짜임이다: 창 하나에 탭 여러 개, 탭 하나가 시트 파일(xlsx·csv) 하나다.
// 탭마다 시트 화면(WebContentsView)을 따로 띄우고 창 위쪽에는 탭 줄 화면(renderer/tabs.html)을 둔다.
// 파일을 풀고 고치고 다시 묶는 일은 시트 화면이 하고(desktop/xlsx), 여기서는 파일을 읽고 쓰기만 한다.
//
// AI 연결(메뉴 AI): Claude Desktop·ChatGPT Desktop 설정과 Claude Code(claude mcp add-json)에 이 앱의 MCP 서버(desktop/mcp/server.cjs)를 넣는다. MCP 서버는
// AI 통로(aiBridge.cjs)로 이 앱에 부탁하고, 앱은 그 시트 화면이 명령을 실행하게 해 사용자가 고치는 모습을 보게 한다.
const { app, BrowserWindow, WebContentsView, clipboard, dialog, ipcMain, nativeTheme, net, protocol, screen, session, shell } = require("electron");
const fs = require("node:fs");
const path = require("node:path");
const { pathToFileURL } = require("node:url");
const { buildMenu } = require("./menu.cjs");
const { createSettings } = require("./settings.cjs");
const { SHEET_TYPES, describeSaveError, formatOfPath, isOldSheetPath, isSheetPath, readSheetFile, stampOf, writeFileSafely } = require("./files.cjs");
const { startBridge } = require("./aiBridge.cjs");
const claudeConfig = require("./claudeConfig.cjs");
const chatgptConfig = require("./chatgptConfig.cjs");
const claudeCodeConfig = require("./claudeCodeConfig.cjs");
const codexConfig = require("./codexConfig.cjs");
const formerName = require("./formerName.cjs");
const { createCodexConnection } = require("./codexConnection.cjs");
const { requestFolderAccess } = require("./folderAccess.cjs");

const isMac = process.platform === "darwin";
// 개발·점검용 환경 변수는 설치판에서 듣지 않는다
const DEV = !app.isPackaged;
const DEV_URL = (DEV && process.env.WESHEET_DEV_URL) || "";
const DIST = path.join(__dirname, "../../dist-desktop");
const FONT_DIR = path.join(__dirname, "../fonts");
const PRELOAD = path.join(__dirname, "../preload.cjs");
const TABS_PRELOAD = path.join(__dirname, "../tabsPreload.cjs");
// AI 앱이 띄우는 MCP 서버. 설치판에서는 app.asar 밖(app.asar.unpacked)에 있다 (electron-builder.yml asarUnpack)
const MCP_SERVER = path.join(__dirname, "../mcp/server.cjs").replace(/app\.asar(?=[\\/])/, "app.asar.unpacked");
// 탭 줄 높이 (renderer/tabs/tabs.css의 .tabs와 같다)
const TAB_BAR_HEIGHT = 38;
// 앱 화면 주소는 예전 이름(wenote sheet) 그대로 둔다: 화면이 남긴 설정(localStorage)이 이 주소에 묶여 있다
const APP_SCHEME = "wenote-sheet";
const APP_ORIGIN = `${APP_SCHEME}://app/`;
const OPEN_FILTERS = [
  { name: "시트 파일", extensions: ["xlsx", "xlsm", "csv", "tsv"] },
  ...Object.values(SHEET_TYPES).map((type) => ({ name: type.label, extensions: [type.ext] })),
  { name: "모든 파일", extensions: ["*"] },
];
/** 저장 창의 형식 목록: 지금 형식을 맨 앞에 (매크로 포함 파일은 xlsm으로만) */
const saveFilters = (format) => {
  if (format === "xlsm") return [{ name: SHEET_TYPES.xlsm.label, extensions: ["xlsm"] }];
  const order = [format, ...["xlsx", "csv", "tsv"].filter((item) => item !== format)];
  return order.filter((item) => SHEET_TYPES[item]).map((item) => ({ name: SHEET_TYPES[item].label, extensions: [item] }));
};
const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".woff2": "font/woff2",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
};

// 자동 검사·개발 중에 실제 설정(최근 파일 등)을 건드리지 않도록 설정 폴더를 바꿀 수 있다
if (DEV && process.env.WESHEET_USER_DATA) app.setPath("userData", process.env.WESHEET_USER_DATA);
// 예전 이름(wenote sheet)의 설정 폴더가 있으면 옮겨 쓴다
if (app.isPackaged) formerName.adoptFormerUserData(app);

protocol.registerSchemesAsPrivileged([
  { scheme: APP_SCHEME, privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true } },
]);

/** 시트 화면의 webContents.id → 탭 하나의 문서 상태 */
const documents = new Map();
/** BrowserWindow.id → 창 { win, tabs, activeId, closing, allowClose } */
const hosts = new Map();
let settings;
let bridge = null;
let quitting = false;
// Claude Code에 등록돼 있는지 (claude mcp get으로 켤 때·연결할 때 확인한다. 메뉴·AI 패널 표시용)
let claudeCodeConnected = false;
const pendingOpen = [];

const samePath = (a, b) => !!a && !!b && (isMac ? a === b : a.toLowerCase() === b.toLowerCase());
const stateOf = (event) => documents.get(event.sender.id);
const hostOfSender = (event) => [...hosts.values()].find((host) => host.win.webContents === event.sender);
const focusedHost = () => {
  const win = BrowserWindow.getFocusedWindow();
  return (win && hosts.get(win.id)) || [...hosts.values()].at(-1) || null;
};
const focusedState = () => {
  const host = focusedHost();
  return host ? documents.get(host.activeId) : undefined;
};
const displayName = (state) => (state.filePath ? path.basename(state.filePath) : state.name || "새 탭");
const formatOf = (state) => formatOfPath(state.filePath) || "xlsx";
const isBlank = (state) => state && !state.closed && !state.filePath && !state.hasDoc && !state.dirty;

// ── AI 통로에 알릴 열린 문서 목록 ─────────────────────────────────────

let sessionTimer = null;
const openDocumentList = () => {
  const focused = focusedHost();
  return [...hosts.values()].flatMap((host) =>
    host.tabs.filter((tab) => tab.hasDoc).map((tab) => ({ tab: tab.id, path: tab.filePath, title: displayName(tab), sheet: tab.sheet || null, dirty: tab.dirty, active: host === focused && host.activeId === tab.id }))
  );
};
const writeAiSession = () => {
  clearTimeout(sessionTimer);
  sessionTimer = setTimeout(() => bridge?.setDocuments(openDocumentList()), 150);
};

/** 탭 줄에 지금 탭 목록을 보낸다 */
const sendTabs = (host) => {
  writeAiSession();
  if (!host || host.win.isDestroyed()) return;
  host.win.webContents.send("tabs:update", {
    tabs: host.tabs.map((tab) => ({ id: tab.id, title: displayName(tab), dirty: tab.dirty, path: tab.filePath, ai: !!tab.aiBusy })),
    activeId: host.activeId,
  });
};

const updateTitle = (state) => {
  const { host } = state;
  sendTabs(host);
  const { win } = host;
  if (win.isDestroyed() || host.activeId !== state.id) return;
  win.setTitle(`${state.dirty && !isMac ? "● " : ""}${displayName(state)} - wesheet`);
  if (isMac) {
    win.setRepresentedFilename(state.filePath || "");
    win.setDocumentEdited(state.dirty);
  }
};

const refreshMenu = () =>
  buildMenu({
    recentFiles: settings.get("recentFiles"),
    claudeConnected: claudeConfig.isConnected(),
    chatgptConnected: chatgptConfig.isConnected(),
    codexConnected: chatgptConfig.isConnected(),
    openaiConfigured: !!chatgptConfig.readServerEntry(),
    claudeCodeConnected,
    actions: menuActions,
  });

const rememberRecent = (filePath) => {
  settings.addRecent(filePath);
  app.addRecentDocument(filePath);
  refreshMenu();
  for (const state of documents.values()) if (isBlank(state)) state.contents.send("app:recent", settings.get("recentFiles"));
};

const showError = (win, message, detail) => dialog.showMessageBox(win && !win.isDestroyed() ? win : undefined, { type: "error", message, detail, buttons: ["확인"] });
const showInfo = (win, message, detail) => dialog.showMessageBox(win && !win.isDestroyed() ? win : undefined, { type: "info", message, detail, buttons: ["확인"] });

// ── 창 ────────────────────────────────────────────────────────────────

const isVisibleOnSomeDisplay = (bounds) =>
  screen.getAllDisplays().some(({ workArea }) => {
    const x = Math.max(bounds.x, workArea.x);
    const y = Math.max(bounds.y, workArea.y);
    return Math.min(bounds.x + bounds.width, workArea.x + workArea.width) - x > 100 && Math.min(bounds.y + bounds.height, workArea.y + workArea.height) - y > 100;
  });

const nextWindowBounds = () => {
  const saved = settings.get("windowBounds");
  const size = { width: saved?.width || 1240, height: saved?.height || 900 };
  const current = BrowserWindow.getFocusedWindow();
  if (current) {
    const [x, y] = current.getPosition();
    const cascaded = { ...size, x: x + 28, y: y + 28 };
    return isVisibleOnSomeDisplay(cascaded) ? cascaded : size;
  }
  if (saved && Number.isFinite(saved.x) && isVisibleOnSomeDisplay(saved)) return { ...size, x: saved.x, y: saved.y };
  return size;
};

const createHost = () => {
  const win = new BrowserWindow({
    ...nextWindowBounds(),
    minWidth: 640,
    minHeight: 420,
    show: false,
    backgroundColor: "#e9ebf0",
    title: "wesheet",
    ...(isMac ? {} : { icon: path.join(__dirname, "../build/icon.png") }),
    webPreferences: { preload: TABS_PRELOAD, contextIsolation: true, sandbox: true, nodeIntegration: false, spellcheck: false },
  });
  const host = { win, tabs: [], activeId: null, closing: false, allowClose: false };
  hosts.set(win.id, host);
  win.once("ready-to-show", () => {
    if (DEV && process.env.WESHEET_SMOKE) win.showInactive();
    else win.show();
  });
  win.on("page-title-updated", (event) => event.preventDefault());
  win.on("resize", () => layoutTabs(host));
  win.on("focus", () => writeAiSession());
  win.on("close", (event) => handleHostClose(event, host));
  win.on("closed", () => {
    for (const tab of [...host.tabs]) destroyTab(tab, { closingHost: true });
    hosts.delete(win.id);
    if (quitting) app.quit();
  });
  win.webContents.on("will-navigate", (event) => event.preventDefault());
  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  win.loadURL(DEV_URL ? new URL("tabs.html", DEV_URL).href : `${APP_ORIGIN}tabs.html`);
  return host;
};

const layoutTabs = (host) => {
  if (host.win.isDestroyed()) return;
  const [width, height] = host.win.getContentSize();
  const bounds = { x: 0, y: TAB_BAR_HEIGHT, width, height: Math.max(0, height - TAB_BAR_HEIGHT) };
  for (const tab of host.tabs) tab.view.setBounds(bounds);
};

const activateTab = (host, id) => {
  const state = documents.get(id);
  if (!state || state.host !== host) return;
  host.activeId = id;
  for (const tab of host.tabs) tab.view.setVisible(tab.id === id);
  layoutTabs(host);
  updateTitle(state);
  if (!host.win.isDestroyed() && host.win.isFocused()) state.contents.focus();
};

/** 시트 화면이 처음(또는 다른 파일을 열어 다시) 받을 내용 */
const payloadOf = (state) => ({
  tabId: state.id,
  loadId: state.loadId,
  filePath: state.filePath,
  name: displayName(state),
  bytes: state.bytes || null,
  format: formatOf(state),
  newDocument: !!state.newDocument,
  reveal: !!state.reveal,
  recentFiles: settings.get("recentFiles"),
  zoom: settings.get("zoom"),
  aiFolders: settings.get("aiFolders") || [],
  aiConnected: anyAiConnected(),
});

/**
 * 창에 탭을 연다.
 * @param {object} [doc] { filePath, bytes } 또는 { newDocument: true, name } 또는 {} (시작 화면)
 */
const addTab = (host, doc = {}, { activate = true } = {}) => {
  const view = new WebContentsView({ webPreferences: { preload: PRELOAD, contextIsolation: true, sandbox: true, nodeIntegration: false, spellcheck: false } });
  view.setBackgroundColor("#e4e6ea");
  view.setVisible(false);
  host.win.contentView.addChildView(view);
  const contents = view.webContents;
  const state = {
    host,
    view,
    contents,
    get win() {
      return this.host.win;
    },
    id: contents.id,
    filePath: null,
    name: null,
    bytes: null,
    hasDoc: false,
    newDocument: false,
    reveal: false,
    dirty: false,
    ready: false,
    waiters: [],
    crashes: [],
  };
  documents.set(state.id, state);
  loadDocInto(state, doc);
  const activeIndex = host.tabs.findIndex((tab) => tab.id === host.activeId);
  host.tabs.splice(activeIndex >= 0 ? activeIndex + 1 : host.tabs.length, 0, state);

  contents.on("render-process-gone", (_event, details) => {
    if (details.reason === "clean-exit" || state.closed) return;
    const now = Date.now();
    state.crashes = [...state.crashes.filter((time) => now - time < 60 * 1000), now];
    if (state.host.closing) cancelClosing(state.host);
    rejectAiRequests(state, "시트 화면이 멈췄어요.");
    if (state.dirty) showError(state.win, `'${displayName(state)}' 탭이 멈춰서 다시 열었어요.`, "저장하지 않은 고친 내용은 사라졌어요.");
    state.dirty = false;
    updateTitle(state);
    if (state.crashes.length <= 2) {
      reloadFromDisk(state).finally(() => {
        if (!contents.isDestroyed()) contents.reload();
      });
      return;
    }
    showError(null, `'${displayName(state)}' 탭이 계속 멈춰서 닫았어요.`, "파일이 너무 크거나 망가졌을 수 있어요.").then(() => destroyTab(state));
  });
  guardNavigation(contents);
  contents.loadURL(DEV_URL || `${APP_ORIGIN}index.html`);
  if (activate || !host.activeId) activateTab(host, state.id);
  else sendTabs(host);
  return state;
};

const loadDocInto = (state, doc) => {
  // 읽을 때마다 번호를 매겨, 앞선 화면(시작 화면 등)이 늦게 보낸 "다 읽었다"를 무시한다
  state.loadId = (state.loadId || 0) + 1;
  state.filePath = doc.filePath || null;
  state.stamp = (doc.filePath && doc.bytes?.stamp) || null;
  state.name = doc.name || null;
  state.bytes = doc.bytes || null;
  state.newDocument = !!doc.newDocument;
  state.hasDoc = !!(doc.bytes || doc.newDocument);
  state.reveal = !!doc.reveal;
  state.ready = false;
  if (state.filePath) rememberRecent(state.filePath);
};

const reloadFromDisk = async (state) => {
  if (!state.filePath) return;
  try {
    loadDocInto(state, { filePath: state.filePath, bytes: await readSheetFile(state.filePath) });
  } catch {
    // 파일이 없어졌으면 가진 내용으로 다시 띄운다
  }
};

const createWindow = (doc = {}) => addTab(createHost(), doc).host.win;

const openTab = (doc = {}, host = focusedHost()) => {
  if (!host || host.win.isDestroyed() || host.closing) return addTab(createHost(), doc);
  const state = addTab(host, doc);
  if (host.win.isMinimized()) host.win.restore();
  host.win.focus();
  return state;
};

/** 문서를 연다: 손대지 않은 시작 화면 탭이면 그 탭에, 아니면 새 탭으로 */
const openDoc = (doc, source = focusedState()) => {
  if (isBlank(source)) {
    loadDocInto(source, doc);
    source.contents.send("doc:load", payloadOf(source));
    updateTitle(source);
    activateTab(source.host, source.id);
    source.win.focus();
    return source;
  }
  return openTab(doc, source?.host);
};

const destroyTab = (state, { closingHost = false } = {}) => {
  if (state.closed) return;
  state.closed = true;
  rejectAiRequests(state, "탭이 닫혔어요.");
  const { host, view, contents } = state;
  documents.delete(state.id);
  host.tabs = host.tabs.filter((tab) => tab !== state);
  if (!contents.isDestroyed()) contents.close();
  if (!host.win.isDestroyed()) host.win.contentView.removeChildView(view);
  if (closingHost) return;
  if (!host.tabs.length) {
    if (!host.closing && hosts.size === 1) settings.set("openFiles", []);
    // 탭의 X는 그 탭만 닫는다: 마지막 탭이면 빈 탭(시작 화면)을 남긴다. 창을 닫거나 앱을 끝낼 때만 창을 닫는다
    if (!host.closing && !quitting && !host.win.isDestroyed()) { addTab(host); return; }
    host.allowClose = true;
    if (!host.win.isDestroyed()) host.win.close();
    return;
  }
  if (host.activeId === state.id) activateTab(host, host.tabs[Math.min(host.tabs.length - 1, Math.max(0, host.closedIndex ?? 0))].id);
  else sendTabs(host);
  if (host.closing) requestCloseTab(host.tabs[0]);
};

const cancelClosing = (host) => {
  if (host) host.closing = false;
  quitting = false;
};

const requestCloseTab = (state) => {
  if (!state || state.closed) return;
  const { host, contents } = state;
  host.closedIndex = host.tabs.indexOf(state);
  if (state.dirty && !contents.isDestroyed() && !contents.isCrashed()) {
    if (state.asking) return;
    state.asking = true;
    activateTab(host, state.id);
    const response = dialog.showMessageBoxSync(host.win, {
      type: "warning",
      message: `'${displayName(state)}'의 변경 내용을 저장할까요?`,
      detail: "저장하지 않으면 고친 내용이 사라져요.",
      buttons: ["저장", "저장 안 함", "취소"],
      defaultId: 0,
      cancelId: 2,
      noLink: true,
    });
    state.asking = false;
    if (response === 0) contents.send("app:close-request", "save");
    else if (response === 1) destroyTab(state);
    else cancelClosing(host);
    return;
  }
  destroyTab(state);
};

const handleHostClose = (event, host) => {
  if (host.allowClose || !host.tabs.length) {
    if (!host.win.isFullScreen()) settings.set("windowBounds", host.win.getNormalBounds());
    return;
  }
  event.preventDefault();
  if (host.closing) return;
  host.closing = true;
  if (hosts.size === 1) settings.set("openFiles", host.tabs.map((tab) => tab.filePath).filter(Boolean));
  requestCloseTab(host.tabs.find((tab) => tab.id === host.activeId) || host.tabs[0]);
};

const isAppUrl = (url) => (DEV_URL ? url.startsWith(DEV_URL) : url.startsWith(APP_ORIGIN));

const guardNavigation = (contents) => {
  contents.on("will-navigate", (event, url) => {
    if (isAppUrl(url)) return;
    event.preventDefault();
    openLink(url);
  });
  contents.setWindowOpenHandler(({ url }) => {
    openLink(url);
    return { action: "deny" };
  });
  contents.on("will-attach-webview", (event) => event.preventDefault());
  contents.on("did-finish-load", () => contents.setVisualZoomLevelLimits(1, 1).catch(() => {}));
};

const openLink = (url) => {
  try {
    const parsed = new URL(url);
    if (["http:", "https:", "mailto:"].includes(parsed.protocol)) shell.openExternal(url);
  } catch {
    // 잘못된 주소는 무시한다
  }
};

// ── 파일 열기 ─────────────────────────────────────────────────────────

const loadSheetDoc = async (filePath, win) => {
  try {
    return { filePath, bytes: await readSheetFile(filePath) };
  } catch (error) {
    if (error.code === "ENOENT") {
      settings.removeRecent(filePath);
      refreshMenu();
    }
    await showError(win, `'${path.basename(filePath)}'을(를) 열지 못했어요.`, error.code === "ENOENT" ? "파일이 없어요." : error.message);
    return null;
  }
};

/** 파일을 탭으로 연다 (이미 열려 있으면 그 탭으로) */
const openPaths = async (paths, source = focusedState()) => {
  let reusable = source;
  let last = null;
  for (const item of paths) {
    const filePath = path.resolve(item);
    const opened = [...documents.values()].find((state) => samePath(state.filePath, filePath));
    if (opened) {
      activateTab(opened.host, opened.id);
      if (opened.win.isMinimized()) opened.win.restore();
      opened.win.focus();
      last = opened;
      continue;
    }
    const doc = await loadSheetDoc(filePath, reusable?.win);
    if (!doc) continue;
    const meanwhile = [...documents.values()].find((state) => samePath(state.filePath, filePath));
    if (meanwhile) {
      activateTab(meanwhile.host, meanwhile.id);
      last = meanwhile;
      continue;
    }
    reusable = openDoc(doc, reusable);
    last = reusable;
  }
  return last;
};

const filesFromArgv = (argv, cwd) =>
  argv
    .slice(process.defaultApp ? 2 : 1)
    .filter((arg) => arg && !arg.startsWith("-"))
    .map((arg) => path.resolve(cwd, arg))
    .filter((filePath) => {
      try {
        return fs.statSync(filePath).isFile() && (isSheetPath(filePath) || isOldSheetPath(filePath));
      } catch {
        return false;
      }
    });

const openDialog = async () => {
  const state = focusedState();
  const result = await dialog.showOpenDialog(state?.win, {
    title: "열기",
    defaultPath: state?.filePath ? path.dirname(state.filePath) : app.getPath("documents"),
    properties: ["openFile", "multiSelections"],
    filters: OPEN_FILTERS,
  });
  if (!result.canceled) await openPaths(result.filePaths, state);
};

const newDocument = (host) => {
  const source = focusedState();
  if (isBlank(source) && (!host || source.host === host)) return openDoc({ newDocument: true, name: "새 시트" }, source);
  return openTab({ newDocument: true, name: "새 시트" }, host || source?.host);
};

// ── 메뉴 ──────────────────────────────────────────────────────────────

const sendToFocused = (command) => {
  const state = focusedState();
  if (state && !state.contents.isDestroyed()) state.contents.send("menu:command", command);
};

const readTextAsset = (name) => {
  for (const candidate of [path.join(__dirname, "../..", name), path.join(process.resourcesPath || "", name)]) {
    try {
      return fs.readFileSync(candidate, "utf8");
    } catch {
      // 다음 자리에서 찾는다
    }
  }
  return null;
};

const showTextFile = async (title, name) => {
  const text = readTextAsset(name);
  if (!text) {
    showError(focusedHost()?.win, `${title}을(를) 찾지 못했어요.`);
    return;
  }
  const file = path.join(app.getPath("temp"), `wesheet-${name}${path.extname(name) ? "" : ".txt"}`);
  fs.writeFileSync(file, text);
  shell.openPath(file);
};

// ── AI 연결 (Claude Desktop · ChatGPT Desktop, MCP) ───────────────────

const aiEntry = () =>
  claudeConfig.serverEntry({
    execPath: process.execPath,
    serverPath: MCP_SERVER,
    userDataDir: app.getPath("userData"),
    // 개발 실행(electron .)은 앱 폴더를 함께 줘야 MCP 서버가 앱을 켤 수 있다
    appDir: app.isPackaged ? undefined : app.getAppPath(),
  });

const pickAiFolders = async (win) => {
  const current = settings.get("aiFolders") || [];
  const state = focusedState();
  const result = await dialog.showOpenDialog(win, {
    title: "AI가 볼 폴더 고르기 (Claude · ChatGPT · Claude Code 공통)",
    buttonLabel: "이 폴더 고르기",
    defaultPath: current[0] || (state?.filePath ? path.dirname(state.filePath) : app.getPath("documents")),
    properties: ["openDirectory", "multiSelections", "createDirectory"],
  });
  if (result.canceled || !result.filePaths.length) return null;
  return result.filePaths;
};

const portableBlocked = async (win, appName) => {
  if (!process.env.PORTABLE_EXECUTABLE_FILE) return false;
  await showError(win, `포터블판은 ${appName}에 연결할 수 없어요.`, "설치판 wesheet를 설치한 뒤 연결해 주세요.");
  return true;
};

const WHAT_AI_CAN_DO =
  "AI는 고른 폴더 안의 시트 파일(xlsx·csv)과 지금 wesheet에 열린 파일을 읽고 고칠 수 있어요. " +
  "고칠 때는 이 앱에서 파일을 열어 그 자리에서 고치므로 고치는 모습을 바로 보고, Ctrl+Z로 되돌릴 수 있어요. 저장은 내가 할 때만 돼요.\n" +
  "AI가 읽은 시트 내용은 Claude·ChatGPT로 보내져요. 이름·연락처·성적 같은 개인정보가 든 시트는 AI가 볼 폴더에 두지 않는 것이 좋아요.";
const EXAMPLES = '예: "sheet에서 지금 보는 시트에 합계 행을 넣어 줘", "급여 열을 큰 순서로 정렬해 줘", "이 명단으로 부서별 인원 표를 새 시트에 만들어 줘"';

const connectClaude = async () => {
  const win = focusedState()?.win;
  if (await portableBlocked(win, "Claude Desktop")) return;
  const [configFile] = claudeConfig.configPaths();
  if (!claudeConfig.isClaudeInstalled()) {
    await showError(win, "Claude Desktop을 찾지 못했어요.", `Claude Desktop을 설치하고 한 번 켠 뒤 다시 해 주세요.\n(설정 파일 자리: ${configFile})`);
    return;
  }
  const { response } = await dialog.showMessageBox(win, {
    type: "info",
    message: "Claude Desktop이 시트 파일을 읽고 고칠 수 있게 연결할까요?",
    detail: `AI가 볼 폴더를 고르면 Claude Desktop 설정에 wesheet를 더해요.\n${WHAT_AI_CAN_DO}\n\n설정 파일: ${configFile}`,
    buttons: [settings.get("aiFolders")?.length ? "연결" : "폴더 고르고 연결", "취소"],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
  });
  if (response !== 0) return;
  const folders = settings.get("aiFolders")?.length ? settings.get("aiFolders") : await pickAiFolders(win);
  if (!folders) return;
  try {
    claudeConfig.connectServer(aiEntry());
  } catch (error) {
    await showError(win, "Claude Desktop 설정을 고치지 못했어요.", error.message);
    return;
  }
  settings.set("aiFolders", folders);
  refreshMenu();
  broadcast("ai:settings", { aiFolders: folders, aiConnected: true });
  await showInfo(
    win,
    "Claude Desktop에 연결했어요.",
    `Claude Desktop을 완전히 끄고(${isMac ? "메뉴 막대의 Claude → 끝내기" : "작업 표시줄 오른쪽 Claude 아이콘 → 끝내기"}) 다시 켜면 wesheet 도구가 보여요.\n${EXAMPLES}\n\nAI가 볼 폴더:\n${folders.join("\n")}`
  );
};

const connectChatGPT = async () => {
  const win = focusedState()?.win;
  if (await portableBlocked(win, "ChatGPT Desktop")) return;
  const { response } = await dialog.showMessageBox(win, {
    type: "info",
    message: "ChatGPT Desktop이 시트 파일을 읽고 고칠 수 있게 연결할까요?",
    detail:
      "로컬 MCP를 지원하는 ChatGPT Desktop의 설정에 wesheet를 더해요. Codex와 같은 설정을 써요. 폴더는 Claude 연결과 같이 써요.\n" +
      `${WHAT_AI_CAN_DO}\n\n설정 파일: ${chatgptConfig.configPath()}`,
    buttons: [settings.get("aiFolders")?.length ? "연결" : "폴더 고르고 연결", "취소"],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
  });
  if (response !== 0) return;
  const folders = settings.get("aiFolders")?.length ? settings.get("aiFolders") : await pickAiFolders(win);
  if (!folders) return;
  try {
    chatgptConfig.connectServer(aiEntry());
  } catch (error) {
    await showError(win, "ChatGPT Desktop 설정을 고치지 못했어요.", error.message);
    return;
  }
  settings.set("aiFolders", folders);
  refreshMenu();
  broadcast("ai:settings", { aiFolders: folders, aiConnected: true });
  await showInfo(
    win,
    "ChatGPT Desktop 연결 설정을 저장했어요.",
    "ChatGPT Desktop의 설정 → MCP servers에서 wesheet를 확인하고 Restart를 누르거나 앱을 완전히 껐다 켜 주세요. " +
      "MCP servers 메뉴가 없다면 그 기능을 지원하는 Desktop 버전이 필요해요.\n" +
      `${EXAMPLES}\n\nAI가 볼 폴더:\n${folders.join("\n")}`
  );
};

const chooseAiFolders = async () => {
  const win = focusedState()?.win;
  const folders = await pickAiFolders(win);
  if (!folders) return;
  settings.set("aiFolders", folders);
  broadcast("ai:settings", { aiFolders: folders });
  await showInfo(win, "AI가 볼 폴더를 바꿨어요.", folders.join("\n"));
};

const disconnect = async (config, appName, after) => {
  const win = focusedState()?.win;
  try {
    config.uninstallServer();
  } catch (error) {
    await showError(win, `${appName} 설정을 고치지 못했어요.`, error.message);
    return;
  }
  refreshMenu();
  broadcast("ai:settings", { aiConnected: anyAiConnected() });
  await showInfo(win, `${appName} 연결을 끊었어요.`, after);
};

const anyAiConnected = () => !!(claudeConfig.isConnected() || chatgptConfig.isConnected() || claudeCodeConnected);

/** 지금 보는 탭 화면 아래쪽에 잠깐 알림을 띄운다 (확인 창 없이) */
const notifyFocused = (message, kind = "info") => {
  const state = focusedState();
  if (state && !state.contents.isDestroyed()) state.contents.send("app:notice", { message, kind });
};

// ── Claude Code 연결 ──────────────────────────────────────────────────
// Claude Code(터미널)의 명령(claude mcp add-json/remove/get)으로 넣고 뺀다 (claudeCodeConfig.cjs → 가족 앱 공통 claudeCode.cjs).
// 연결 여부는 claude를 불러야 알 수 있어(몇 초 걸린다) 켤 때 한 번, 넣고 뺀 뒤에 다시 보고 메뉴에 기억해 둔다.

/** 켤 때: Claude Code에 등록됐는지 보고, 설치판을 옮겨 등록된 실행 파일이 지금 것과 다르면 다시 넣는다 */
const refreshClaudeCodeState = async () => {
  const claude = claudeCodeConfig.findClaude();
  if (!claude) return;
  try {
    const description = await claudeCodeConfig.getServer(claude);
    claudeCodeConnected = claudeCodeConfig.isHealthy(description);
    // Claude Desktop·ChatGPT 연결(refreshAiEntries)과 같다. 포터블판은 연결하지 않는다
    if (description !== null && app.isPackaged && !process.env.PORTABLE_EXECUTABLE_FILE && !claudeCodeConfig.pointsTo(description, aiEntry())) {
      await claudeCodeConfig.connect(claude, aiEntry());
      claudeCodeConnected = await claudeCodeConfig.isConnected(claude);
    }
  } catch {
    // 다음에 연결 메뉴에서 오류를 확인할 수 있다
  }
  refreshMenu();
  broadcast("ai:settings", { aiConnected: anyAiConnected() });
};

const claudeNotFoundDetail = () =>
  process.platform !== "win32"
    ? "PATH와 ~/.local/bin에서 claude를 찾지 못했어요."
    : "PATH와 %USERPROFILE%\\.local\\bin에서 claude.exe를 찾지 못했어요 (npm으로 설치한 claude.cmd는 직접 부르지 않아요).";

/**
 * claude를 못 찾거나 명령이 실패했을 때: 등록 요청을 복사해 Claude Code 대화창에 붙여 넣게 한다.
 * 못 찾은 경우(notFound)에는 설치 안내도 연다.
 */
const offerClaudeCodeRequest = async (win, message, detail, { notFound = false } = {}) => {
  const buttons = notFound ? ["등록 요청 복사", "설치 안내 열기", "닫기"] : ["등록 요청 복사", "닫기"];
  const { response } = await dialog.showMessageBox(win && !win.isDestroyed() ? win : undefined, {
    type: "warning",
    message,
    detail:
      `${detail}\n\n` +
      (notFound ? "Claude Code를 아직 설치하지 않았다면 [설치 안내 열기]를 눌러 주세요. " : "") +
      "[등록 요청 복사]를 누르고 Claude Code 대화창에 붙여 넣으면 Claude가 등록 명령을 대신 실행해요. " +
      "끝나면 Claude Code를 새로 열면(또는 /mcp) 이 앱의 도구가 보여요.",
    buttons,
    defaultId: 0,
    cancelId: buttons.length - 1,
    noLink: true,
  });
  if (notFound && response === 1) {
    shell.openExternal(claudeCodeConfig.INSTALL_URL);
    return;
  }
  if (response !== 0) return;
  clipboard.writeText(claudeCodeConfig.registrationRequest(aiEntry()));
  await showInfo(win, "등록 요청을 복사했어요.", "Claude Code 대화창에 붙여 넣고 보내 주세요.");
};

/**
 * Claude Code에 wesheet를 넣는다. 넣으면 true.
 * @param {{ opening?: boolean }} [options] opening: "Claude Code 열기"에서 불렀다 (끝난 뒤 안내 창 없이 바로 연다)
 */
const connectClaudeCode = async ({ opening = false } = {}) => {
  const win = focusedState()?.win;
  if (await portableBlocked(win, "Claude Code")) return false;
  const { response } = await dialog.showMessageBox(win, {
    type: "info",
    message: "Claude Code가 시트 파일을 읽고 고칠 수 있게 연결할까요?",
    detail: `AI가 볼 폴더를 고르면 Claude Code(터미널)에 wesheet를 사용자 범위로 등록해요 (claude mcp add-json --scope user). 어느 폴더에서 Claude Code를 켜도 쓸 수 있어요. 폴더는 Claude Desktop·ChatGPT 연결과 같이 써요.\n${WHAT_AI_CAN_DO}`,
    buttons: ["폴더 고르고 연결", "취소"],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
  });
  if (response !== 0) return false;
  const folders = await pickAiFolders(win);
  if (!folders) return false;
  settings.set("aiFolders", folders);
  broadcast("ai:settings", { aiFolders: folders });
  const claude = claudeCodeConfig.findClaude();
  if (!claude) {
    await offerClaudeCodeRequest(win, "Claude Code(claude 명령)를 찾지 못했어요.", claudeNotFoundDetail(), { notFound: true });
    return false;
  }
  try {
    await claudeCodeConfig.connect(claude, aiEntry());
  } catch (error) {
    await offerClaudeCodeRequest(win, "Claude Code에 등록하지 못했어요.", error.message);
    return false;
  }
  claudeCodeConnected = true;
  refreshMenu();
  broadcast("ai:settings", { aiConnected: true });
  if (opening) return true;
  const { response: next } = await dialog.showMessageBox(win && !win.isDestroyed() ? win : undefined, {
    type: "info",
    message: "Claude Code에 연결했어요.",
    detail:
      "[Claude Code 열기]를 누르면 새 터미널 창에 Claude Code가 지금 보는 파일의 폴더에서 열려요. " +
      `이미 켜 둔 Claude Code는 새로 열거나 대화창에서 /mcp를 누르면 이 앱의 도구가 보여요.\n${EXAMPLES}\n\nAI가 볼 폴더:\n${folders.join("\n")}`,
    buttons: ["Claude Code 열기", "확인"],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
  });
  if (next === 0) await openClaudeCode();
  return true;
};

/** 읽기만 하는 wesheet 도구. 앱에서 연 Claude Code 창에서는 묻지 않고 쓴다 (고치는 도구는 Claude Code가 그대로 묻는다) */
const READ_ONLY_TOOLS = require("../mcp/server.cjs")
  .TOOLS.filter((tool) => tool.annotations?.readOnlyHint === true)
  .map((tool) => tool.name);

/** 새로 연 Claude Code의 첫 부탁: wesheet에 붙었는지 바로 보이게 지금 보는 파일만 확인한다 (시트 내용은 읽지 않는다) */
const CLAUDE_CODE_PROMPT = "wesheet 도구(get_open_workbooks)로 지금 wesheet에서 보는 파일과 시트를 확인하고, 그 시트로 무엇을 도와줄지 짧게 물어봐 줘.";

/**
 * 새 터미널 창에 Claude Code를 연다. 아직 연결하지 않았으면 먼저 연결한다.
 * 지금 보는 파일의 폴더(없으면 AI가 볼 폴더)에서 연다.
 */
const openClaudeCode = async () => {
  const state = focusedState();
  const win = state?.win;
  if (await portableBlocked(win, "Claude Code")) return;
  const claude = claudeCodeConfig.findClaude();
  if (!claude) {
    await offerClaudeCodeRequest(win, "Claude Code(claude 명령)를 찾지 못했어요.", claudeNotFoundDetail(), { notFound: true });
    return;
  }
  // 켤 때 확인이 아직 끝나지 않았을 수 있어 한 번 더 본다
  if (!claudeCodeConnected) claudeCodeConnected = await claudeCodeConfig.isConnected(claude).catch(() => false);
  if (!claudeCodeConnected && !(await connectClaudeCode({ opening: true }))) return;
  const cwd = claudeCodeConfig.startFolder({ activeFile: state?.filePath || null, folders: settings.get("aiFolders") || [] });
  try {
    await claudeCodeConfig.openTerminal({ claude, cwd, prompt: CLAUDE_CODE_PROMPT, readOnlyTools: READ_ONLY_TOOLS });
  } catch (error) {
    await showError(win, "Claude Code를 열지 못했어요.", error.message);
    return;
  }
  refreshMenu();
  broadcast("ai:settings", { aiConnected: true });
  notifyFocused(`Claude Code를 새 창에서 열었어요: ${cwd}`);
};

const disconnectClaudeCode = async () => {
  const win = focusedState()?.win;
  const claude = claudeCodeConfig.findClaude();
  if (!claude) {
    await showError(win, "Claude Code(claude 명령)를 찾지 못했어요.", `터미널에서 이 명령으로 뺄 수 있어요:\nclaude mcp remove --scope user ${claudeCodeConfig.SERVER_NAME}`);
    return;
  }
  try {
    await claudeCodeConfig.disconnect(claude);
  } catch (error) {
    await showError(win, "Claude Code 연결을 끊지 못했어요.", error.message);
    return;
  }
  claudeCodeConnected = false;
  refreshMenu();
  broadcast("ai:settings", { aiConnected: anyAiConnected() });
  await showInfo(win, "Claude Code 연결을 끊었어요.", "Claude Code를 새로 열면 반영돼요.");
};

/** AI가 폴더를 보려고 할 때 사용자에게 묻는다 (request_folder_access). [허락]을 눌러야만 true */
const askFolderAccess = async ({ folder, reason }) => {
  const host = focusedHost();
  const win = host?.win && !host.win.isDestroyed() ? host.win : undefined;
  if (win) {
    if (win.isMinimized()) win.restore();
    win.show();
    win.focus();
  }
  // 드라이브 전체·사용자 폴더 전체처럼 넓은 곳은 따로 알린다
  const wide = samePath(path.parse(folder).root, folder) || samePath(path.resolve(folder), path.resolve(app.getPath("home")));
  const { response } = await dialog.showMessageBox(win, {
    type: "question",
    title: "AI가 볼 폴더",
    message: `AI가 이 폴더를 보려고 해요: ${folder}`,
    detail:
      `${reason ? `AI가 적은 까닭: ${reason}\n\n` : ""}` +
      `${wide ? "⚠ 드라이브(또는 사용자 폴더) 전체예요. 시트 파일이 있는 폴더만 고르는 편이 안전해요.\n\n" : ""}허락하면 AI가 이 폴더 안의 시트 파일을 읽고 고칠 수 있어요. ` +
      "AI가 읽은 시트 내용은 Claude·ChatGPT로 보내져요. 메뉴 AI → 'AI가 볼 폴더…'에서 언제든 바꿀 수 있어요.",
    buttons: ["허락", "거절"],
    defaultId: 1,
    cancelId: 1,
    noLink: true,
  });
  return response === 0;
};

/** 예전 이름(wenote sheet, 'wenote-sheet')으로 넣은 AI 연결을 'wesheet'로 옮긴다 (설치판만, 한 번) */
const migrateFormerAi = () => {
  if (!app.isPackaged || process.env.PORTABLE_EXECUTABLE_FILE || settings.get("formerAiMigrated")) return;
  formerName.migrateDesktopAi({ entry: aiEntry(), claudeConfig, chatgptConfig });
};
const migrateFormerClaudeCode = async () => {
  if (!app.isPackaged || process.env.PORTABLE_EXECUTABLE_FILE || settings.get("formerAiMigrated")) return;
  try {
    await formerName.migrateClaudeCode({ entry: aiEntry(), claudeCodeConfig });
    settings.set("formerAiMigrated", true);
  } catch {
    // claude가 답하지 않으면 다음에 켤 때 다시 옮긴다
  }
};

/** 설치판을 옮기거나 새로 설치해 실행 파일 자리가 바뀌었으면 연결 설정을 따라 고친다 (연결한 경우에만) */
const refreshAiEntries = () => {
  if (!app.isPackaged || process.env.PORTABLE_EXECUTABLE_FILE) return;
  for (const config of [claudeConfig, chatgptConfig]) {
    try {
      config.refreshServerEntry(aiEntry());
    } catch {
      // 다음에 연결 메뉴에서 오류를 확인할 수 있다
    }
  }
};

const broadcast = (channel, payload) => {
  for (const state of documents.values()) if (!state.contents.isDestroyed()) state.contents.send(channel, payload);
};

// ── AI 통로: MCP 서버의 부탁을 시트 화면에 넘긴다 ─────────────────────

let aiRequestSerial = 0;
const aiPending = new Map();

/** 시트 화면에 AI 부탁을 보내고 답을 기다린다 */
const askTab = (state, method, params, timeout = 90_000) =>
  new Promise((resolve, reject) => {
    if (!state || state.closed || state.contents.isDestroyed()) {
      reject(Object.assign(new Error("그 탭이 없어요."), { code: "NO_TAB" }));
      return;
    }
    aiRequestSerial += 1;
    const id = aiRequestSerial;
    const timer = setTimeout(() => {
      aiPending.delete(id);
      reject(Object.assign(new Error("시트 화면이 답하지 않아요."), { code: "TIMEOUT" }));
    }, timeout);
    aiPending.set(id, { state, resolve, reject, timer });
    state.contents.send("ai:request", { id, method, params });
  });

const rejectAiRequests = (state, message) => {
  for (const [id, pending] of aiPending) {
    if (pending.state !== state) continue;
    clearTimeout(pending.timer);
    aiPending.delete(id);
    pending.reject(Object.assign(new Error(message), { code: "NO_TAB" }));
  }
};

ipcMain.on("ai:response", (_event, { id, result, error }) => {
  const pending = aiPending.get(id);
  if (!pending) return;
  clearTimeout(pending.timer);
  aiPending.delete(id);
  if (error) pending.reject(Object.assign(new Error(error.message || "처리하지 못했어요."), { code: error.code || "APP" }));
  else pending.resolve(result);
});

/** 시트 화면이 문서를 다 읽을 때까지 기다린다 */
const whenReady = (state, timeout = 30_000) =>
  state.ready
    ? Promise.resolve(state)
    : new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(Object.assign(new Error("파일을 여는 데 너무 오래 걸려요."), { code: "TIMEOUT" })), timeout);
        state.waiters.push(() => {
          clearTimeout(timer);
          resolve(state);
        });
      });

const tabOf = (id) => {
  const state = documents.get(Number(id));
  if (!state || !state.hasDoc) throw Object.assign(new Error(`tab:${id} 파일이 없어요. get_open_workbooks로 다시 확인해 주세요.`), { code: "NO_TAB" });
  return state;
};

const showTab = (state) => {
  activateTab(state.host, state.id);
  if (state.win.isMinimized()) state.win.restore();
};

const aiHandlers = {
  ping: async () => ({ version: app.getVersion(), pid: process.pid }),
  list: async () => openDocumentList(),
  open: async ({ path: filePath, reveal = false, sheet = null }) => {
    if (typeof filePath !== "string" || !isSheetPath(filePath)) throw Object.assign(new Error("시트 파일(xlsx·xlsm·csv·tsv) 경로가 필요해요."), { code: "BAD_PATH" });
    const resolved = path.resolve(filePath);
    let state = [...documents.values()].find((item) => samePath(item.filePath, resolved));
    if (!state) {
      const bytes = await readSheetFile(resolved);
      // 읽는 동안 다른 곳(다시 열기, 사용자)에서 같은 파일을 열었으면 그 탭을 쓴다
      state = [...documents.values()].find((item) => samePath(item.filePath, resolved));
      if (!state) {
        if (!hosts.size) createWindow({});
        state = openDoc({ filePath: resolved, bytes, reveal }, focusedState());
      }
    }
    showTab(state);
    await whenReady(state);
    if (sheet) await askTab(state, "select", { sheet }).catch(() => {});
    return { tab: state.id, title: displayName(state) };
  },
  focus: async ({ tab, sheet = null }) => {
    const state = tabOf(tab);
    showTab(state);
    if (sheet) await askTab(state, "select", { sheet }).catch(() => {});
    return { tab: state.id };
  },
  read: async ({ tab, command, args }) => {
    const state = tabOf(tab);
    await whenReady(state);
    return askTab(state, "read", { command, args });
  },
  apply: async ({ tab, command, args }) => {
    const state = tabOf(tab);
    showTab(state);
    await whenReady(state);
    const result = await askTab(state, "apply", { command, args });
    return { ...result, title: displayName(state) };
  },
  save: async ({ tab, path: target }) => {
    const state = tabOf(tab);
    await whenReady(state);
    return askTab(state, "save", { path: target || null });
  },
  undo: async ({ tab, steps }) => {
    const state = tabOf(tab);
    showTab(state);
    return askTab(state, "undo", { steps });
  },
  /** AI가 볼 폴더 더하기: 사용자가 [허락]을 눌러야만 더한다 */
  requestFolder: async ({ path: target, reason }) => {
    const result = await requestFolderAccess({
      path: target,
      reason,
      getFolders: () => settings.get("aiFolders") || [],
      setFolders: (folders) => {
        settings.set("aiFolders", folders);
        broadcast("ai:settings", { aiFolders: folders });
      },
      ask: askFolderAccess,
    });
    return result;
  },
};

/** AI가 일하는 동안 탭에 표시한다 */
const onAiActivity = (method, params) => {
  const state = params.tab ? documents.get(Number(params.tab)) : focusedState();
  if (!state || state.contents.isDestroyed()) return;
  state.contents.send("ai:activity", { method, command: params.command || null });
  // 탭 줄에도 잠시 표시한다
  state.aiBusy = true;
  sendTabs(state.host);
  clearTimeout(state.aiBusyTimer);
  state.aiBusyTimer = setTimeout(() => {
    state.aiBusy = false;
    if (!state.closed) sendTabs(state.host);
  }, 4000);
};

// ── 메뉴 동작 ─────────────────────────────────────────────────────────

const codexConnection = createCodexConnection({
  app, dialog, shell, config: chatgptConfig, codex: codexConfig, entry: aiEntry,
  getWindow: () => focusedState()?.win,
  getFolder: () => { const state = focusedState(); return codexConfig.startFolder({ activeFile: state?.filePath, folders: settings.get("aiFolders") || [] }); },
  getFolders: () => settings.get("aiFolders") || [], pickFolders: pickAiFolders,
  saveFolders: (folders) => settings.set("aiFolders", folders),
  changed: () => { refreshMenu(); broadcast("ai:settings", { aiFolders: settings.get("aiFolders") || [], aiConnected: anyAiConnected() }); }, notify: notifyFocused, showError,
  prompt: CLAUDE_CODE_PROMPT, appName: "wesheet",
});

const menuActions = {
  connectCodex: () => codexConnection.connect(),
  openCodex: () => codexConnection.open(),
  disconnectCodex: () => codexConnection.disconnect(),
  send: sendToFocused,
  connectClaude,
  connectChatGPT,
  connectClaudeCode: () => connectClaudeCode(),
  openClaudeCode,
  chooseAiFolders,
  disconnectClaude: () => disconnect(claudeConfig, "Claude Desktop", "Claude Desktop을 다시 켜면 반영돼요."),
  disconnectChatGPT: () => codexConnection.disconnect("ChatGPT Desktop"),
  disconnectClaudeCode,
  newDocument: () => newDocument(),
  newWindow: () => createWindow({ newDocument: true, name: "새 시트" }),
  openDialog,
  openPaths: (paths) => openPaths(paths),
  clearRecent: () => {
    settings.clearRecent();
    refreshMenu();
  },
  showInFolder: () => {
    const state = focusedState();
    if (state?.filePath) shell.showItemInFolder(state.filePath);
  },
  closeTab: () => requestCloseTab(focusedState()),
  closeWindow: () => focusedHost()?.win.close(),
  nextTab: (step) => {
    const host = focusedHost();
    if (!host || host.tabs.length < 2) return;
    const index = host.tabs.findIndex((tab) => tab.id === host.activeId);
    activateTab(host, host.tabs[(index + step + host.tabs.length) % host.tabs.length].id);
  },
  toggleDevTools: () => focusedState()?.contents.toggleDevTools(),
  reload: () => focusedState()?.contents.reload(),
  showLicense: () => showTextFile("사용 라이선스", "LICENSE"),
  showNotices: () => showTextFile("제3자 라이선스 고지", "THIRD-PARTY-NOTICES.txt"),
  about: () =>
    dialog.showMessageBox(focusedHost()?.win, {
      type: "info",
      title: "wesheet 정보",
      message: `wesheet ${app.getVersion()}`,
      detail:
        "스프레드시트 편집기 — AI(Claude·ChatGPT)가 시트를 고치는 모습을 보며 함께 쓰는 표 계산\n\n" +
        "xlsx 파일은 공개 표준 Office Open XML(ECMA-376, ISO/IEC 29500)에 따라 읽고 씁니다.\n" +
        "Microsoft와 Excel은 Microsoft Corporation의 상표이고, Google Sheets는 Google LLC의 상표입니다. " +
        "wesheet는 이들 회사와 제휴·후원·승인 관계가 없는 독립 제품입니다.\n\n© WENIV",
      buttons: ["확인"],
    }),
};

// ── 화면과 주고받기 ───────────────────────────────────────────────────

ipcMain.handle("doc:initial", (event) => {
  const state = stateOf(event);
  return state ? payloadOf(state) : null;
});

/** 시트 화면이 문서를 다 읽었다 (AI가 기다리는 경우) */
ipcMain.on("doc:ready", (event, { hasDoc, loadId } = {}) => {
  const state = stateOf(event);
  if (!state || (loadId !== undefined && loadId !== state.loadId)) return;
  state.ready = true;
  state.hasDoc = !!hasDoc || state.hasDoc;
  state.bytes = null; // 화면이 받았으니 메모리에서 놓는다
  state.reveal = false;
  const waiters = state.waiters.splice(0);
  for (const resolve of waiters) resolve();
  sendTabs(state.host);
});

ipcMain.on("doc:dirty", (event, dirty) => {
  const state = stateOf(event);
  if (!state || state.dirty === !!dirty) return;
  state.dirty = !!dirty;
  updateTitle(state);
});

/** 탭에서 지금 보는 시트 (AI가 "이 시트"를 알 수 있게) */
ipcMain.on("doc:active-sheet", (event, name) => {
  const state = stateOf(event);
  if (!state || typeof name !== "string" || state.sheet === name) return;
  state.sheet = name.slice(0, 64);
  writeAiSession();
});

/** 오른쪽 클릭 메뉴의 잘라내기·복사·붙여넣기: 화면의 execCommand("paste")는 권한이 없어 막히므로, 편집 메뉴처럼 이 탭에 보낸다 */
ipcMain.on("doc:clipboard", (event, action) => {
  if (!stateOf(event) || !["copy", "cut", "paste"].includes(action)) return;
  event.sender[action]();
});

ipcMain.on("doc:set-name", (event, name) => {
  const state = stateOf(event);
  if (!state || typeof name !== "string") return;
  state.name = name.slice(0, 200);
  state.hasDoc = true;
  updateTitle(state);
});

ipcMain.handle("doc:open-paths", async (event, paths) => !!(await openPaths(paths, stateOf(event))));
ipcMain.handle("doc:open-dialog", () => openDialog());
ipcMain.handle("doc:new", (event) => {
  const state = stateOf(event);
  if (state && isBlank(state)) {
    state.newDocument = true;
    state.hasDoc = true;
    state.name = "새 시트";
    updateTitle(state);
    return true;
  }
  newDocument(state?.host);
  return false;
});

/** 저장 창을 띄워 경로를 고른다 (확장자로 형식을 정한다). 취소면 null */
ipcMain.handle("doc:pick-save-path", async (event, { suggestedName = "", format = "xlsx" } = {}) => {
  const state = stateOf(event);
  if (!state) return null;
  const baseName = suggestedName || displayName(state).replace(/\.[^.]+$/, "");
  const filters = saveFilters(format);
  const result = await dialog.showSaveDialog(state.win, {
    title: "다른 이름으로 저장",
    defaultPath: path.join(state.filePath ? path.dirname(state.filePath) : (settings.get("aiFolders") || [])[0] || app.getPath("documents"), `${baseName}.${filters[0].extensions[0]}`),
    filters,
  });
  if (result.canceled || !result.filePath) return null;
  return formatOfPath(result.filePath) ? result.filePath : `${result.filePath}.${filters[0].extensions[0]}`;
});

/** 묻기: 누른 버튼 번호를 돌려준다 (마지막 버튼이 취소) */
ipcMain.handle("doc:ask", async (event, { message, detail = "", buttons = ["확인", "취소"], type = "question" } = {}) => {
  const state = stateOf(event);
  const { response } = await dialog.showMessageBox(state?.win, { type, message, detail, buttons, defaultId: 0, cancelId: buttons.length - 1, noLink: true });
  return response;
});

/**
 * 저장. target(다른 이름으로 저장·AI의 save_as)이 없으면 지금 파일에 쓴다.
 * @returns {{ error } | { filePath, name, size }}
 */
ipcMain.handle("doc:save", async (event, { bytes, target = null, force = false }) => {
  const state = stateOf(event);
  if (!state) return { error: "파일을 찾지 못했어요." };
  const filePath = target || state.filePath;
  if (!filePath) return { error: "저장할 경로가 없어요." };
  try {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    // 열 때 잰 표가 있고 같은 파일에 쓰는 거면, 그 사이 다른 프로그램이 고쳤는지 보고 묻는다
    const expected = !force && state.stamp && samePath(filePath, state.filePath) ? state.stamp : null;
    await writeFileSafely(filePath, data, { expected });
    state.stamp = await stampOf(filePath).catch(() => null);
    state.filePath = filePath;
    state.name = null;
    state.hasDoc = true;
    rememberRecent(filePath);
    updateTitle(state);
    return { filePath, name: path.basename(filePath), size: data.length };
  } catch (error) {
    if (error.code === "FILE_CHANGED") return { conflict: true, error: await describeSaveError(error) };
    console.error("[wesheet] 저장 실패", error);
    return { error: await describeSaveError(error, filePath) };
  }
});

ipcMain.handle("doc:print", async (event) => {
  const state = stateOf(event);
  if (!state) return { error: "파일을 찾지 못했어요." };
  // 탭 화면의 배경색(책상 회색)이 쪽 여백에 칠해지지 않게 인쇄하는 동안 흰색으로
  state.view.setBackgroundColor("#ffffff");
  try {
    return await new Promise((resolve) => {
      state.contents.print({ printBackground: true, margins: { marginType: "none" } }, (success, reason) => {
        resolve(success ? { success } : /cancel/i.test(reason || "") ? { success: false, canceled: true } : { error: `인쇄하지 못했어요 (${reason}).` });
      });
    });
  } catch (error) {
    return { error: `인쇄하지 못했어요. ${error.message}` };
  } finally {
    if (!state.closed) state.view.setBackgroundColor("#e4e6ea");
  }
});

ipcMain.handle("doc:export-pdf", async (event, { suggestedName = "" } = {}) => {
  const state = stateOf(event);
  if (!state) return { error: "파일을 찾지 못했어요." };
  const baseName = suggestedName || displayName(state).replace(/\.[^.]+$/, "");
  const target =
    DEV && process.env.WESHEET_PDF_TO
      ? process.env.WESHEET_PDF_TO
      : (
          await dialog.showSaveDialog(state.win, {
            title: "PDF로 내보내기",
            defaultPath: path.join(state.filePath ? path.dirname(state.filePath) : app.getPath("documents"), `${baseName}.pdf`),
            filters: [{ name: "PDF", extensions: ["pdf"] }],
          })
        ).filePath;
  if (!target) return null;
  try {
    // 탭 화면의 배경색(책상 회색)이 PDF 쪽 여백에 칠해지지 않게
    state.view.setBackgroundColor("#ffffff");
    const pdf = await state.contents.printToPDF({ printBackground: true, preferCSSPageSize: true, margins: { top: 0, bottom: 0, left: 0, right: 0 }, generateDocumentOutline: false, displayHeaderFooter: false });
    await writeFileSafely(target, pdf);
    return { filePath: target };
  } catch (error) {
    return { error: await describeSaveError(error, target) };
  } finally {
    if (!state.closed) state.view.setBackgroundColor("#e4e6ea");
  }
});

ipcMain.on("settings:zoom", (_event, zoom) => {
  if (Number.isFinite(zoom)) settings.set("zoom", Math.max(30, Math.min(400, Math.round(zoom))));
});

ipcMain.on("app:menu", (_event, action) => {
  if (["connectClaude", "connectChatGPT", "connectClaudeCode", "openClaudeCode", "connectCodex", "openCodex", "chooseAiFolders"].includes(action)) menuActions[action]();
});

ipcMain.on("shell:open-link", (_event, url) => openLink(url));
ipcMain.on("shell:show-in-folder", (_event, filePath) => {
  if (typeof filePath === "string" && fs.existsSync(filePath)) shell.showItemInFolder(filePath);
});

ipcMain.on("window:close", (event, confirmed) => {
  const state = stateOf(event);
  if (!state) return;
  if (confirmed) {
    state.dirty = false;
    destroyTab(state);
  } else cancelClosing(state.host);
});

ipcMain.on("tabs:ready", (event) => sendTabs(hostOfSender(event)));
ipcMain.on("tabs:activate", (event, id) => {
  const host = hostOfSender(event);
  if (host) activateTab(host, id);
});
ipcMain.on("tabs:close", (_event, id) => requestCloseTab(documents.get(id)));
ipcMain.on("tabs:new", (event) => {
  const host = hostOfSender(event);
  if (host) addTab(host, { newDocument: true, name: "새 시트" });
});
ipcMain.on("tabs:move", (event, id, index) => {
  const host = hostOfSender(event);
  if (!host) return;
  const from = host.tabs.findIndex((tab) => tab.id === id);
  if (from < 0) return;
  const [tab] = host.tabs.splice(from, 1);
  host.tabs.splice(Math.max(0, Math.min(host.tabs.length, index)), 0, tab);
  sendTabs(host);
});

// ── 앱 ────────────────────────────────────────────────────────────────

/** 사용 안내 파일(xlsx)을 사용자 데이터 폴더에 만든다 (이미 있으면 그대로) */
const makeGuide = async () => {
  const file = path.join(app.getPath("userData"), "samples", "wesheet 사용 안내.xlsx");
  if (fs.existsSync(file)) return file;
  const { createGuideWorkbook } = await import(pathToFileURL(path.join(__dirname, "../xlsx/guide.js")).href);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, createGuideWorkbook({ appVersion: app.getVersion() }).toBytes());
  return file;
};

/** 앱 화면 파일을 wenote-sheet://app/ 주소로 내준다. app-fonts/는 desktop/fonts */
const serveApp = async (request) => {
  const url = new URL(request.url);
  const relative = decodeURIComponent(url.pathname).replace(/^\/+/, "");
  const fonts = relative.startsWith("app-fonts/");
  const base = fonts ? FONT_DIR : DIST;
  const file = path.normalize(path.join(base, fonts ? relative.slice("app-fonts/".length) : relative));
  if (url.host !== "app" || !file.startsWith(base + path.sep)) return new Response("Not found", { status: 404 });
  const response = await net.fetch(pathToFileURL(file).href).catch(() => null);
  if (!response || !response.ok) return new Response("Not found", { status: 404 });
  const type = MIME_TYPES[path.extname(file).toLowerCase()] || "application/octet-stream";
  return new Response(response.body, { status: 200, headers: { "Content-Type": type } });
};

const gotLock = DEV && process.env.WESHEET_SMOKE ? true : app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on("second-instance", (_event, argv, cwd) => {
    const files = filesFromArgv(argv, cwd);
    const fromAi = argv.includes("--from-ai");
    if (files.length) openPaths(files);
    else if (!hosts.size) createWindow({});
    const host = focusedHost();
    if (host && !fromAi) {
      if (host.win.isMinimized()) host.win.restore();
      host.win.focus();
    }
  });

  app.on("open-file", (event, filePath) => {
    event.preventDefault();
    if (app.isReady()) openPaths([filePath]);
    else pendingOpen.push(filePath);
  });

  app.whenReady().then(async () => {
    settings = createSettings(app.getPath("userData"));
    migrateFormerAi();
    refreshAiEntries();
    nativeTheme.themeSource = "light";
    protocol.handle(APP_SCHEME, serveApp);
    session.defaultSession.setPermissionRequestHandler((_contents, _permission, callback) => callback(false));
    refreshMenu();
    bridge = startBridge({ userDataDir: app.getPath("userData"), version: app.getVersion(), handlers: aiHandlers, onActivity: onAiActivity });
    // Claude Code 연결 여부는 claude 명령으로만 알 수 있어 뒤에서 확인한다 (점검 중에는 실제 claude를 부르지 않는다)
    if (!(DEV && process.env.WESHEET_SMOKE)) migrateFormerClaudeCode().finally(() => refreshClaudeCodeState().catch(() => {}));

    const files = [...pendingOpen, ...filesFromArgv(process.argv, process.cwd())];
    createWindow({});
    if (files.length) await openPaths(files, focusedState());
    else if (!settings.get("guideShown") && !process.argv.includes("--from-ai") && !(DEV && process.env.WESHEET_SMOKE)) {
      // 처음 켤 때 사용 안내 파일(xlsx)을 만들어 연다
      settings.set("guideShown", true);
      const guide = await makeGuide().catch(() => null);
      if (guide) await openPaths([guide], focusedState());
    } else {
      const reopen = (settings.get("openFiles") || []).filter((file) => fs.existsSync(file));
      if (reopen.length) await openPaths(reopen, focusedState());
    }

    app.on("activate", () => {
      if (!hosts.size) createWindow({});
    });
  });

  app.on("before-quit", () => {
    quitting = true;
  });

  app.on("will-quit", () => {
    clearTimeout(sessionTimer);
    bridge?.stop();
  });

  app.on("window-all-closed", () => {
    if (!isMac || quitting) app.quit();
  });
}
