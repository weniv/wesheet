// 웹 버전의 window.wsheet. 시트 화면(desktop/renderer)은 데스크톱과 같은 코드를 쓰고, 이 통로만 바꾼다.
//
// 데스크톱(desktop/preload.cjs → main.cjs)이 하던 일을 이렇게 나눈다:
//   - 탭·창 제목·닫을 때 묻기·파일 열기·최근 파일·묻는 창 → 탭 틀(web/client/host, 이 화면을 iframe으로 띄운 맨 위 창)
//   - 저장·인쇄 → 이 화면 (브라우저 파일 접근 API, 인쇄 창)
// 시트를 읽고 고치고 묶는 일은 데스크톱처럼 화면(desktop/xlsx)이 하므로 서버로 보내는 것이 없다.
// AI 연결(MCP)은 PC 설치형에만 있다. 화면의 AI 단추·패널은 그대로 두고, 연결을 누르면 탭 틀이 내려받는 곳을 알린다.
import { getSetting, recentFiles, setSetting } from "../shared/store.js";
import { printWindow } from "../../../desktop/renderer/print/pages.js";
import { canSaveHandles, describeWriteError, download, ensureWritable, extOf, pickSaveHandle, writeHandle } from "../shared/files.js";
import { isMac, shortcutOf, TAB_KEYS } from "../shared/keys.js";

const host = (() => {
  try {
    return window.parent !== window ? window.parent.wsheetHost || null : null;
  } catch {
    return null;
  }
})();
if (!host) {
  // 시트 화면만 따로 열었으면 탭 틀로 간다
  window.location.replace("./");
  throw new Error("wesheet: 탭 틀에서 열어야 해요.");
}

const EVENTS = ["doc:load", "menu:command", "app:close-request", "app:recent", "app:notice", "ai:request", "ai:activity", "ai:settings"];
const listeners = new Map(EVENTS.map((channel) => [channel, new Set()]));
const emit = (channel, payload) => {
  for (const listener of listeners.get(channel)) {
    try {
      listener(payload);
    } catch (error) {
      console.error(error);
    }
  }
};

// ── 이 탭의 파일 ────────────────────────────────────────────────────
const doc = {
  /** 저장할 파일 (파일 접근 API로 열었거나 저장한 파일). 없으면 저장할 때 고른다 */
  handle: null,
  revision: null,
  name: null,
  loadId: 0,
};
const displayName = () => doc.name || "새 탭";

const describeTime = (time) => {
  const date = new Date(time);
  const now = new Date();
  const hm = date.toLocaleTimeString("ko-KR", { hour: "2-digit", minute: "2-digit" });
  if (date.toDateString() === now.toDateString()) return `오늘 ${hm}에 열었어요`;
  return `${date.toLocaleDateString("ko-KR", { month: "long", day: "numeric" })} ${hm}에 열었어요`;
};

/** 시작 화면의 최근 파일 (StartScreen은 { path, name, folder }도 받는다) */
const recentList = async () =>
  (await recentFiles()).map((entry) => ({ path: `recent:${entry.id}`, name: entry.name, folder: describeTime(entry.opened) }));

/**
 * 탭 틀이 준 파일(spec)로 화면에 보낼 내용을 만든다 (desktop main.cjs payloadOf)
 * spec: { kind: "sheet", name, bytes, handle } | { kind: "new", name } | {} (시작 화면)
 */
const payloadOf = async (spec = {}) => {
  doc.loadId += 1;
  doc.handle = spec.handle || null;
  doc.revision = spec.revision || null;
  doc.name = spec.name || null;
  return {
    tabId: 0,
    loadId: doc.loadId,
    // 상태 줄에 보일 이름 (웹에는 파일 경로가 없다). 저장할 곳이 있는 파일만 "경로"가 있다
    filePath: spec.kind === "sheet" && spec.handle ? spec.name : null,
    name: displayName(),
    format: spec.kind === "sheet" ? extOf(spec.name) || "xlsx" : "xlsx",
    bytes: spec.kind === "sheet" ? spec.bytes : null,
    newDocument: spec.kind === "new",
    reveal: false,
    recentFiles: spec.kind ? [] : await recentList(),
    zoom: getSetting("zoom"),
    aiFolders: [],
    aiConnected: false,
  };
};

// ── 끌어다 놓은 파일 ────────────────────────────────────────────────
// 화면은 끌어놓은 파일을 pathForFile로 "경로"로 바꿔 openPaths에 넘긴다. 웹에는 경로가 없어
// 파일을 표에 적어 두고 그 표의 이름을 돌려준다. 끌어놓을 때 파일 접근 핸들도 받아 두면 그 파일에 다시 저장할 수 있다.
const fileTokens = new Map();
let tokenCounter = 0;
let droppedHandles = new Map();
const fileKey = (file) => `${file.name}\u0000${file.size}\u0000${file.lastModified}`;

window.addEventListener(
  "drop",
  (event) => {
    droppedHandles = new Map();
    for (const item of event.dataTransfer?.items || []) {
      if (item.kind !== "file" || typeof item.getAsFileSystemHandle !== "function") continue;
      const file = item.getAsFile();
      if (!file) continue;
      const handle = item.getAsFileSystemHandle().then((value) => (value?.kind === "file" ? value : null), () => null);
      droppedHandles.set(fileKey(file), handle);
    }
  },
  true
);

const tokenFor = (file) => {
  tokenCounter += 1;
  fileTokens.set(String(tokenCounter), { file, handle: droppedHandles.get(fileKey(file)) || null });
  return `webfile:${tokenCounter}/${file.name}`;
};

/** 경로(표 이름)들을 { file, handle } 또는 { recentId }로 */
const resolvePaths = async (paths) => {
  const out = [];
  for (const item of paths || []) {
    if (typeof item !== "string") continue;
    if (item.startsWith("recent:")) {
      out.push({ recentId: item.slice("recent:".length) });
      continue;
    }
    const match = /^webfile:(\d+)\//.exec(item);
    const entry = match && fileTokens.get(match[1]);
    if (!entry) continue;
    fileTokens.delete(match[1]);
    out.push({ file: entry.file, handle: entry.handle ? await entry.handle : null });
  }
  return out;
};

// ── 저장 ────────────────────────────────────────────────────────────
// 화면은 데스크톱처럼 ① 저장할 곳을 고르고(pickSavePath, 확장자로 형식이 정해진다) ② 그 형식의 바이트를 만들어 쓴다(save).
// 웹에는 경로가 없으니 고른 곳을 표에 적어 두고 "webpath:번호/이름.확장자"를 경로로 돌려준다.
// 파일 접근 API가 없으면 "download:이름.확장자"를 돌려주고 저장할 때 내려받는다.
const savePaths = new Map();
let saveCounter = 0;
const baseOf = (name) => String(name || "").replace(/\.[^.]+$/, "");

const pickSavePath = async ({ suggestedName = "", format = "xlsx" } = {}) => {
  const baseName = suggestedName || baseOf(displayName()) || "시트";
  const ext = format || "xlsx";
  if (canSaveHandles()) {
    try {
      const handle = await pickSaveHandle(`${baseName}.${ext}`, ext);
      if (!handle) return null;
      saveCounter += 1;
      savePaths.set(String(saveCounter), handle);
      return `webpath:${saveCounter}/${handle.name}`;
    } catch (error) {
      // 고르기 창을 띄우지 못했으면(누른 직후가 아닐 때 등) 내려받는다
      console.warn("[wesheet] 저장 창을 띄우지 못해 내려받아요.", error);
    }
  }
  return `download:${baseName}.${ext}`;
};

/**
 * 저장 (desktop main.cjs doc:save). target이 없거나 지금 파일이면 연 파일에, 고른 곳이면 그곳에 쓴다.
 * @returns {Promise<{ error } | { filePath, name, size }>}
 */
const save = async ({ bytes, target = null }) => {
  let handle = null;
  let fileName = null;
  const picked = /^webpath:(\d+)\//.exec(target || "");
  if (picked) {
    handle = savePaths.get(picked[1]) || null;
    savePaths.delete(picked[1]);
    if (!handle) return { error: "저장할 곳을 다시 골라 주세요." };
  } else if (target?.startsWith("download:")) fileName = target.slice("download:".length);
  else if (doc.handle) handle = doc.handle;
  else fileName = target ? target.split("/").pop() : `${baseOf(displayName()) || "시트"}.xlsx`;

  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  try {
    if (handle) {
      if (!(await ensureWritable(handle))) return { error: "이 파일에 저장하려면 쓰기를 허락해 주세요. 다른 이름으로 저장할 수도 있어요." };
      doc.revision = await writeHandle(handle, data, handle === doc.handle ? doc.revision : null);
      fileName = handle.name;
    } else download(data, fileName);
  } catch (error) {
    return { error: describeWriteError(error) };
  }
  doc.handle = handle;
  if (!doc.handle) doc.revision = null;
  doc.name = fileName;
  host.saved(window, { name: fileName, handle });
  return { filePath: handle ? fileName : `내려받기 폴더/${fileName}`, name: fileName, size: data.length };
};

// ── 인쇄·PDF ────────────────────────────────────────────────────────
// 화면(App.jsx)이 인쇄용 표를 그린 뒤 부른다. 이 시트 화면(iframe)만 인쇄한다.
// PDF는 브라우저 인쇄 창의 "PDF로 저장"으로 만든다 (Electron printToPDF가 없다).
const printHere = (title) => printWindow(window, title);

// ── 글쇠 (메뉴 단축키) ──────────────────────────────────────────────
window.addEventListener(
  "keydown",
  (event) => {
    if (event.defaultPrevented || event.isComposing || document.querySelector(".print-preview[open]")) return;
    const shortcut = shortcutOf(event);
    if (!shortcut) return;
    event.preventDefault();
    // 화면(App.jsx)·표가 같은 글쇠를 또 받지 않게 한다
    event.stopImmediatePropagation();
    if (shortcut.command) emit("menu:command", shortcut.command);
    else host.action(window, shortcut.action);
  },
  true
);

// ── 통로 ────────────────────────────────────────────────────────────
let initial = null;

window.wsheet = {
  platform: isMac ? "darwin" : "win32",
  web: true,
  shortcuts: TAB_KEYS,
  getInitialDocument: () => {
    if (!initial) initial = payloadOf(host.attach(window, bridgeForHost));
    return initial;
  },
  ready: (hasDoc, loadId) => {
    if (loadId === undefined || loadId === doc.loadId) {
      // 열기에 실패했으면 쥐고 있던 파일 핸들도 놓는다
      if (!hasDoc) doc.handle = null;
      host.ready(window, !!hasDoc);
    }
  },
  setDirty: (dirty) => host.setDirty(window, !!dirty),
  setName: (name) => {
    if (typeof name !== "string") return;
    doc.handle = null;
    doc.name = name.slice(0, 200);
    host.setName(window, doc.name);
  },
  // 웹에는 AI 연결이 없어 지금 보는 시트를 알릴 곳이 없다
  setActiveSheet: () => {},
  openPaths: async (paths) => host.openEntries(window, await resolvePaths(paths)),
  openDialog: () => host.openDialog(window),
  /** 새 시트. 이 탭이 시작 화면이면 true (이 탭에 만든다), 아니면 새 탭을 연다 */
  newDocument: () => {
    const here = host.newDocument(window);
    if (here) doc.name = "새 시트";
    return Promise.resolve(here);
  },
  pickSavePath,
  save,
  /** 묻기: { message, detail, buttons: [글…], type } → 누른 버튼 번호 (마지막이 취소) */
  ask: async ({ message, detail = "", buttons = ["확인", "취소"] } = {}) => {
    const answer = await host.ask({
      message,
      detail,
      buttons: buttons.map((label, index) => ({ id: String(index), label, primary: index === 0 })),
      cancelId: String(buttons.length - 1),
    });
    return Number(answer);
  },
  print: async () => printHere(baseOf(displayName())),
  exportPdf: async ({ suggestedName = "" } = {}) => {
    host.toast("인쇄 창의 '대상'에서 'PDF로 저장'을 고르면 PDF로 내보내요.", 6000);
    const result = await printHere(suggestedName || baseOf(displayName()));
    // 어디에 저장했는지 알 수 없으니 화면에 "내보냈어요"를 띄우지 않는다
    return result.error ? result : null;
  },
  setZoom: (zoom) => {
    if (Number.isFinite(zoom)) setSetting("zoom", Math.max(30, Math.min(400, Math.round(zoom))));
  },
  /** 메뉴 동작 (AI 연결 등). 웹에서는 PC 설치형 안내 */
  menu: (action) => host.menu(window, action),
  // AI 부탁이 오지 않으므로 답할 일도 없다
  answerAi: () => {},
  openLink: (url) => {
    try {
      const parsed = new URL(url);
      if (["http:", "https:", "mailto:"].includes(parsed.protocol)) window.open(parsed.href, "_blank", "noopener,noreferrer");
    } catch {
      // 잘못된 주소는 무시한다
    }
  },
  // 웹에서는 파일 위치를 열 수 없다
  showInFolder: () => {},
  answerClose: (confirmed) => host.answerClose(window, !!confirmed),
  pathForFile: (file) => (file ? tokenFor(file) : ""),
  on: (channel, listener) => {
    if (!listeners.has(channel)) throw new Error(`알 수 없는 이벤트: ${channel}`);
    listeners.get(channel).add(listener);
    return () => listeners.get(channel).delete(listener);
  },
};

/** 탭 틀이 이 화면에 알리는 것 (desktop main.cjs가 webContents.send로 보내던 것) */
const bridgeForHost = {
  load: async (spec) => emit("doc:load", await payloadOf(spec)),
  command: (command) => emit("menu:command", String(command)),
  closeRequest: () => emit("app:close-request", "save"),
  recentChanged: async () => emit("app:recent", await recentList()),
  /** 탭 틀의 "이미 연 파일인가" 확인 */
  handle: () => doc.handle,
  name: () => displayName(),
};
