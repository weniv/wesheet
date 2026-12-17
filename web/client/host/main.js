// wesheet 웹 — 탭 틀 (데스크톱 desktop/main/main.cjs의 창·탭 관리를 브라우저 한 화면에서)
//
// 메뉴 줄, 탭 줄(desktop/renderer/tabs/tabs.js 그대로), 탭마다 시트 화면 하나(doc.html을 띄운 iframe).
// 시트 화면은 window.wsheetHost로 부탁하고(web/client/doc/bridge.js), 틀은 시트 화면이 넘겨준 통로(bridge)로 알린다.
import { createMenuBar } from "./menu.js";
import { fileRevision } from "../shared/fileSafety.js";
import { downloadItems } from "./family.js";
import { alertDialog, askDialog, toast } from "./dialogs.js";
import { clearRecent, getRecent, getSetting, recentFiles, rememberRecent, removeRecent, setSetting } from "../shared/store.js";
import { canPickHandles, isSheetFile, pickFiles, readSheet } from "../shared/files.js";
import { isMac, MOD, shortcutOf, TAB_KEYS } from "../shared/keys.js";
import "./host.css";
import { trackPageview } from "./analytics.js";
import { desktopOnlyLabel } from "./desktopOnly.js";

trackPageview();

const frames = document.querySelector(".frames");
const VERSION = __APP_VERSION__;
/** 같은 버전의 공개 설치 파일로 바로 연결한다. */
const DOWNLOAD_URL = `https://github.com/weniv/wenote-releases/releases/tag/wesheet-v${VERSION}`;
const GUIDE_NAME = "wesheet 사용 안내.xlsx";

/** 탭: { id, frame, bridge, spec, name, handle, dirty, hasDoc, attached } */
let tabs = [];
let activeId = null;
let tabCounter = 0;
let closedIndex = 0;
let tabListener = null;

const tabOf = (win) => tabs.find((tab) => tab.frame.contentWindow === win);
const activeTab = () => tabs.find((tab) => tab.id === activeId);
const displayName = (tab) => tab.name || "새 탭";
// 손대지 않은 시작 화면 탭 (파일을 열면 새 탭 대신 이 탭에 연다)
const isBlank = (tab) => tab && tab.attached && !tab.hasDoc && !tab.dirty && !tab.name;

// ── 탭 줄 (tabs.js가 쓰는 통로: desktop/tabsPreload.cjs와 같은 모양) ──
const sendTabs = () => {
  tabListener?.({
    tabs: tabs.map((tab) => ({ id: tab.id, title: displayName(tab), dirty: tab.dirty, path: tab.handle ? tab.name : "", ai: false })),
    activeId,
  });
  const tab = activeTab();
  document.title = tab ? `${tab.dirty ? "● " : ""}${displayName(tab)} - wesheet` : "wesheet";
};

window.sheetTabs = {
  shortcuts: TAB_KEYS,
  onUpdate: (listener) => {
    tabListener = listener;
  },
  ready: () => sendTabs(),
  activate: (id) => activate(id),
  close: (id) => requestClose(tabs.find((tab) => tab.id === id)),
  // 데스크톱처럼 + 단추는 새 시트
  newTab: () => createTab({ kind: "new", name: "새 시트" }),
  move: (id, index) => {
    const from = tabs.findIndex((tab) => tab.id === id);
    if (from < 0) return;
    const [tab] = tabs.splice(from, 1);
    tabs.splice(Math.max(0, Math.min(tabs.length, index)), 0, tab);
    sendTabs();
  },
};

const focusActive = () => {
  if (document.querySelector(".host-backdrop")) return;
  const tab = activeTab();
  if (tab) tab.frame.contentWindow?.focus();
};

const activate = (id) => {
  const tab = tabs.find((item) => item.id === id);
  if (!tab) return;
  activeId = id;
  // 숨긴 탭도 크기는 그대로 둔다 (표 크기를 0으로 재지 않게 display:none을 쓰지 않는다)
  for (const item of tabs) item.frame.classList.toggle("is-active", item.id === id);
  sendTabs();
  focusActive();
};

/** 탭을 연다. spec: { kind: "sheet", name, bytes, handle } | { kind: "new", name } | 없음(시작 화면) */
const createTab = (spec = null) => {
  tabCounter += 1;
  const frame = document.createElement("iframe");
  frame.className = "doc-frame";
  frame.title = "시트";
  frame.src = "doc.html";
  const tab = { id: tabCounter, frame, bridge: null, spec, name: spec?.name || null, handle: spec?.handle || null, dirty: false, hasDoc: !!spec, attached: false };
  const at = tabs.findIndex((item) => item.id === activeId);
  tabs.splice(at >= 0 ? at + 1 : tabs.length, 0, tab);
  frames.appendChild(frame);
  activate(tab.id);
  return tab;
};

const destroyTab = (tab) => {
  if (!tabs.includes(tab)) return;
  closedIndex = tabs.indexOf(tab);
  tabs = tabs.filter((item) => item !== tab);
  tab.frame.remove();
  // 브라우저에서는 창을 닫을 수 없으니 마지막 탭을 닫으면 시작 화면 탭을 하나 둔다
  if (!tabs.length) {
    createTab();
    return;
  }
  if (activeId === tab.id) activate(tabs[Math.min(tabs.length - 1, Math.max(0, closedIndex))].id);
  else sendTabs();
};

/** 탭을 닫는다. 고친 내용이 있으면 저장할지 묻고, 저장하면 화면이 저장을 마친 뒤 answerClose로 다시 온다 */
const requestClose = async (tab) => {
  if (!tab || tab.asking) return;
  if (tab.dirty && tab.bridge) {
    tab.asking = true;
    activate(tab.id);
    const answer = await askDialog({
      message: `'${displayName(tab)}'의 변경 내용을 저장할까요?`,
      detail: "저장하지 않으면 고친 내용이 사라져요.",
      buttons: [
        { id: "save", label: "저장", primary: true },
        { id: "discard", label: "저장 안 함" },
        { id: "cancel", label: "취소" },
      ],
      cancelId: "cancel",
    });
    tab.asking = false;
    if (answer === "save") tab.bridge.closeRequest();
    else if (answer === "discard") destroyTab(tab);
    else focusActive();
    return;
  }
  destroyTab(tab);
};

const nextTab = (step) => {
  if (tabs.length < 2) return;
  const index = tabs.findIndex((tab) => tab.id === activeId);
  activate(tabs[(index + step + tabs.length) % tabs.length].id);
};

// ── 파일 열기 ─────────────────────────────────────────────────────────

const broadcastRecent = () => {
  for (const tab of tabs) if (isBlank(tab)) tab.bridge?.recentChanged();
};

const remember = (handle) => {
  if (!handle) return;
  rememberRecent(handle)
    .then(broadcastRecent)
    .catch(() => {});
};

/** 최근 파일을 다시 연다 (읽기를 다시 허락받아야 할 수 있다) */
const resolveRecent = async (id) => {
  const entry = await getRecent(id).catch(() => null);
  if (!entry) {
    broadcastRecent();
    return null;
  }
  try {
    const options = { mode: "read" };
    if ((await entry.handle.queryPermission(options)) !== "granted" && (await entry.handle.requestPermission(options)) !== "granted") {
      await alertDialog({ message: `'${entry.name}'을(를) 열지 못했어요.`, detail: "파일을 읽을 수 있게 허락해 주세요." });
      return null;
    }
    return { file: await entry.handle.getFile(), handle: entry.handle };
  } catch (error) {
    if (error?.name === "NotFoundError") {
      await removeRecent(id);
      broadcastRecent();
    }
    await alertDialog({ message: `'${entry.name}'을(를) 열지 못했어요.`, detail: error?.name === "NotFoundError" ? "파일이 없어요. 옮겼거나 지웠을 수 있어요." : error.message });
    return null;
  }
};

/** 이미 연 파일이면 그 탭 */
const findOpen = async (handle) => {
  for (const tab of tabs) {
    if (tab.handle && (await tab.handle.isSameEntry(handle).catch(() => false))) return tab;
  }
  return null;
};

/** 파일을 연다: 손대지 않은 시작 화면 탭이면 그 탭에, 아니면 새 탭으로 */
const openDoc = (spec, source) => {
  if (isBlank(source)) {
    Object.assign(source, { name: spec.name, handle: spec.handle || null, hasDoc: true, dirty: false });
    source.bridge.load(spec);
    activate(source.id);
    return source;
  }
  return createTab(spec);
};

/**
 * 파일을 탭으로 연다 (desktop main.cjs openPaths). 이미 연 파일이면 그 탭으로.
 * @param {Array<{ file?: File, handle?: FileSystemFileHandle, recentId?: string }>} entries
 */
const openEntries = async (entries, source = activeTab()) => {
  let reusable = source;
  for (const entry of entries || []) {
    let { file, handle = null } = entry;
    if (entry.recentId) {
      const found = await resolveRecent(entry.recentId);
      if (!found) continue;
      ({ file, handle } = found);
    }
    if (!file) continue;
    if (handle) {
      const opened = await findOpen(handle);
      if (opened) {
        activate(opened.id);
        continue;
      }
    }
    let bytes;
    try {
      bytes = await readSheet(file);
    } catch (error) {
      await alertDialog({ message: `'${file.name}'을(를) 열지 못했어요.`, detail: error.message });
      continue;
    }
    reusable = openDoc({ kind: "sheet", name: file.name, bytes, handle, revision: fileRevision(file) }, reusable);
    remember(handle);
  }
};

const openDialog = async (source = activeTab()) => {
  const entries = await pickFiles();
  if (entries) await openEntries(entries, source);
};

const newDocument = (source = activeTab()) => openDoc({ kind: "new", name: "새 시트" }, source);

// ── 사용 안내 (처음 들어왔을 때 한 번, 데스크톱과 같은 엔진으로 xlsx를 만든다) ──

const guideSpec = async () => {
  try {
    const { createGuideWorkbook } = await import("../../../desktop/xlsx/guide.js");
    return { kind: "sheet", name: GUIDE_NAME, bytes: createGuideWorkbook({ appVersion: VERSION }).toBytes(), handle: null };
  } catch (error) {
    console.error("[wesheet] 사용 안내를 만들지 못했어요.", error);
    return null;
  }
};

const openGuide = async () => {
  const spec = await guideSpec();
  if (spec) openDoc(spec, activeTab());
  else toast("사용 안내를 만들지 못했어요.");
};

// ── 시트 화면이 부탁하는 것 (desktop/preload.cjs → main.cjs ipcMain) ──

window.wsheetHost = {
  /** 시트 화면이 준비됐다. 열 파일(spec)을 돌려준다 */
  attach: (win, bridge) => {
    const tab = tabOf(win);
    if (!tab) return {};
    tab.bridge = bridge;
    tab.attached = true;
    const spec = tab.spec || {};
    // 바이트는 시트 화면이 가져가므로 틀에서는 놓는다
    tab.spec = null;
    return spec;
  },
  ready: (win, hasDoc) => {
    const tab = tabOf(win);
    if (!tab) return;
    tab.hasDoc = hasDoc || tab.hasDoc;
  },
  setDirty: (win, dirty) => {
    const tab = tabOf(win);
    if (!tab || tab.dirty === dirty) return;
    tab.dirty = dirty;
    sendTabs();
  },
  setName: (win, name) => {
    const tab = tabOf(win);
    if (!tab) return;
    Object.assign(tab, { name, handle: null, hasDoc: true });
    sendTabs();
  },
  saved: (win, { name, handle }) => {
    const tab = tabOf(win);
    if (!tab) return;
    Object.assign(tab, { name, handle: handle || null, hasDoc: true });
    sendTabs();
    remember(handle);
  },
  openEntries: (win, entries) => openEntries(entries, tabOf(win)),
  openDialog: (win) => openDialog(tabOf(win)),
  /** 새 시트: 이 탭이 시작 화면이면 이 탭에 만들고 true, 아니면 새 탭을 열고 false */
  newDocument: (win) => {
    const tab = tabOf(win);
    if (isBlank(tab)) {
      Object.assign(tab, { name: "새 시트", hasDoc: true });
      sendTabs();
      return true;
    }
    createTab({ kind: "new", name: "새 시트" });
    return false;
  },
  /** 닫기 요청("저장")에 답한다: 저장했으면 닫는다 */
  answerClose: (win, confirmed) => {
    const tab = tabOf(win);
    if (!tab) return;
    if (confirmed) {
      tab.dirty = false;
      destroyTab(tab);
    } else focusActive();
  },
  /** 시트 화면의 묻는 창 (데스크톱 dialog.showMessageBox) */
  ask: (options) => askDialog(options),
  menu: (_win, action) => {
    // AI 연결 단추(Claude Desktop·Claude Code 연결·열기·ChatGPT, 폴더)는 PC 설치형 안내
    const label = desktopOnlyLabel(action);
    if (label) desktopOnly(label);
  },
  toast: (message, timeout) => toast(message, timeout),
  action: (_win, name) => actions[name]?.(),
};

// ── 메뉴 ──────────────────────────────────────────────────────────────

const send = (command) => () => {
  activeTab()?.bridge?.command(command);
};

const showAbout = () =>
  alertDialog({
    message: `wesheet ${VERSION} (웹)`,
    detail:
      "스프레드시트 편집기 — 브라우저에서 쓰는 wesheet\n\n" +
      "시트는 이 브라우저 안에서만 열고 고쳐요. 서버로 보내지 않아요.\n최근 파일은 이 브라우저에만 남아요.\nAI 연결(Claude·ChatGPT·Claude Code)은 PC 설치형에서 쓸 수 있어요.\n\n" +
      "xlsx 파일은 공개 표준 Office Open XML(ECMA-376, ISO/IEC 29500)에 따라 읽고 씁니다.\n" +
      "Microsoft와 Excel은 Microsoft Corporation의 상표이고, Google Sheets는 Google LLC의 상표입니다. wesheet는 이들 회사와 제휴·후원·승인 관계가 없는 독립 제품입니다.\n\n© WENIV",
  });

const actions = {
  newDocument: () => newDocument(),
  closeTab: () => requestClose(activeTab()),
  open: () => openDialog(),
};

/** 끝 글자에 받침이 있으면 "은", 없으면 "는" (예: "Claude Code 연결은", "Claude Code 열기는") */
const topic = (word) => {
  const code = String(word).charCodeAt(String(word).length - 1) - 0xac00;
  return code >= 0 && code < 11172 && code % 28 === 0 ? "는" : "은";
};

/** PC 설치형에서만 되는 기능: 내려받는 곳을 알린다 (wenote 가족 웹판과 같다) */
const desktopOnly = async (feature) => {
  const answer = await askDialog({
    message: `${feature}${topic(feature)} PC 설치형 wesheet에서만 제공합니다.`,
    detail:
      "Windows·Mac용 wesheet를 설치한 뒤 메뉴 AI에서 Claude Desktop·Claude Code·ChatGPT Desktop·Codex에 연결하면, 채팅으로 부탁한 일을 AI가 시트 화면에서 바로 고치는 모습을 볼 수 있어요.",
    buttons: [
      { id: "download", label: "설치 파일 받기", primary: true },
      { id: "close", label: "닫기" },
    ],
    cancelId: "close",
  });
  if (answer === "download") window.open(DOWNLOAD_URL, "_blank", "noopener");
  else focusActive();
};

const clipboardHint = () => toast(`브라우저에서는 ${MOD}+X · ${MOD}+C · ${MOD}+V 단축키로 잘라내기·복사·붙여넣기를 해요.`);

const recentSubmenu = async () => {
  const list = await recentFiles();
  return list.length
    ? [
        ...list.map((entry) => ({ label: entry.name, onClick: () => openEntries([{ recentId: entry.id }]) })),
        { separator: true },
        {
          label: "목록 지우기",
          onClick: async () => {
            await clearRecent();
            broadcastRecent();
          },
        },
      ]
    : [{ label: "최근 파일 없음", disabled: true }];
};
// 최근 파일 하위 메뉴는 메뉴를 열기 전에 미리 읽어 둔다
let recentItems = [{ label: "최근 파일 없음", disabled: true }];
const refreshRecentMenu = () =>
  recentSubmenu()
    .then((items) => {
      recentItems = items;
    })
    .catch(() => {});

const template = () => [
  {
    label: "파일",
    items: () => [
      { label: "새 시트", hint: TAB_KEYS.newTab, onClick: actions.newDocument },
      { label: "새 창", onClick: () => window.open(window.location.href.split("#")[0], "_blank") },
      { label: "열기…", hint: `${MOD}+O`, onClick: actions.open },
      ...(canPickHandles() ? [{ label: "최근 파일", submenu: recentItems }] : []),
      { separator: true },
      { label: "저장", hint: `${MOD}+S`, onClick: send("save") },
      { label: "다른 이름으로 저장…", hint: `${MOD}+Shift+S`, onClick: send("saveAs") },
      { label: "PDF로 내보내기…", title: "인쇄 창에서 'PDF로 저장'을 골라요.", onClick: send("exportPdf") },
      { separator: true },
      { label: "인쇄…", hint: `${MOD}+P`, onClick: send("print") },
      { separator: true },
      { label: "사용 안내 열기", onClick: openGuide },
      { separator: true },
      { label: "탭 닫기", hint: TAB_KEYS.closeTab, onClick: actions.closeTab },
    ],
  },
  {
    label: "편집",
    items: () => [
      { label: "실행 취소", hint: `${MOD}+Z`, onClick: send("edit:undo") },
      { label: "다시 실행", hint: isMac ? `Shift+${MOD}+Z` : `${MOD}+Y`, onClick: send("edit:redo") },
      { separator: true },
      { label: "잘라내기", hint: `${MOD}+X`, onClick: clipboardHint },
      { label: "복사", hint: `${MOD}+C`, onClick: clipboardHint },
      { label: "붙여넣기", hint: `${MOD}+V`, onClick: clipboardHint },
      { label: "값만 붙여넣기", hint: `${MOD}+Shift+V`, onClick: send("paste:values") },
      { label: "모양만 붙여넣기", onClick: send("paste:formats") },
      { label: "행열 바꿔 붙여넣기", onClick: send("paste:transpose") },
      { label: "모두 선택", hint: `${MOD}+A`, onClick: send("edit:selectAll") },
      { label: "내용 지우기", hint: "Delete", onClick: send("edit:clear") },
      { separator: true },
      { label: "아래로 채우기", hint: `${MOD}+D`, onClick: send("edit:fillDown") },
      { label: "오른쪽으로 채우기", hint: `${MOD}+R`, onClick: send("edit:fillRight") },
      { label: "자동 합계", hint: "Alt+=", onClick: send("formula:autosum") },
      { label: "오늘 날짜 넣기", hint: `${MOD}+;`, onClick: send("insert:today") },
      { label: "지금 시각 넣기", hint: `${MOD}+Shift+;`, onClick: send("insert:time") },
      { separator: true },
      { label: "찾기…", hint: `${MOD}+F`, onClick: send("edit:find") },
      { label: "찾아 바꾸기…", hint: `${MOD}+H`, onClick: send("edit:replace") },
    ],
  },
  {
    label: "서식",
    items: () => [
      { label: "굵게", hint: `${MOD}+B`, onClick: send("format:bold") },
      { label: "기울임", hint: `${MOD}+I`, onClick: send("format:italic") },
      { label: "밑줄", hint: `${MOD}+U`, onClick: send("format:underline") },
      { label: "취소선", hint: `${MOD}+5`, onClick: send("format:strike") },
      { label: "모양 복사", onClick: send("format:painter") },
      { separator: true },
      {
        label: "표시 형식",
        submenu: [
          { label: "일반", onClick: send("numfmt:general") },
          { label: "숫자 (1,234)", onClick: send("numfmt:number") },
          { label: "숫자 (1,234.00)", onClick: send("numfmt:number2") },
          { label: "통화 (₩1,234)", onClick: send("numfmt:currency") },
          { label: "백분율 (12%)", onClick: send("numfmt:percent") },
          { label: "백분율 (12.34%)", onClick: send("numfmt:percent2") },
          { label: "날짜 (2026-10-09)", onClick: send("numfmt:date") },
          { label: "날짜 (2026년 10월 9일)", onClick: send("numfmt:korean_date") },
          { label: "날짜와 시각 (2026-10-09 14:30)", onClick: send("numfmt:datetime") },
          { label: "시각 (14:30)", onClick: send("numfmt:time") },
          { label: "텍스트 (@)", onClick: send("numfmt:text") },
          { separator: true },
          { label: "소수 자릿수 늘리기", onClick: send("numfmt:more") },
          { label: "소수 자릿수 줄이기", onClick: send("numfmt:less") },
        ],
      },
      { separator: true },
      { label: "왼쪽 맞춤", onClick: send("align:left") },
      { label: "가운데 맞춤", onClick: send("align:center") },
      { label: "오른쪽 맞춤", onClick: send("align:right") },
      {
        label: "세로 맞춤",
        submenu: [
          { label: "위쪽", onClick: send("valign:top") },
          { label: "가운데", onClick: send("valign:center") },
          { label: "아래쪽", onClick: send("valign:bottom") },
        ],
      },
      { label: "줄 바꿈", onClick: send("format:wrap") },
      { separator: true },
      { label: "셀 병합", onClick: send("format:merge") },
      { label: "병합 풀기", onClick: send("format:unmerge") },
      { separator: true },
      { label: "테두리 모두", onClick: send("border:all") },
      { label: "바깥 테두리", onClick: send("border:outline") },
      { label: "안쪽 테두리", onClick: send("border:inner") },
      { label: "위쪽 테두리", onClick: send("border:top") },
      { label: "아래쪽 테두리", onClick: send("border:bottom") },
      { label: "테두리 없음", onClick: send("border:none") },
      { separator: true },
      { label: "모양 지우기", onClick: send("format:clear") },
    ],
  },
  {
    label: "삽입",
    items: () => [
      { label: "차트…", onClick: send("insert:chart") },
      { label: "그림…", onClick: send("insert:image") },
      { separator: true },
      { label: "맨 앞으로 가져오기", hint: `${MOD}+Shift+]`, onClick: send("object:front") },
      { label: "앞으로 가져오기", hint: `${MOD}+]`, onClick: send("object:forward") },
      { label: "뒤로 보내기", hint: `${MOD}+[`, onClick: send("object:backward") },
      { label: "맨 뒤로 보내기", hint: `${MOD}+Shift+[`, onClick: send("object:back") },
    ],
  },
  {
    label: "행·열",
    items: () => [
      { label: "위에 행 넣기", onClick: send("rows:insertAbove") },
      { label: "아래에 행 넣기", onClick: send("rows:insertBelow") },
      { label: "왼쪽에 열 넣기", onClick: send("cols:insertLeft") },
      { label: "오른쪽에 열 넣기", onClick: send("cols:insertRight") },
      { separator: true },
      { label: "행 지우기", onClick: send("rows:delete") },
      { label: "열 지우기", onClick: send("cols:delete") },
      { separator: true },
      { label: "행 높이…", onClick: send("rows:height") },
      { label: "열 너비…", onClick: send("cols:width") },
      { label: "열 너비를 내용에 맞추기", onClick: send("cols:autofit") },
      { separator: true },
      // Ctrl+9·Ctrl+PgUp/PgDn은 브라우저가 탭 옮기기로 먼저 가져가므로 웹판은 메뉴로 한다
      { label: "행 숨기기", title: "PC 설치형은 Ctrl+9", onClick: send("rows:hide") },
      { label: "행 숨기기 취소", hint: `${MOD}+Shift+9`, onClick: send("rows:unhide") },
      { label: "열 숨기기", onClick: send("cols:hide") },
      { label: "열 숨기기 취소", onClick: send("cols:unhide") },
      { separator: true },
      { label: "시트 추가", onClick: send("sheet:add") },
      { label: "시트 이름 바꾸기…", onClick: send("sheet:rename") },
      { label: "시트 지우기", onClick: send("sheet:delete") },
      { label: "다음 시트", title: "PC 설치형은 Ctrl+PgDn", onClick: send("sheet:next") },
      { label: "이전 시트", title: "PC 설치형은 Ctrl+PgUp", onClick: send("sheet:prev") },
    ],
  },
  {
    label: "데이터",
    items: () => [
      { label: "오름차순 정렬", onClick: send("sort:asc") },
      { label: "내림차순 정렬", onClick: send("sort:desc") },
      { label: "정렬…", onClick: send("sort:dialog") },
      { separator: true },
      { label: "자동 필터 켜기·끄기", hint: `${MOD}+Shift+L`, onClick: send("filter:toggle") },
      { label: "필터 모두 지우기", onClick: send("filter:clear") },
      { label: "필터 다시 적용", onClick: send("filter:reapply") },
      { separator: true },
      { label: "틀 고정 (지금 칸 위·왼쪽)", onClick: send("freeze:here") },
      { label: "첫 행 고정", onClick: send("freeze:row") },
      { label: "틀 고정 풀기", onClick: send("freeze:none") },
    ],
  },
  {
    label: "보기",
    items: () => [
      { label: "확대", hint: `${MOD}+=`, onClick: send("zoom:in") },
      { label: "축소", hint: `${MOD}+-`, onClick: send("zoom:out") },
      { label: "100%", hint: `${MOD}+0`, onClick: send("zoom:reset") },
      { separator: true },
      { label: "다음 탭", disabled: tabs.length < 2, onClick: () => nextTab(1) },
      { label: "이전 탭", disabled: tabs.length < 2, onClick: () => nextTab(-1) },
      { separator: true },
      {
        label: "전체 화면",
        checked: !!document.fullscreenElement,
        hint: "F11",
        onClick: () => (document.fullscreenElement ? document.exitFullscreen() : document.documentElement.requestFullscreen()).catch(() => {}),
      },
    ],
  },
  {
    // AI 연결(MCP)은 PC 설치형에만 있다. 메뉴는 데스크톱과 같게 두고 누르면 내려받는 곳을 알린다
    label: "AI",
    items: () => [
      { label: "Claude Desktop에 연결…", hint: "PC 설치형", onClick: () => desktopOnly("Claude Desktop 연결") },
      { label: "Claude Code에 연결…", hint: "PC 설치형", onClick: () => desktopOnly("Claude Code 연결") },
      { label: "Claude Code 열기", hint: "PC 설치형", onClick: () => desktopOnly("Claude Code 열기") },
      { label: "ChatGPT Desktop에 연결…", hint: "PC 설치형", onClick: () => desktopOnly("ChatGPT Desktop 연결") },
      { label: "Codex에 연결…", hint: "PC 설치형", onClick: () => desktopOnly("Codex 연결") },
      { label: "Codex 열기", hint: "PC 설치형", onClick: () => desktopOnly("Codex 열기") },
      { label: "AI가 볼 폴더…", hint: "PC 설치형", onClick: () => desktopOnly("AI 연결") },
      { separator: true },
      { label: "AI 활동 기록", onClick: send("ai:log") },
    ],
  },
  {
    label: "도움말",
    items: () => [
      { label: "단축키", hint: `${MOD}+/`, onClick: send("help:shortcuts") },
      { label: "사용 안내 열기", onClick: openGuide },
      { label: "사용 라이선스", onClick: () => window.open("LICENSE.txt", "_blank", "noopener") },
      { label: "제3자 라이선스 고지", onClick: () => window.open("THIRD-PARTY-NOTICES.txt", "_blank", "noopener") },
      { separator: true },
      { label: "wesheet 정보", onClick: showAbout },
    ],
  },
  // wenote 가족 5개의 PC 설치형 내려받는 곳 (family.js)
  { label: "다운로드", items: () => downloadItems("wesheet") },
];

const menu = createMenuBar(document.querySelector(".menubar-menus"), template, { onClose: focusActive });
document.querySelector(".menubar-menus").addEventListener("mousedown", refreshRecentMenu, true);
refreshRecentMenu();

// ── 틀에서 받는 글쇠 (메뉴 줄·탭 줄에 초점이 있을 때) ────────────────
document.addEventListener("keydown", (event) => {
  if (event.defaultPrevented || event.isComposing || menu.isOpen()) return;
  const shortcut = shortcutOf(event);
  if (!shortcut) return;
  event.preventDefault();
  if (shortcut.command) send(shortcut.command)();
  else actions[shortcut.action]?.();
});

// ── 탭 줄·메뉴 줄에 끌어다 놓은 파일 ──────────────────────────────────
const hasFiles = (event) => [...(event.dataTransfer?.types || [])].includes("Files");
document.addEventListener("dragover", (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = "copy";
});
document.addEventListener("drop", (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  const items = [...event.dataTransfer.items].filter((item) => item.kind === "file");
  const pending = items.map((item) => ({
    file: item.getAsFile(),
    handle: typeof item.getAsFileSystemHandle === "function" ? item.getAsFileSystemHandle().then((value) => (value?.kind === "file" ? value : null), () => null) : null,
  }));
  Promise.all(pending.map(async (entry) => ({ file: entry.file, handle: await entry.handle }))).then((entries) =>
    openEntries(entries.filter((entry) => entry.file && isSheetFile(entry.file)))
  );
});

// 저장하지 않은 탭이 있으면 창을 닫거나 새로 고칠 때 묻는다 (브라우저가 정한 문구로 묻는다)
window.addEventListener("beforeunload", (event) => {
  if (!tabs.some((tab) => tab.dirty)) return;
  event.preventDefault();
  event.returnValue = "";
});

// 처음 들어왔을 때는 사용 안내 파일로 연다 (데스크톱 처음 켤 때와 같다). 그 밖에는 시작 화면
let firstSpec = null;
if (!getSetting("guideShown")) {
  setSetting("guideShown", true);
  firstSpec = await guideSpec();
}
createTab(firstSpec);

/**
 * 예전 이름(wenote sheet)의 주소로 들어오면 새 주소를 알린다. 브라우저 저장소(최근 파일 등)는 주소마다 따로라서
 * 예전 주소를 곧바로 넘기지 않고 한동안 그대로 열어 둔다 (web/docker-compose.yml). 넘어가기 전에 저장할 수 있게 한 창에서 한 번만 묻는다.
 */
const FORMER_HOSTS = ["wenote-sheet.weniv.co.kr"];
const NEW_ORIGIN = "https://wesheet.weniv.co.kr";
const offerNewAddress = async () => {
  if (!FORMER_HOSTS.includes(location.hostname)) return;
  try {
    if (sessionStorage.getItem("wesheet-moved-asked")) return;
    sessionStorage.setItem("wesheet-moved-asked", "1");
  } catch {
    // 저장소를 못 쓰면 매번 묻는다
  }
  const answer = await askDialog({
    message: "wenote sheet가 wesheet로 이름을 바꿨어요.",
    detail:
      `새 주소: ${NEW_ORIGIN}\n\n` +
      "최근 파일 목록은 이 브라우저의 예전 주소에 남아 있어서 새 주소로 옮겨지지 않아요. " +
      "고치던 파일이 있으면 먼저 저장한 뒤 새 주소로 가 주세요. 파일은 그대로 열 수 있어요.",
    buttons: [
      { id: "go", label: "새 주소로 가기", primary: true },
      { id: "later", label: "나중에" },
    ],
    cancelId: "later",
  });
  if (answer !== "go") return focusActive();
  if (tabs.some((tab) => tab.dirty)) {
    await alertDialog({ message: "저장하지 않은 파일이 있어요.", detail: "파일을 저장한 뒤 이 창을 새로 고치면 다시 물어요." });
    try { sessionStorage.removeItem("wesheet-moved-asked"); } catch { /* 그대로 */ }
    return;
  }
  location.href = NEW_ORIGIN + location.pathname + location.search;
};
offerNewAddress().catch(() => {});

// 탭 줄은 데스크톱과 같은 코드다. window.sheetTabs를 둔 뒤에 읽는다 (import는 이 파일보다 먼저 돌기 때문)
import("../../../desktop/renderer/tabs/tabs.js");
