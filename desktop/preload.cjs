// 시트 화면(renderer)에 열어 주는 통로. 화면은 Node·파일 시스템에 직접 닿지 않고 window.wsheet만 쓴다.
const { contextBridge, ipcRenderer, webUtils } = require("electron");

const EVENTS = ["doc:load", "menu:command", "app:close-request", "app:recent", "app:notice", "ai:request", "ai:activity", "ai:settings"];

contextBridge.exposeInMainWorld("wsheet", {
  platform: process.platform,
  /** 이 탭이 열 파일: { tabId, filePath, name, format, bytes, newDocument, reveal, recentFiles, zoom, aiFolders, aiConnected } */
  getInitialDocument: () => ipcRenderer.invoke("doc:initial"),
  /** 파일을 다 읽었다 (AI가 기다릴 수 있다) */
  ready: (hasDoc, loadId) => ipcRenderer.send("doc:ready", { hasDoc: !!hasDoc, loadId }),
  setDirty: (dirty) => ipcRenderer.send("doc:dirty", !!dirty),
  setName: (name) => ipcRenderer.send("doc:set-name", name),
  /** 지금 보는 시트 이름 (AI 연결에 알린다) */
  setActiveSheet: (name) => ipcRenderer.send("doc:active-sheet", name),
  openPaths: (paths) => ipcRenderer.invoke("doc:open-paths", paths),
  openDialog: () => ipcRenderer.invoke("doc:open-dialog"),
  /** 새 시트. 이 탭이 시작 화면이면 true (이 탭에 만든다), 아니면 새 탭을 연다 */
  newDocument: () => ipcRenderer.invoke("doc:new"),
  /** 저장 창: { suggestedName, format } → 경로 또는 null(취소) */
  pickSavePath: (request) => ipcRenderer.invoke("doc:pick-save-path", request || {}),
  /** 저장: { bytes, target } → { error } | { filePath, name, size } */
  save: (request) => ipcRenderer.invoke("doc:save", request),
  /** 묻기: { message, detail, buttons, type } → 누른 버튼 번호 (마지막이 취소) */
  ask: (request) => ipcRenderer.invoke("doc:ask", request),
  print: () => ipcRenderer.invoke("doc:print"),
  exportPdf: (request) => ipcRenderer.invoke("doc:export-pdf", request || {}),
  setZoom: (zoom) => ipcRenderer.send("settings:zoom", zoom),
  /** 오른쪽 클릭 메뉴의 잘라내기·복사·붙여넣기 ("copy"|"cut"|"paste"). 칸 글 상자에 copy·cut·paste 이벤트가 온다 */
  clipboard: (action) => ipcRenderer.send("doc:clipboard", action),
  /** 메뉴 동작 부르기 (AI 연결 등) */
  menu: (action) => ipcRenderer.send("app:menu", action),
  /** AI 부탁에 답한다 */
  answerAi: (id, payload) => ipcRenderer.send("ai:response", { id, ...payload }),
  openLink: (url) => ipcRenderer.send("shell:open-link", url),
  showInFolder: (filePath) => ipcRenderer.send("shell:show-in-folder", filePath),
  answerClose: (confirmed) => ipcRenderer.send("window:close", !!confirmed),
  pathForFile: (file) => {
    try {
      return webUtils.getPathForFile(file) || "";
    } catch {
      return "";
    }
  },
  on: (channel, listener) => {
    if (!EVENTS.includes(channel)) throw new Error(`알 수 없는 이벤트: ${channel}`);
    const wrapped = (_event, payload) => listener(payload);
    ipcRenderer.on(channel, wrapped);
    return () => ipcRenderer.removeListener(channel, wrapped);
  },
});
