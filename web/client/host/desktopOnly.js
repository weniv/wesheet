// 웹판에서 누르면 'PC 설치형에서만 돼요' 안내를 띄우는 메뉴 동작 → 안내에 쓸 이름 (AI 연결은 PC 설치형에만 있다)
export const DESKTOP_ONLY_ACTIONS = {
  connectClaude: "Claude Desktop 연결",
  connectClaudeCode: "Claude Code 연결",
  openClaudeCode: "Claude Code 열기",
  connectChatGPT: "ChatGPT Desktop 연결",
  connectCodex: "Codex 연결",
  openCodex: "Codex 열기",
  chooseAiFolders: "AI가 볼 폴더",
};

/** 시트 화면의 메뉴 동작 이름 → 안내 이름 (모르는 동작은 null) */
export const desktopOnlyLabel = (action) => (Object.hasOwn(DESKTOP_ONLY_ACTIONS, action) ? DESKTOP_ONLY_ACTIONS[action] : null);
