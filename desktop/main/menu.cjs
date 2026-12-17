// 앱 메뉴. 단축키는 Windows에서 Ctrl, Mac에서 Cmd다 (CmdOrCtrl).
// 표 화면이 직접 받는 단축키(굵게, 실행 취소 등)는 메뉴에 보이기만 하고(registerAccelerator: false) 화면에 맡긴다.
const { Menu, app } = require("electron");
const path = require("node:path");

const isMac = process.platform === "darwin";
const hint = (accelerator) => ({ accelerator, registerAccelerator: false });

/**
 * @param {{ recentFiles: string[], claudeConnected?: boolean, chatgptConnected?: boolean, claudeCodeConnected?: boolean, actions: object }} options
 */
const buildMenu = ({ recentFiles, claudeConnected = false, chatgptConnected = false, codexConnected = false, openaiConfigured = false, claudeCodeConnected = false, actions }) => {
  const send = (command) => () => actions.send(command);
  const recentItems = recentFiles.length
    ? [
        ...recentFiles.map((filePath) => ({ label: `${path.basename(filePath)}  —  ${path.dirname(filePath)}`, click: () => actions.openPaths([filePath]) })),
        { type: "separator" },
        { label: "목록 지우기", click: actions.clearRecent },
      ]
    : [{ label: "최근 파일 없음", enabled: false }];

  const template = [
    ...(isMac
      ? [
          {
            label: app.name,
            submenu: [
              { label: "wesheet 정보", click: actions.about },
              { type: "separator" },
              { role: "services", label: "서비스" },
              { type: "separator" },
              { role: "hide", label: "wesheet 가리기" },
              { role: "hideOthers", label: "기타 가리기" },
              { role: "unhide", label: "모두 보기" },
              { type: "separator" },
              { role: "quit", label: "wesheet 종료" },
            ],
          },
        ]
      : []),
    {
      label: "파일",
      submenu: [
        { label: "새 시트", accelerator: "CmdOrCtrl+N", click: actions.newDocument },
        { label: "새 창", accelerator: "CmdOrCtrl+Shift+N", click: actions.newWindow },
        { label: "열기…", accelerator: "CmdOrCtrl+O", click: actions.openDialog },
        { label: "최근 파일", submenu: recentItems },
        { type: "separator" },
        { label: "저장", accelerator: "CmdOrCtrl+S", click: send("save") },
        { label: "다른 이름으로 저장…", accelerator: "CmdOrCtrl+Shift+S", click: send("saveAs") },
        { label: "PDF로 내보내기…", click: send("exportPdf") },
        { type: "separator" },
        { label: "인쇄…", accelerator: "CmdOrCtrl+P", click: send("print") },
        { type: "separator" },
        { label: isMac ? "Finder에서 보기" : "파일 위치 열기", click: actions.showInFolder },
        { type: "separator" },
        { label: "탭 닫기", accelerator: "CmdOrCtrl+W", click: actions.closeTab },
        { label: "창 닫기", accelerator: "CmdOrCtrl+Shift+W", click: actions.closeWindow },
        ...(isMac ? [] : [{ role: "quit", label: "끝내기" }]),
      ],
    },
    {
      label: "편집",
      submenu: [
        { label: "실행 취소", ...hint("CmdOrCtrl+Z"), click: send("edit:undo") },
        { label: "다시 실행", ...hint(isMac ? "Shift+CmdOrCtrl+Z" : "CmdOrCtrl+Y"), click: send("edit:redo") },
        { type: "separator" },
        { role: "cut", label: "잘라내기" },
        { role: "copy", label: "복사" },
        { role: "paste", label: "붙여넣기" },
        { label: "값만 붙여넣기", ...hint("CmdOrCtrl+Shift+V"), click: send("paste:values") },
        { label: "모양만 붙여넣기", click: send("paste:formats") },
        { label: "행열 바꿔 붙여넣기", click: send("paste:transpose") },
        { label: "모두 선택", ...hint("CmdOrCtrl+A"), click: send("edit:selectAll") },
        { label: "내용 지우기", ...hint("Delete"), click: send("edit:clear") },
        { type: "separator" },
        { label: "아래로 채우기", ...hint("CmdOrCtrl+D"), click: send("edit:fillDown") },
        { label: "오른쪽으로 채우기", ...hint("CmdOrCtrl+R"), click: send("edit:fillRight") },
        { label: "자동 합계", ...hint("Alt+="), click: send("formula:autosum") },
        { label: "오늘 날짜 넣기", ...hint("CmdOrCtrl+;"), click: send("insert:today") },
        { label: "지금 시각 넣기", ...hint("CmdOrCtrl+Shift+;"), click: send("insert:time") },
        { type: "separator" },
        { label: "찾기…", accelerator: "CmdOrCtrl+F", click: send("edit:find") },
        { label: "찾아 바꾸기…", accelerator: "CmdOrCtrl+H", click: send("edit:replace") },
      ],
    },
    {
      label: "서식",
      submenu: [
        { label: "굵게", ...hint("CmdOrCtrl+B"), click: send("format:bold") },
        { label: "기울임", ...hint("CmdOrCtrl+I"), click: send("format:italic") },
        { label: "밑줄", ...hint("CmdOrCtrl+U"), click: send("format:underline") },
        { label: "취소선", ...hint("CmdOrCtrl+5"), click: send("format:strike") },
        { label: "모양 복사", click: send("format:painter") },
        { type: "separator" },
        {
          label: "표시 형식",
          submenu: [
            { label: "일반", click: send("numfmt:general") },
            { label: "숫자 (1,234)", click: send("numfmt:number") },
            { label: "숫자 (1,234.00)", click: send("numfmt:number2") },
            { label: "통화 (₩1,234)", click: send("numfmt:currency") },
            { label: "백분율 (12%)", click: send("numfmt:percent") },
            { label: "백분율 (12.34%)", click: send("numfmt:percent2") },
            { label: "날짜 (2026-10-09)", click: send("numfmt:date") },
            { label: "날짜 (2026년 10월 9일)", click: send("numfmt:korean_date") },
            { label: "날짜와 시각 (2026-10-09 14:30)", click: send("numfmt:datetime") },
            { label: "시각 (14:30)", click: send("numfmt:time") },
            { label: "텍스트 (@)", click: send("numfmt:text") },
            { type: "separator" },
            { label: "소수 자릿수 늘리기", click: send("numfmt:more") },
            { label: "소수 자릿수 줄이기", click: send("numfmt:less") },
          ],
        },
        { type: "separator" },
        { label: "왼쪽 맞춤", click: send("align:left") },
        { label: "가운데 맞춤", click: send("align:center") },
        { label: "오른쪽 맞춤", click: send("align:right") },
        {
          label: "세로 맞춤",
          submenu: [
            { label: "위쪽", click: send("valign:top") },
            { label: "가운데", click: send("valign:center") },
            { label: "아래쪽", click: send("valign:bottom") },
          ],
        },
        { label: "줄 바꿈", click: send("format:wrap") },
        { type: "separator" },
        { label: "셀 병합", click: send("format:merge") },
        { label: "병합 풀기", click: send("format:unmerge") },
        { type: "separator" },
        { label: "테두리 모두", click: send("border:all") },
        { label: "바깥 테두리", click: send("border:outline") },
        { label: "안쪽 테두리", click: send("border:inner") },
        { label: "위쪽 테두리", click: send("border:top") },
        { label: "아래쪽 테두리", click: send("border:bottom") },
        { label: "테두리 없음", click: send("border:none") },
        { type: "separator" },
        { label: "모양 지우기", click: send("format:clear") },
      ],
    },
    {
      label: "삽입",
      submenu: [
        { label: "차트…", click: send("insert:chart") },
        { label: "그림…", click: send("insert:image") },
        { type: "separator" },
        { label: "맨 앞으로 가져오기", ...hint("CmdOrCtrl+Shift+]"), click: send("object:front") },
        { label: "앞으로 가져오기", ...hint("CmdOrCtrl+]"), click: send("object:forward") },
        { label: "뒤로 보내기", ...hint("CmdOrCtrl+["), click: send("object:backward") },
        { label: "맨 뒤로 보내기", ...hint("CmdOrCtrl+Shift+["), click: send("object:back") },
      ],
    },
    {
      label: "행·열",
      submenu: [
        { label: "위에 행 넣기", click: send("rows:insertAbove") },
        { label: "아래에 행 넣기", click: send("rows:insertBelow") },
        { label: "왼쪽에 열 넣기", click: send("cols:insertLeft") },
        { label: "오른쪽에 열 넣기", click: send("cols:insertRight") },
        { type: "separator" },
        { label: "행 지우기", click: send("rows:delete") },
        { label: "열 지우기", click: send("cols:delete") },
        { type: "separator" },
        { label: "행 높이…", click: send("rows:height") },
        { label: "열 너비…", click: send("cols:width") },
        { label: "열 너비를 내용에 맞추기", click: send("cols:autofit") },
        { type: "separator" },
        { label: "행 숨기기", ...hint("CmdOrCtrl+9"), click: send("rows:hide") },
        { label: "행 숨기기 취소", ...hint("CmdOrCtrl+Shift+9"), click: send("rows:unhide") },
        { label: "열 숨기기", click: send("cols:hide") },
        { label: "열 숨기기 취소", click: send("cols:unhide") },
        { type: "separator" },
        { label: "시트 추가", accelerator: "Shift+F11", click: send("sheet:add") },
        { label: "시트 이름 바꾸기…", click: send("sheet:rename") },
        { label: "시트 지우기", click: send("sheet:delete") },
        { label: "다음 시트", ...hint("CmdOrCtrl+PageDown"), click: send("sheet:next") },
        { label: "이전 시트", ...hint("CmdOrCtrl+PageUp"), click: send("sheet:prev") },
      ],
    },
    {
      label: "데이터",
      submenu: [
        { label: "오름차순 정렬", click: send("sort:asc") },
        { label: "내림차순 정렬", click: send("sort:desc") },
        { label: "정렬…", click: send("sort:dialog") },
        { type: "separator" },
        { label: "자동 필터 켜기·끄기", ...hint("CmdOrCtrl+Shift+L"), click: send("filter:toggle") },
        { label: "필터 모두 지우기", click: send("filter:clear") },
        { label: "필터 다시 적용", click: send("filter:reapply") },
        { type: "separator" },
        { label: "틀 고정 (지금 칸 위·왼쪽)", click: send("freeze:here") },
        { label: "첫 행 고정", click: send("freeze:row") },
        { label: "틀 고정 풀기", click: send("freeze:none") },
      ],
    },
    {
      label: "보기",
      submenu: [
        { label: "확대", accelerator: "CmdOrCtrl+=", click: send("zoom:in") },
        { label: "축소", accelerator: "CmdOrCtrl+-", click: send("zoom:out") },
        { label: "100%", accelerator: "CmdOrCtrl+0", click: send("zoom:reset") },
        { type: "separator" },
        { label: "다음 탭", accelerator: "Ctrl+Tab", click: () => actions.nextTab(1) },
        { label: "이전 탭", accelerator: "Ctrl+Shift+Tab", click: () => actions.nextTab(-1) },
        { type: "separator" },
        { role: "togglefullscreen", label: "전체 화면" },
        ...(app.isPackaged ? [] : [{ label: "개발자 도구", accelerator: isMac ? "Alt+Cmd+I" : "Ctrl+Shift+I", click: actions.toggleDevTools }]),
        ...(process.env.WESHEET_DEV_URL ? [{ label: "화면 다시 불러오기", accelerator: "CmdOrCtrl+R", click: actions.reload }] : []),
      ],
    },
    ...(isMac
      ? [
          {
            label: "윈도우",
            role: "window",
            submenu: [{ role: "minimize", label: "최소화" }, { role: "zoom", label: "확대/축소" }, { type: "separator" }, { role: "front", label: "모두 앞으로 가져오기" }],
          },
        ]
      : []),
    {
      label: "AI",
      submenu: [
        { label: claudeConnected ? "Claude Desktop에 연결됨 (다시 연결…)" : "Claude Desktop에 연결…", click: actions.connectClaude },
        { label: claudeCodeConnected ? "Claude Code에 연결됨 (다시 연결…)" : "Claude Code에 연결…", click: actions.connectClaudeCode },
        { label: "Claude Code 열기", click: actions.openClaudeCode },
        { label: chatgptConnected ? "ChatGPT Desktop 연결 설정됨 (다시 연결…)" : openaiConfigured ? "ChatGPT Desktop 연결 꺼짐 (다시 연결…)" : "ChatGPT Desktop에 연결…", click: actions.connectChatGPT },
        { label: codexConnected ? "Codex 연결 설정됨 (다시 연결…)" : openaiConfigured ? "Codex 연결 꺼짐 (다시 연결…)" : "Codex에 연결…", click: actions.connectCodex },
        { label: "Codex 열기", click: actions.openCodex },
        { label: "AI가 볼 폴더…", click: actions.chooseAiFolders },
        { type: "separator" },
        { label: "AI 활동 기록", click: send("ai:log") },
        { type: "separator" },
        { label: "Claude Desktop 연결 끊기", enabled: claudeConnected, click: actions.disconnectClaude },
        { label: "Claude Code 연결 끊기", enabled: claudeCodeConnected, click: actions.disconnectClaudeCode },
        { label: "ChatGPT Desktop 연결 끊기", enabled: openaiConfigured, click: actions.disconnectChatGPT },
        { label: "Codex 연결 끊기", enabled: openaiConfigured, click: actions.disconnectCodex },
      ],
    },
    {
      label: "도움말",
      role: "help",
      submenu: [
        { label: "단축키", accelerator: "CmdOrCtrl+/", click: send("help:shortcuts") },
        { label: "사용 라이선스", click: actions.showLicense },
        { label: "제3자 라이선스 고지", click: actions.showNotices },
        ...(isMac ? [] : [{ type: "separator" }, { label: "wesheet 정보", click: actions.about }]),
      ],
    },
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
};

module.exports = { buildMenu };
