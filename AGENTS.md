# wesheet — 일하는 에이전트를 위한 안내

기능·구조·명령의 자세한 설명은 [README.md](README.md)와 [web/README.md](web/README.md)에 있다. 여기에는 코드만 읽어서는 알기 어려운 의도와 약속, 확인하는 법을 적는다.

## 무엇을 위한 앱인가

견적서·명단·정산표처럼 사무용 표를 다루는 사람이 쓰는 xlsx·csv 편집기다. 위니브 "위노트 가족"(wenote·wedocs·wepdf·wecut)의 하나로 무료로 나눠 준다. 문서는 사용자 컴퓨터에만 있고, 웹판도 시트를 서버로 보내지 않는다.

- 사용자는 이미 쓰는 AI(Claude Desktop·Claude Code·ChatGPT·Codex)를 MCP로 연결해, AI가 앱에 열린 시트를 그 자리에서 고치는 모습을 보며 함께 쓸 수 있다. 앱 안에 LLM은 없다.
- **AI 연결은 덤이지 전제가 아니다.** 사용자에게서 "AI 없이 쓰기에는 편집이 너무 불편하다"는 말을 들었다. 기능을 MCP 도구부터 만들다 보니 손으로 하는 길이 뒤처졌기 때문이다. 그래서 편집 기능은 사람이 화면에서(메뉴·도구 막대·단축키·오른쪽 클릭·마우스) 할 수 있고 AI도 MCP 도구로 할 수 있어야 끝난 것으로 본다. 두 길은 같은 엔진 함수를 지나고, 조작 하나가 실행 취소 한 단계다.
- 기준 앱은 Excel과 Google Sheets다. 단축키·마우스 동작은 그쪽 손버릇을 따르고, 다르게 하려면 까닭이 있어야 한다.
- 잘 만든 것: 연 파일에서 건드리지 않은 부분(차트·조건부 서식·표·이름·피벗·매크로)이 바이트 그대로 남고, 100만 행도 스크롤이 가볍고, 숫자 한 칸이 조용히 바뀌는 일이 없다.

## 지켜야 할 것

- **고치지 않은 것은 그대로 저장한다.** 사용자는 엑셀에서 만든 파일을 연다. 이 앱이 모르는 부분을 잃으면 다시 쓰지 않는다. 저장에 닿는 변경에는 저장→다시 열기 왕복 시험을 붙인다(`tests/workbook.test.mjs`, `tests/fidelity.test.mjs`, `tests/hand-editing.test.mjs`가 본보기).
- **행·열을 넣고 지우면 참조가 함께 옮겨진다**(수식·이름·병합·조건부 서식·유효성·차트 범위 등, `desktop/xlsx/structure.js`). 새 시트 요소를 다루게 되면 여기서 옮겨지는지부터 본다.
- **손 길과 AI 길이 같은 엔진 함수를 쓴다.** 화면 쪽에 같은 일을 하는 로직을 따로 만들지 않는다. 새 편집은 `desktop/xlsx/ops.js`에 넣고, 화면은 `doc.edit(...)`로, AI는 `commands.js`로 부른다. AI 쪽은 도구를 늘리기보다 기존 도구의 인자를 넓힌다. 도구 설명은 AI의 컨텍스트를 쓰기 때문이다(예: 숨기기는 `set_row_height`·`set_column_width`의 `hidden`).
- **AI가 데이터를 망가뜨리지 않게 막는 장치**(글자는 글자로, 수식 칸 덮어쓰기 막기, 바깥과 통하는 수식 막기, 2만 칸 한도)는 README "데이터를 지키는 장치"에 있다. 이를 약하게 하는 변경은 사람에게 먼저 묻는다.
- **100만 행 속도.** 그리기는 보이는 칸만 하고, 칸마다 도는 일은 `sheet.cells`나 `meta.rows`처럼 실제 있는 것만 돈다. 행 범위를 0부터 끝까지 도는 코드는 쓰지 않는다(시트 전체를 골라 숨김을 풀어도 숨은 행만 본다).
- **데스크톱과 웹판 둘 다에서 된다.** 메뉴는 두 곳에 따로 적혀 있다: `desktop/main/menu.cjs`(Electron)와 `web/client/host/main.js`의 `template`. 하나만 고치면 한쪽에서 기능이 사라진다.
- **웹판은 시트 내용을 밖으로 보내지 않는다.** `npm run web:privacy`가 확인한다.
- 새 의존성은 꼭 필요할 때만, MIT·BSD·Apache 계열만 쓴다. `npm run build`가 다른 라이선스를 섞으면 멈춘다.

## 구조에서 헷갈리기 쉬운 것

- 손 길: `renderer/App.jsx`의 `runCommand`가 `doc.edit(label, (wb) => ops.…)`를 부른다. AI 길: MCP 서버 → 앱 통로(`main/aiBridge.cjs`) → 화면의 `ai:request` → `doc.runAi` → `xlsx/commands.js`. 둘은 `xlsx/ops.js`·`structure.js`·`filter.js`에서 만난다. 앱이 꺼져 있으면 MCP 서버가 같은 `commands.js`를 파일에 바로 실행한다.
- 화면 쪽에서 AI 명령을 그대로 부르고 싶으면 `doc.runAi(이름, 인자)`를 쓸 수 있다(열 너비 맞추기가 그렇다).
- 웹판은 데스크톱 화면(`desktop/renderer`)을 iframe(`.doc-frame`)에 그대로 띄우고 통로 `window.wsheet`만 `web/client/doc/bridge.js`로 바꾼다. 데스크톱에만 있는 통로 함수(예: `api.clipboard`)는 웹에서 없을 수 있으니 있는지 보고 쓴다.
- 데스크톱의 `execCommand("paste")`는 막혀 있다(`main.cjs`가 모든 권한 요청을 거절한다). 메뉴의 잘라내기·복사·붙여넣기는 `api.clipboard(동작)` → main의 `webContents.copy/cut/paste()`로 보낸다.
- **가족 공통 파일은 여기서 고치지 않는다.** 원본은 wenote 저장소이고 wenote의 `npm run sync:claude-code`가 가족에게 복사한다: `desktop/main/claudeCode.cjs`, `terminal.cjs`, `aiConfig.cjs`, `codex.cjs`, `codexConnection.cjs`, `tests/claude-code.test.mjs`, `tests/ai-connection.test.mjs`, `scripts/claude-code-check.mjs`, `scripts/ai-smoke.cjs`, `scripts/ai-connection-check.mjs`, `scripts/smoke-errors.cjs`. 고칠 일이 있으면 wenote 담당에게 알린다(목록은 wenote의 `scripts/sync-claude-code.mjs` `FILES`).

## 확인하는 법

어떤 변경이든 끝나면 아래가 모두 통과해야 한다. 시간은 이 Windows 컴퓨터에서 잰 것이다.

| 무엇을 고쳤나 | 명령 | 시간 |
| --- | --- | --- |
| 엔진·명령·MCP | `node --test tests/*.test.mjs` (bash에서) | 5~9초 |
| 화면 | `npm run build`, `npm run web:build` | 9~16초씩 |
| Electron에서 실제로 | `npm run smoke` (창이 잠깐 뜬다) | 10~12초 |
| 웹판 키보드·확인창 | `WEB_CHECK_BASE=http://127.0.0.1:<포트> node scripts/web-check.mjs` (아래 포트 이야기) | 17~23초 |
| 웹판 개인정보 | `npm run web:privacy` (웹 빌드 포함) | 35~45초 |

- 엔진 로직은 `tests/`에 시험을 더한다. 화면 동작은 빌드한 웹판을 headless Playwright로 열어 직접 눌러 본다: 처음 열면 사용 안내 문서가 뜨고, Alt+N이 새 시트다. 문서는 `.doc-frame.is-active` iframe 안의 `window.__sheetDoc`으로 읽는다. 되풀이할 값어치가 있으면 `scripts/smoke.cjs`(Electron)나 `scripts/web-check.mjs`(세 브라우저)에 얹고, 새 시험 틀은 만들지 않는다.
- smoke는 임시 사용자 폴더·임시 `CODEX_HOME`을 쓰고 Claude Code를 찾지 못한 것으로 꾸며 돌린다. 사용자의 실제 AI 앱 설정은 건드리지 않는다.
- **Node 버전 사정**: Node 22.12 이상이 필요하다(CI는 22, `.nvmrc`). Node 20에서는 `npm test`의 `tests/*.test.mjs` 글롭이 Windows에서 풀리지 않아 "Could not find"로 실패한다(bash에서 `node --test tests/*.test.mjs`로 돌리면 된다). Electron 44는 postinstall이 없고 Node 22.12 이상을 요구해서, Node 20의 `npm ci` 뒤에는 바이너리가 없어 smoke가 바로 실패한다. 그때는 Node 22 이상으로 `node node_modules/electron/install.js`를 한 번 돌린다(20초쯤). 2026-11에는 Node 26으로 돌려 확인했다.
- Playwright 브라우저는 `PLAYWRIGHT_BROWSERS_PATH=<저장소>/claude/pw`로 저장소 안 무시되는 폴더에 받아 쓴다(`npx playwright install chromium firefox webkit`).
- `npm run web:check`는 vite preview를 무작위 포트에 띄운다. 다른 담당과 포트를 나눠 써야 하면 `npx vite preview --config web/vite.config.js --port <포트> --strictPort`를 따로 띄우고 `WEB_CHECK_BASE=http://127.0.0.1:<포트>`로 돌린다. 띄운 preview는 npx 아래 자식 node가 포트를 쥐고 남으므로 그 PID를 확인해 끈다.

## 일하는 관례

- 브랜치: `종류/내용-YYMMDD`(예: `feat/hand-editing-261110`). main에 바로 커밋하지 않는다.
- 커밋 제목은 한 줄로 무엇을 왜 바꿨는지. 한국어 현재형("…를 고친다", "…하기")과 영어 명령형이 섞여 있다. 판을 낼 때는 `0.x.y: 요약`.
- 사용자에게 보이는 변경은 버전(`package.json`·`package-lock.json`, `npm version x.y.z --no-git-tag-version`), `CHANGELOG.md`, `release-notes/x.y.z.md`(설치 화면에 쓰는 쉬운 말), README 기능 표를 함께 고친다. `node scripts/verify-version.mjs`가 두 버전 파일이 맞는지 본다.
- 화면 글은 지금 메뉴가 쓰는 쉬운 우리말("행 숨기기", "값만 붙여넣기", "~해요")을 따른다. 새 단축키는 메뉴의 단축키 칸이나 말풍선, 도움말 → 단축키에 함께 적어 찾을 수 있게 한다. 웹판에서 브라우저가 먼저 가져가는 단축키(Ctrl+9·Ctrl+PgUp/PgDn·Ctrl+N·Ctrl+W)는 메뉴로 같은 일을 할 수 있게 하고 README에 밝힌다.
- 임시 작업물(조사 스크립트·로그·스크린숏·Playwright 브라우저)은 `claude/`에 둔다. gitignore돼 있다.
- 저장소는 LF(`.gitattributes`의 `eol=lf`)다.

## 사람에게 먼저 물을 일

- push·PR·태그·릴리스·배포·서명. `v*` 태그를 올리면 CI가 설치 파일을 만들어 공개 저장소에 올린다.
- 사용자 컴퓨터의 AI 앱 설정을 바꾸는 실행: 앱의 "AI → … 연결/연결 끊기", `npm run check:claude-code -- --call`(실제 Claude Code를 부르고 사용량이 든다).
- 데이터 보호 장치나 파일 그대로 저장을 약하게 하는 변경, Electron 메이저 판 올리기, 새 의존성.
- 상위 폴더의 인증·배포 키 파일과 `.local-validation/`의 deploy 스크립트는 열지도 돌리지도 않는다.

## 알려진 함정

- Windows에서 Python으로 파일을 쓰면 줄 끝이 CRLF가 된다. `tests/read-limit.test.mjs`처럼 소스를 정규식으로 읽는 시험이 깨지므로 `newline="\n"`으로 쓴다.
- Playwright의 `page.mouse.click`은 Shift·Ctrl을 받지 않는다. `keyboard.down("Shift")`로 감싼다. headless에서 Ctrl+C·Ctrl+V는 시스템 클립보드를 믿을 수 없으니, `ClipboardEvent`를 칸 글 상자(`.cell-editor`)에 보내거나 오른쪽 클릭 메뉴로 확인한다.
- headless WebKit은 클립보드 읽기를 허락받지 못해 메뉴의 붙여넣기가 "Ctrl+V로" 안내로 끝난다. 결함이 아니다.
- 칸 키보드는 늘 활성 칸 자리의 `textarea` 하나가 받는다. 표 밖 단추를 누른 뒤에는 `focusGrid()`로 초점을 돌려줘야 한다. 그렇지 않으면 치는 글이 사라진다.
- 한글 조합 중 키(`isComposing`)는 칸 키 처리에서 넘긴다. 조합 중 Enter·방향키 동작은 headless로는 실제 입력기와 같게 흉내 낼 수 없으니, 바꾸려면 실제 한글 입력기로 확인한 근거가 있어야 한다.
