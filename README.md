# wesheet

**AI 연결:** Claude Desktop·Claude Code 터미널·ChatGPT Desktop·Codex 터미널을 지원합니다. 메뉴 **AI → Codex에 연결…**로 연결하고 **Codex 열기**로 지금 문서의 폴더에서 시작합니다. ChatGPT Desktop과 Codex는 같은 MCP 설정을 쓰므로 연결·해제가 함께 적용됩니다.

스프레드시트 편집기입니다. [wenote](https://github.com/weniv/wenote)(마크다운), [wepdf](https://github.com/weniv/wepdf), wedocs(HWPX)와 같은 짜임(Electron, 탭, Pretendard, Heroicons)으로 만들었고, xlsx·csv 시트를 고치는 일을 합니다.

가장 큰 특징은 **AI 연결**입니다. Claude Desktop·Claude Code·ChatGPT Desktop에 연결해 채팅으로 부탁하면, AI가 이 앱에 열린 시트를 **그 자리에서** 고치고 사용자는 고치는 모습을 화면으로 봅니다. 고친 칸은 잠시 파랗게 칠해지고, 마음에 들지 않으면 Ctrl+Z로 되돌립니다.

## 할 수 있는 일

**인쇄·PDF**: 파일 → 인쇄(Ctrl+P) 또는 PDF로 내보내기에서 **현재 시트**의 쪽별 미리보기를 확인합니다. A4 세로·12mm 여백에 맞춰 너비를 줄이고 행 경계에서 쪽을 나눕니다. 쪽 이동·확대·출력 범위(`1-3, 5`, 비우면 전체)를 지원합니다. 웹판은 인쇄 창에서 **PDF로 저장**을 고릅니다.

| 구분 | 기능 |
| --- | --- |
| 파일 | xlsx·xlsm·csv·tsv 열기·저장·다른 이름으로 저장, 새 시트, 탭 여러 개, 최근 파일, 끌어다 놓기, PDF로 내보내기, 인쇄 |
| 표 | 가상 스크롤(100만 행), 틀 고정, 병합, 열 너비·행 높이(끌어서 조절, 숫자로 정하기, 내용에 맞춤), 행·열 숨기기·숨김 풀기(Ctrl+9·Ctrl+Shift+9, 숨은 자리는 머리글에 굵은 선), 줄 바꿈 칸에 맞춘 행 높이 |
| 편집 | 칸에 바로 치기·F2·수식 입력줄, 수식을 치는 중 칸을 누르거나 끌어(또는 방향키로) 참조 넣기, F4로 $ 고정 돌리기, 함수 이름 자동 완성(Tab)과 인수 도움말, Ctrl+Enter로 고른 칸 모두에 넣기, Alt+= 자동 합계, Ctrl+; 날짜·Ctrl+Shift+; 시각, 복사·잘라내기·붙여넣기(엑셀·구글 시트에서 복사한 표 포함, 복사한 범위 점선), 붙여넣기 옵션(값만 Ctrl+Shift+V·모양만·행열 바꿈 — 수식 참조도 엑셀처럼 옮김: 복사한 범위 안은 `$`가 있어도 바꾼 자리로), 아래·오른쪽으로 채우기, 끌어서 채우기(채우기 핸들: 숫자·날짜·"항목1"·요일·달 이어 가기, 수식 상대 참조, 두 번 누르면 옆 열 끝까지), 찾아 바꾸기, 정렬(머리글을 짐작해 알림, 정렬… 대화상자에서 기준 셋까지, 숨은 행은 제자리), 행·열 넣고 지우기(참조를 함께 옮김), 시트 추가·이름 바꾸기·지우기·옮기기(Ctrl+PgUp/PgDn), 실행 취소 |
| 키보드 | 방향키·Ctrl+방향키·Ctrl+Shift+방향키(숨은 행·열은 건너뜀), Ctrl+Home/End, Shift+Space·Ctrl+Space(행·열 고르기), Tab으로 옆 칸에 친 뒤 Enter면 처음 열의 다음 줄, 이름 상자로 이동, 오른쪽 클릭 메뉴(Shift+F10)를 ↑↓로 다니기, 칸을 고치는 중·수식 입력줄·대화상자 입력 칸의 오른쪽 클릭은 글 편집 메뉴(잘라내기·복사·붙여넣기). 도구 막대·메뉴·시트 탭을 누른 뒤에도 키보드는 표에 남는다. 전체 목록은 도움말 → 단축키 |
| 자동 필터 | 데이터 → 자동 필터(Ctrl+Shift+L), 머리글 단추(Alt+↓)로 값 고르기·찾기·정렬·조건으로 거르기(이상·이하·같음·포함·시작·끝, 둘을 그리고·또는로), 표(Table) 머리글 필터, 엑셀에서 만든 조건(크기 비교·무늬·상위 10·평균·날짜) 다시 적용, SUBTOTAL은 거른 행을 뺀다 |
| 모양 | 글꼴·글자 크기·굵게·기울임·밑줄·취소선, 글자·채우기 색, 가로·세로 맞춤, 테두리(모두·바깥·안쪽·위·아래, 선 색), 표시 형식(숫자·통화·백분율·날짜·날짜와 시각·시각·텍스트, 소수 자릿수), 모양 복사(도구 막대의 붓) |
| 차트 | **만들기**: 범위를 고르고 도구 막대 [차트] 또는 삽입 → 차트…(세로·가로 막대 묶은·누적·100%, 꺾은선, 영역, 원형, 도넛, 분산형, 방사형, 제목·범례·값 표시·축 제목). 첫 행은 계열 이름, 첫 열은 항목으로 엑셀처럼 잡고, 숫자 없는 열은 뺀다. **고치기**: 차트를 두 번 누르거나(Enter) 오른쪽 단추 → 차트 고치기…. **보기**: 엑셀에서 만든 차트와 차트 시트도 화면과 인쇄에 그린다. 값을 고치면 차트가 따라오고, 저장하면 엑셀에서도 차트로 열린다 |
| 그림 | 도구 막대 [그림]·삽입 → 그림…으로 파일 고르기, 붙여넣기(Ctrl+V, 캡처한 그림), 표에 끌어다 놓기. PNG·JPG·GIF·BMP는 그대로, WEBP·SVG는 PNG로 바꿔 넣는다 (20MB까지) |
| 개체 다루기 | 그림·차트를 누르면 고르고, 끌어 옮기고, 손잡이로 크기 바꾸기(그림 모서리는 비율 유지, Shift는 반대), 방향키로 조금씩 옮기기(Ctrl은 1px), 겹친 차례 바꾸기(오른쪽 단추·삽입 메뉴, Ctrl+] 앞으로·Ctrl+[ 뒤로, Shift를 더하면 맨 앞·맨 뒤), Delete로 지우기, Esc로 풀기. 모두 Ctrl+Z로 되돌린다. 행·열을 넣으면 따라 움직인다 |
| 조건부 서식 보기 | 파일에 든 조건부 서식을 화면과 인쇄에 그린다: 크기 비교·수식·상위/하위·평균·중복·글 포함·빈 칸·오류·날짜(이번 달 등) 강조, 색조, 데이터 막대(음수 포함), 아이콘(화살표·신호등·깃발·별·막대 등). 규칙은 파일 그대로 저장(편집은 아직) |
| 수식 | 함수 250개(SUM·SUMIFS·VLOOKUP·XLOOKUP·INDEX/MATCH·INDIRECT·OFFSET·IF/IFS·TEXT·통계·날짜·재무, 한국어 엑셀의 NUMBERSTRING·CP949 CODE/CHAR 등), 시트 사이 참조, 정의된 이름, 표(Table) 참조, 순환 참조 표시 |
| AI 연결 | Claude Desktop·Claude Code·ChatGPT Desktop·Codex(MCP): 시트 요약·범위 읽기·찾기, 값·수식 쓰기, 행·열 넣고 지우기·숨기기, 정렬, 자동 필터, 모양, 병합, 열 너비·행 높이, 틀 고정, 시트 추가·이름 바꾸기·지우기, 새 파일 만들기, 저장, 되돌리기, 차트 넣기·고치기, 그림 넣기, 그림·차트 옮기기·크기·겹친 차례·지우기 |

화면에서 하는 편집과 AI의 편집은 같은 엔진 함수(`desktop/xlsx/ops.js`·`structure.js`)를 지나고, 조작 하나가 실행 취소 한 단계입니다. AI를 연결하지 않아도 모든 편집을 메뉴·도구 막대·단축키·오른쪽 클릭으로 할 수 있습니다.

옛 엑셀 형식(.xls)과 바이너리 통합 문서(.xlsb), 암호가 걸린 파일은 열 수 없습니다. 엑셀에서 .xlsx로 저장한 뒤 엽니다.

## AI 연결 (Claude Desktop · Claude Code · ChatGPT Desktop, MCP)

메뉴 **AI → Claude Desktop에 연결… / ChatGPT Desktop에 연결…**을 누르고 AI가 볼 폴더를 고르면, 그 앱의 설정에 wesheet MCP 서버를 더합니다
(wenote 가족과 같은 방식). 터미널에서 쓰는 Claude Code는 **AI → Claude Code에 연결…**로 등록합니다(아래). AI 앱이 wesheet 실행 파일을 Node 모드(`ELECTRON_RUN_AS_NODE=1`)로 `desktop/mcp/server.cjs`와 함께 띄우므로 Node를 따로 설치하지 않아도 됩니다.

```
Claude Desktop ──(MCP, 표준 입출력)──▶ MCP 서버 (desktop/mcp)
                                        │  AI 통로: 이름 있는 파이프 + 열쇠 (ai-session.json)
                                        ▼
                               wesheet 앱 (desktop/main/aiBridge.cjs)
                                        │  ai:request
                                        ▼
                     시트 화면 (renderer/App.jsx → lib/sheetDoc.js) ─ xlsx/commands.js 실행, 고친 칸을 칠하고 그리로 간다
```

- **고치는 모습이 보인다**: 고치는 도구는 앱에 그 파일을 탭으로 열고(앱이 꺼져 있으면 켠다), 시트 화면이 같은 명령(`desktop/xlsx/commands.js`)을 실행합니다. 명령 하나가 실행 취소 한 단계입니다.
- **저장은 사용자가**: AI는 사용자가 부탁할 때만 `save_workbook`을 씁니다. 다른 이름으로 저장할 때 이미 있는 파일에는 쓰지 않습니다.
- **앱을 켤 수 없으면** 파일에 바로 고치고 원본 옆 `이름 (AI 수정).xlsx`에 저장합니다(원본은 그대로). 이어서 고치면 그 사본에 씁니다.
- **닿을 수 있는 곳**: 고른 폴더(`settings.json`의 `aiFolders`) 안과 지금 앱에 열린 파일. AI 통로는 켤 때마다 새로 만든 열쇠(token)가 맞아야 받습니다.
- **폴더 밖 파일**: 오류 문구에 등록 방법(메뉴 AI → 'AI가 볼 폴더…')과 `request_folder_access` 도구를 함께 알려 줍니다. AI가 이 도구를 부르면 앱 창에 "AI가 이 폴더를 보려고 해요 [허락] [거절]" 확인 창이 뜨고, **사용자가 허락해야만** 그 폴더(파일을 주면 그 파일의 폴더)를 더합니다. 앱이 꺼져 있으면 앱을 켜 달라고 안내만 합니다(몰래 켜서 묻지 않음).
- **도구 (31개)**: `list_workbooks`, `get_open_workbooks`, `open_workbook`, `workbook_info`, `describe_sheet`, `read_range`, `find_cells`,
  `write_values`, `write_formulas`, `clear_range`, `insert_rows`, `delete_rows`, `insert_columns`, `delete_columns`, `sort_range`, `format_range`, `merge_cells`,
  `set_column_width`, `set_row_height`, `freeze_panes`, `filter_rows`, `add_sheet`, `rename_sheet`, `delete_sheet`, `insert_chart`, `insert_image`, `edit_object`, `create_workbook`, `save_workbook`, `undo_last_edit`, `request_folder_access`
  (행·열 숨기기는 새 도구 대신 `set_row_height`·`set_column_width`의 `hidden`으로 한다. 도구 설명은 AI의 컨텍스트를 쓰므로 도구 수를 늘리기보다 인자를 넓힌다)
- **차트·그림**: `insert_chart`는 `data_range`(머리글 포함)로 계열을 엑셀처럼 잡고(차트는 칸 범위를 가리켜 값을 고치면 따라온다), `chart`에 이름·번호를 주면 그 차트를 고친다. `insert_image`는 AI가 볼 폴더 안의 그림 파일(`image_path`)이나 `image_base64`를 받는다 — 폴더 밖 그림은 읽지 않는다. `edit_object`는 그림·차트를 옮기고 크기·겹친 차례를 바꾸거나 지운다. 시트의 그림·차트 목록(번호·이름·자리·크기·차트 데이터 범위)은 `describe_sheet`가 함께 보여 준다.
- 설정 파일: Claude는 `claude_desktop_config.json`의 `mcpServers["wesheet"]`, ChatGPT는 `~/.codex/config.toml`(`CODEX_HOME`)의 `[mcp_servers.wesheet]`.
  다른 설정과 wenote 가족 항목은 그대로 두고, 고치기 전에 `.wesheet-backup`을 남깁니다. 포터블판은 연결할 수 없습니다.

### Claude Code (터미널)

메뉴 **AI → Claude Code에 연결…**은 설정 파일을 직접 고치지 않고 `claude` 명령으로 사용자 범위에 등록합니다. 연결 코드는 wenote 가족 다섯 앱이 같은 파일(`desktop/main/claudeCode.cjs`)을 쓰고, 이 앱 몫은 서버 이름뿐입니다(`desktop/main/claudeCodeConfig.cjs`).

```
claude mcp add-json --scope user wesheet '{"type":"stdio","command":"<wesheet 실행 파일>","args":["<server.cjs>","--user-data","<사용자 데이터 폴더>"],"env":{"ELECTRON_RUN_AS_NODE":"1"}}'
```

- `claude`는 PATH와 `~/.local/bin`에서 찾습니다. Windows는 `claude.exe`만 직접 부릅니다(npm으로 설치한 `claude.cmd`·`claude.ps1`은 cmd 따옴표·PowerShell의 `--` 처리 때문에 JSON이 깨질 수 있어 부르지 않음).
- 이미 등록돼 있으면 `claude mcp remove --scope user wesheet` 뒤 다시 넣어 바뀐 설치 자리를 반영합니다. 연결 여부는 `claude mcp get wesheet`의 종료 코드로 봅니다. 연결돼 있으면 메뉴에 **Claude Code 연결 끊기**가 켜집니다.
  설치판을 옮기거나 다시 설치해 등록된 실행 파일이 지금 것과 다르면 앱을 켤 때 다시 넣습니다(포터블판은 연결하지 않음).
- `claude`를 찾지 못하거나 실패하면 **등록 요청 복사**를 누릅니다. Claude Code 대화창에 붙여 넣으면 Claude가 위 명령(JSON 포함)을 대신 실행합니다. Claude가 자기 셸로 실행하므로 따옴표 문제가 없습니다. 아직 설치하지 않았다면 **설치 안내 열기**.
- 등록한 뒤 Claude Code를 새로 열면(또는 `/mcp`) wesheet 도구가 보입니다.
- **AI → Claude Code 열기** (AI 패널에도 단추): 새 터미널 창(Windows 새 콘솔·Windows Terminal, Mac 터미널 앱)에 Claude Code를 지금 보는 파일의 폴더(없으면 AI가 볼 첫 폴더)에서 엽니다.
  연결하지 않았으면 먼저 연결하고, 첫 부탁으로 `get_open_workbooks`를 불러 wesheet에 열린 파일과 시트를 확인합니다(시트 내용은 읽지 않음).
  그 창에서는 읽기 도구(`readOnlyHint`가 참인 도구: 목록·열린 파일·요약·범위 읽기·찾기 등)를 묻지 않고(`--allowedTools`), 고치는 도구는 Claude Code가 그대로 묻습니다.
- **결과 글은 24,000자까지**: Claude Code는 너무 긴 도구 결과를 통째로 버립니다. `read_range`는 행 경계에서 멈추고 이어 읽을 `range`를 알려 주며(한 행이 넘치면 나머지 열 범위), 긴 칸 글은 앞 1,000자만 보입니다.
  그 밖의 도구도 24,000자를 넘으면 줄 경계에서 자르고 좁히는 법(`folder`·`path`·`sheet` 등)을 덧붙입니다 (`desktop/xlsx/read.js`, `desktop/mcp/sheetTools.mjs`의 `capOutput`).
- 고치는 절차와 출시 전 점검(`npm run check:claude-code -- --call`)은 wenote 저장소의 `docs/claude-code-연결.md`를 따릅니다.

### 데이터를 지키는 장치

시트는 숫자 한 칸이 틀려도 눈에 잘 띄지 않으므로, AI가 시트를 망가뜨리지 않게 여러 겹으로 막습니다.

- **글자는 글자로**: AI의 `write_values`는 글자를 글자 그대로 넣습니다. `010-1234-5678`, `00123`의 앞 0이 지켜지고, `=`로 시작하는 글도 수식이 되지 않습니다. 숫자처럼 보이는 글자를 넣으면 결과에 알려 AI가 고칠 수 있게 합니다. 날짜는 `{ "date": "2026-10-09" }`로만 받습니다.
- **수식 칸 지키기**: 수식이 든 칸은 `overwrite_formulas` 없이 값으로 덮어쓰지 않습니다. 병합 칸 가운데와 배열 수식 범위도 고치지 않습니다.
- **바깥과 통하는 수식 막기**: `WEBSERVICE`, `HYPERLINK`, `IMPORTXML`·`IMPORTDATA`, `IMAGE`, `RTD`, `CALL` 같은 함수와 다른 파일 참조·DDE(`cmd|…`)는 AI가 쓸 수 없습니다(`formula/transform.js` `checkFormulaSafety`). 열었을 때 데이터를 밖으로 보내는 수식을 막기 위해서입니다.
- **한 번에 2만 칸까지**: 실수로 시트 전체를 덮어쓰지 않게 합니다. 실패한 명령은 그때까지 고친 것을 모두 되돌립니다.
- **행·열을 넣고 지우면 참조를 함께 옮깁니다**: 모든 시트의 수식, 정의된 이름, 병합, 행 높이·열 너비, 조건부 서식·데이터 유효성·하이퍼링크·자동 필터 범위, 표(Table) 범위, 그림 자리, 차트 데이터 범위, 메모, 피벗 원본 범위. 배열 수식을 가르거나 표 안에 열을 넣는 경우, 피벗 표가 있는 시트는 하지 않고 까닭을 알립니다.
- **CSV 수식 주입 막기**: CSV로 저장할 때 새로 쓴 글자 칸이 `= + - @`로 시작하면 앞에 `'`를 붙여, 다른 프로그램에서 열 때 수식으로 실행되지 않게 합니다 (`-`처럼 부호만 있는 글과 원래 파일에 있던 칸은 그대로).
- **매크로는 실행하지 않습니다**: xlsm의 VBA는 그대로 두기만 합니다.
- **시트 안의 지시문은 따르지 않습니다**: MCP 서버 안내문(INSTRUCTIONS)에 시트 내용은 데이터일 뿐이라고 적어 둡니다.
- **개인정보**: AI가 읽은 시트 내용은 Claude·ChatGPT로 보내집니다. 연결 화면과 AI 패널, 사용 안내에 이 점을 알립니다.

## xlsx를 다루는 방법

xlsx는 공개 표준 Office Open XML(ECMA-376, ISO/IEC 29500)을 따르는 zip 묶음입니다. 엔진은 `desktop/xlsx`에 있고 화면(브라우저)과 MCP 서버(Node)가 같은 코드를 씁니다. 외부 라이브러리는 zip을 푸는 fflate(MIT)만 씁니다.

- **고치지 않은 곳은 그대로**: 고치지 않은 시트·차트·피벗·그림·테마 파일은 읽은 바이트 그대로 다시 넣습니다. 고친 시트도 고치지 않은 칸은 원래 XML 요소를 그대로 씁니다(`workbook.js`). XML은 wedocs와 같은 "읽은 그대로 다시 쓰는" 파서(`xml.js`)로 다룹니다.
- **모양은 더하기만**: 굵게·색 등을 바꾸면 원래 모양(xf)을 복사해 고친 것을 찾거나 끝에 더합니다(`styles.js`). 다른 칸의 모양은 바뀌지 않습니다.
- **수식 계산**(`formula/`, `calc.js`): 직접 만든 파서·계산기와 함수 250개. 의존 순서대로 한 번씩 계산하므로 긴 연쇄도 재귀가 깊어지지 않습니다. 이 앱이 모르는 함수나 다른 파일 참조는 파일에 저장된 값을 그대로 보여 줍니다. VLOOKUP·MATCH·SUMIF처럼 같은 표를 여러 번 보는 함수는 계산 동안 열마다 색인을 한 번만 만듭니다.
- **고치지 않은 파일은 바이트 그대로**: 열었을 때 계산한 값을 수식 칸에 적어 두고, 저장할 때 이번 편집의 영향을 받지 않은 칸은 파일에 있던 값을 그대로 둡니다(TODAY·실수 끝자리 차이로 시트를 다시 쓰지 않게). 큰 시트는 sheetData를 글로 바로 훑어 읽습니다(셀 200만 개 3~4초).
- **엑셀과 맞추기**: 수식을 고쳤으면 `calcChain.xml`을 빼고 `fullCalcOnLoad`를 켜 엑셀이 열 때 다시 계산하게 합니다. 엑셀 2010 뒤에 생긴 함수(IFS, XLOOKUP, TEXTJOIN 등)는 파일에 `_xlfn.` 접두사를 붙여 씁니다.
- **되돌리기**: 셀은 고치지 않고 새로 만들어 바꾸므로(불변), 되돌리기는 바꾸기 전 셀과 고친 XML의 사본을 돌려놓습니다(`Workbook.begin/commit/revert`).
- **CSV**: 한국 엑셀이 쓰는 CP949(확장 한글 포함, `cp949.js`)와 UTF-8을 가려 읽고, 날짜처럼 보이는 글은 글자 그대로 둡니다(`csv.js`). CSV로 연 파일은 원래 인코딩·줄 끝·줄마다의 칸 수와 고치지 않은 칸의 글(1,234·4.0·따옴표)을 그대로 지켜 저장합니다. 새 CSV는 UTF-8 BOM으로 써 엑셀이 한글을 바로 읽습니다. 쉼표·세미콜론·탭 구분자는 열 때 알아내 저장할 때 지키고(소수점 쉼표 표는 세미콜론), UTF-16 파일도 읽습니다(저장은 UTF-8 BOM).

## 웹판

브라우저에서 쓰는 wesheet: https://wesheet.weniv.co.kr.
화면과 시트 엔진은 데스크톱과 같은 코드이고 통로(`window.wsheet`)만 웹용(`web/client/doc/bridge.js`)이라, 시트 파일은 서버로 가지 않습니다.
AI 연결은 PC 설치형에만 있습니다. 개발·배포는 [web/README.md](web/README.md).
브라우저가 먼저 가져가는 단축키(Ctrl+9 행 숨기기, Ctrl+PgUp/PgDn 시트 옮기기, Ctrl+N·Ctrl+W)는 웹판에서 메뉴(행·열 → 행 숨기기·다음 시트·이전 시트, 파일 → 새 시트·탭 닫기 = Alt+N·Alt+W)로 합니다.
메뉴의 붙여넣기는 브라우저가 클립보드를 읽게 허락할 때만 되고, 막히면 Ctrl+V(값만은 Ctrl+Shift+V)를 알립니다.

## 실행

```bash
npm install
npm run dev        # 화면 개발 서버 + Electron
npm start          # 빌드한 화면으로 실행
```

## 점검

```bash
npm test           # 엔진(읽기·저장·되돌리기·행 넣기·데이터 지키기·CSV)·수식·표시 형식·MCP·AI 연결 설정 (node:test)
npm run smoke      # 실제 Electron: 열기 → 키보드로 치기 → MCP로 고치기 → 저장 → 다시 읽기 → AI → Claude Code 열기(claude 없음 → 등록 요청 복사)
npm run check:claude-code -- --call   # 실제 Claude Code로 등록 상태와 읽기 도구 호출 점검 (Claude 사용량이 조금 든다)
npm run smoke -- --packaged   # 설치판(release/win-unpacked)으로 같은 점검
node scripts/excel-check.mjs  # (개발용, 엑셀이 설치된 Windows) 이 앱이 저장한 파일을 엑셀로 열어 복구 없이 열리는지, 다시 계산한 값이 같은지 비교
npm run web:privacy   # 웹판을 Chromium·Firefox·WebKit에서 열고 고치고 저장하며, 시트 내용·파일 이름이 어떤 요청에도 담기지 않는지 확인 (web/README.md)
npm run web:objects   # (web:build 뒤) 웹판에서 메뉴로 차트를 넣고, [그림] 단추로 파일을 골라 넣고, 붙여넣기로 그림을 넣는다 (세 브라우저)
```

`excel-check`는 함수 179개를 쓴 시험 파일, 행 넣기·정렬·시트 이름 바꾸기를 거친 파일, 사용 안내 파일, 자동 필터를 걸고 끌어서 채운 파일을 만들어 엑셀에서 엽니다. 지금 모든 수식 값이 엑셀과 같고, 엑셀이 복구한 파일은 없으며, 엑셀도 같은 필터 범위·조건 열·숨긴 행으로 읽습니다.

## 데이터는 어디로 가나

설치판은 시트를 위니브 서버로 보내지 않고, 사용 통계나 오류 보고도 보내지 않습니다. 인터넷을 쓰는 때는 다음뿐입니다.

- 링크를 눌러 브라우저로 열 때

Claude나 ChatGPT 같은 AI를 연결하면, AI가 읽은 내용은 그 AI 회사로 전달됩니다. 연결하지 않으면 가지 않습니다.

웹판은 방문 수를 세려고 페이지 주소만 위니브로 보냅니다. 시트 내용과 파일 이름은 보내지 않습니다.

## 라이선스와 상표

- 함께 배포하는 패키지는 MIT·BSD·Apache 같은 라이선스만 씁니다. `npm run build`가 `scripts/third-party-notices.mjs`로 라이선스를 모으면서, GPL·AGPL·LGPL이나 비상업 전용 라이선스가 섞이면 빌드를 멈춥니다.
- 상표: 제품 이름·아이콘에 다른 회사의 상표를 쓰지 않고, 호환성은 형식 이름(xlsx·csv)으로 적습니다. 정보 창과 `THIRD-PARTY-NOTICES.txt`에 다음 고지를 넣습니다: "Microsoft와 Excel은 Microsoft Corporation의 상표이고, Google Sheets는 Google LLC의 상표입니다. wesheet는 이들 회사와 제휴·후원·승인 관계가 없습니다."
- 함수 이름·동작은 공개 사양을 따라 직접 구현했고, 다른 제품의 도움말 글은 옮기지 않았습니다.

## 설치 파일

```bash
npm run dist:win   # release/ 에 설치판(nsis)과 실행 파일 하나짜리(portable)
npm run dist:mac   # Mac에서 dmg
```

`v*` 태그를 올리거나 Actions 탭에서 `desktop`을 직접 실행하면 GitHub Actions가 Windows 설치 파일과 Mac dmg를 함께 만들고,
공개 저장소 [weniv/wenote-releases](https://github.com/weniv/wenote-releases)에 릴리스 `wesheet-v<버전>`으로 올립니다(wenote 가족과 같은 저장소, 태그로 나눔).
처음 한 번 이 저장소 Secrets에 `WENOTE_RELEASES_TOKEN`을 넣어야 합니다(wedocs README와 같은 방법).

### 서명

- **Windows**: CI가 Azure Artifact Signing으로 설치판·포터블·앱 실행 파일에 WENIV Corp. 코드 서명(타임스탬프 포함)을 하고,
  모두 서명됐는지 확인한 뒤에만 올립니다. Secrets `AZURE_TENANT_ID`·`AZURE_CLIENT_ID`·`AZURE_CLIENT_SECRET`이 필요합니다. 로컬 빌드(`npm run dist:win`)는 서명하지 않습니다.
- **Mac**: Secrets에 Apple 개발자 인증서(`MAC_CERTIFICATE_P12_BASE64`·`MAC_CERTIFICATE_PASSWORD`, 공증까지 하려면 `APPLE_ID`·`APPLE_APP_SPECIFIC_PASSWORD`·`APPLE_TEAM_ID`)가 있으면
  그것으로 서명·공증합니다(2026-10-17부터 Secrets가 들어 있어 배포판은 Developer ID 서명·Apple 공증판). 없으면(로컬 등) **ad-hoc 서명**을 합니다. CI는 dmg를 열어 `codesign --verify --deep --strict`로 앱 서명이 온전한지 확인합니다.
  서명이 아예 없으면 Mac이 "손상되었기 때문에 열 수 없습니다"라고만 하지만, ad-hoc 서명이면 확인되지 않은 개발자 경고가 나오고 이렇게 엽니다.
  1. dmg를 열어 wesheet를 응용 프로그램 폴더로 끌어 놓고 한 번 엽니다 (경고 창이 뜨면 닫습니다).
  2. **시스템 설정 → 개인정보 보호 및 보안**에서 아래쪽 "wesheet이(가) 차단되었습니다" 옆 **그래도 열기**를 누릅니다.
  3. 다시 열어 **열기**를 누릅니다. 다음부터는 묻지 않습니다.

## 짜임

```
desktop/
  xlsx/        시트 엔진 (화면·MCP 공용)
    parts.js       zip 묶음·관계·파일 종류            workbook.js   통합 문서·시트·셀·저장·되돌리기
    styles.js      모양(styles.xml)·테마 색            calc.js       다시 계산(의존 순서)
    ops.js         편집 동작(값·수식·모양·정렬·시트)   structure.js  행·열 넣기·지우기와 참조 옮기기
    read.js        읽기(범위·요약·찾기)                commands.js   AI 명령 목록
    filter.js      자동 필터(시트·표): 조건 읽기·걸기, 거른 행 숨기기     fill.js   끌어서 채우기 규칙(숫자·날짜·목록)
    condformat.js  조건부 서식 보기(칸마다 덧입힐 모양 계산)    charts.js  차트 보기(그림판의 차트 읽기)
    objects.js     그림·차트 만들기·옮기기·크기·지우기, 차트 고치기(DrawingML Chart 쓰기), 범위 → 계열
    io.js          열기·저장(xlsx·csv)                 blank.js      새 통합 문서      guide.js  사용 안내 파일
    numfmt.js      표시 형식   dates.js 날짜 일련번호   csv.js        CSV               xml.js    XML(읽은 그대로 다시 쓰기)
    formula/       수식: refs(A1 주소), parser, evaluate, functions(250개), values, structured(표 참조), transform(참조 옮기기·안전 검사·_xlfn)
  main/        Electron 메인: 창·탭·파일(main.cjs), 메뉴, 설정, AI 통로(aiBridge.cjs), AI 앱 설정 고치기(claudeConfig·chatgptConfig·claudeCodeConfig), 폴더 허락 요청(folderAccess)
  mcp/         AI 연결 MCP 서버(server.cjs), 도구(sheetTools.mjs), 앱 통로 손님(bridge.mjs)
  renderer/    화면 (React)
    App.jsx              탭 하나: 도구 막대·수식 입력줄·표·시트 탭·AI 패널·상태 줄, 명령·저장·AI 부탁 처리
    grid/Grid.jsx        표 (가상 스크롤, 틀 고정 네 구역, 선택, 편집 글 상자, 복사·붙여넣기)
    grid/geometry.js     열 너비·행 높이, 칸 모양 → CSS
    lib/sheetDoc.js      통합 문서 + 되돌리기·다시 실행·AI 명령·저장
scripts/       개발 실행, 라이선스 고지(검사), 점검(smoke), 엑셀 비교(excel-check)
tests/         node:test
```

## 다음 단계

- 구글 시트: `drive.file` 권한과 Google Picker로 사용자가 고른 파일만 다루는 방식(구글 앱 심사가 가벼움). 토큰은 Electron `safeStorage`에.
- 조건부 서식 만들기·고치기, 다른 시트 칸을 가리켜 참조 넣기.
- 차트 세부 꾸미기(계열마다 색, 눈금 최솟값·최댓값, 추세선)와 도형·글 상자.

## 라이선스

[MIT](LICENSE)입니다. 개인과 회사 모두 무료로 쓰고, 고치고, 나눠 줄 수 있습니다.

함께 들어간 라이브러리·글꼴·프로그램에는 각자의 라이선스가 적용됩니다: [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt).
`wesheet`·`WENIV` 이름과 로고는 MIT에 포함되지 않습니다. 고친 판을 나눠 줄 때는 다른 이름을 써 주세요.
