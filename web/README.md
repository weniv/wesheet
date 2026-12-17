# wesheet 웹 버전

## 2026-10-16 웹 개선과 검증

- 파일을 연 뒤 다른 프로그램이 원본을 수정하거나 지웠으면 덮어쓰지 않고 다른 이름으로 저장하도록 알린다.
- 확인창을 순서대로 열고, 초점·Tab 이동·단축키를 창 안에 유지한다. 화면 준비가 늦게 끝나도 확인창 뒤 편집기로 초점을 빼앗지 않는다.
- `npm run web:check`: 세 브라우저에서 확인창 이름·초점·Tab 이동·배경 단축키 차단을 검증한다.
- 빌드 뒤 `WEB_PRIVACY_BASE=https://배포주소 node scripts/web-privacy.mjs`로 실제 웹판의 열기·편집·저장과 문서 유출 방지를 검증한다. 합성 문서만 사용하고 접속 통계는 시험 응답으로 바꾼다.
- `WEB_CHECK_BASE=https://배포주소 npm run web:check`로 운영 웹판의 키보드 동작을 확인한다.
- GitHub Actions의 `web` 작업은 웹 관련 변경마다 같은 검증을 자동 실행한다.

데스크톱 wesheet를 브라우저에서 쓰는 버전입니다. Docker로 띄웁니다. 주소: https://wesheet.weniv.co.kr

화면은 데스크톱과 **같은 코드**(`desktop/renderer`, React)를 쓰고, 시트를 읽고 고치고 묶는 일도 데스크톱처럼 화면이
**같은 엔진**(`desktop/xlsx`)으로 합니다. 바뀐 것은 화면과 앱 사이의 통로(데스크톱의 `desktop/preload.cjs` → `window.wsheet`)뿐입니다.
그래서 서버는 만든 화면 파일을 내주기만 하고(nginx), **시트 파일은 서버로 가지 않습니다.** (wedocs 웹판과 같은 짜임)

## 짜임

```
web/
  client/                 브라우저 화면 (Vite)
    index.html, host/     탭 틀: 메뉴 줄, 탭 줄(desktop/renderer/tabs 그대로), 탭마다 시트 화면 iframe
    doc.html, doc/        시트 화면: bridge.js(window.wsheet 웹판)를 놓고 desktop/renderer/main.jsx를 띄운다
    shared/               파일 고르기·저장(files.js), 최근 파일·설정(store.js), 단축키(keys.js)
  vite.config.js          dist-web/ 로 빌드. 글꼴(desktop/fonts)은 app-fonts/에, 라이선스 글도 함께 복사
  nginx.conf              화면 파일 내주기, CSP
  Dockerfile, docker-compose.yml
```

| 데스크톱이 하던 일 | 웹에서 하는 곳 |
| --- | --- |
| 창·탭·창 제목, 닫을 때 저장할지 묻기, 묻는 창 | 탭 틀 (`client/host`) |
| 앱 메뉴·메뉴 단축키 | 메뉴 줄 (`host/menu.js`), 단축키 (`shared/keys.js`) |
| 파일 열기·저장 창, 파일에 쓰기 | 브라우저 파일 접근 API (Chrome·Edge). 그 밖의 브라우저는 열기 창 + 내려받기 |
| 최근 파일, 배율 | 이 브라우저의 IndexedDB·localStorage |
| 인쇄, PDF로 내보내기 | 브라우저 인쇄 창 (PDF는 인쇄 창에서 "PDF로 저장") |
| 처음 켤 때 사용 안내 파일 | 처음 들어왔을 때 같은 엔진(`desktop/xlsx/guide.js`)으로 만들어 연다 |
| AI 연결 (Claude·ChatGPT, MCP) | PC 설치형에만 있다. 메뉴 AI·AI 패널은 같게 두고, 누르면 PC 설치형을 알린다 |

- **Chrome·Edge (https)**: 연 파일에 그대로 저장(Ctrl+S), 다른 이름으로 저장(xlsx·csv·tsv), 최근 파일. 데스크톱과 거의 같습니다.
- **그 밖의 브라우저, 또는 http로 연 경우**: 저장하면 내려받기 폴더에 내려받습니다. 최근 파일은 없습니다.
- 브라우저가 내주지 않는 단축키는 바꿨습니다: 새 시트 `Alt+N`, 탭 닫기 `Alt+W`. 잘라내기·복사·붙여넣기는 메뉴 대신 단축키로 합니다.

## 개발

```bash
npm install
npm run web:dev       # Vite 개발 서버 (5197)
npm run web:build     # 라이선스 검사 후 dist-web/ 에 빌드
npm run web:preview   # 빌드한 화면 보기 (5198)
npm run web:privacy   # 빌드한 뒤 Chromium·Firefox·WebKit에서 시트 내용이 바깥으로 가지 않는지 확인 (아래)
```

## 시트 내용이 바깥으로 가지 않는지 확인 (`npm run web:privacy`)

`scripts/web-privacy.mjs`가 빌드한 화면(dist-web)을 가짜 주소 `https://sheet.test`에 올린 것처럼 Playwright로 내주고
(`nginx.conf`의 CSP 머리글 그대로), 브라우저가 내는 요청을 모두 기록합니다. 바깥과 통하는 것을 일부러 넣은 시험 파일
(WEBSERVICE·HYPERLINK·IMAGE·FILTERXML 수식, 인터넷 주소의 외부 통합 문서 링크·그림·하이퍼링크·웹 쿼리 데이터 연결)과
CP949 CSV를 열어 칸 고치기 → 정렬 → 수식 → 붙여넣기 → 저장(내려받기)을 한 뒤 다음을 단언합니다.

- 요청은 같은 출처의 정적 GET(쿼리·본문 없음)과 애널리틱스 POST(본문이 정확히 `{ url: 출처+경로 }`, 페이지를 열 때 한 번)뿐이다
- 어떤 요청의 주소·머리글·본문에도 칸 내용·파일 이름·시트 이름·친 글·붙여 넣은 글이 없다
- 웹소켓, CSP 위반(막힌 바깥 요청 시도), 그 밖의 주소로 가는 요청이 없다
- `nginx.conf`와 빌드한 meta CSP의 `connect-src`는 `'self'`(와 `data:`·`blob:`)와 애널리틱스 서버뿐이고, 그림·글꼴·스크립트·frame은 같은 출처만이다

애널리틱스 요청은 가로채서 답하므로 실제 수집 서버에는 가지 않습니다. 시험을 믿을 수 있는지 보려고, 화면에 칸 글을 쿼리로 보내는
스크립트와 바깥 그림을 부르는 스크립트를 일부러 넣어 보면 시험이 실패합니다(요청·CSP 위반을 잡는다).

## 웹판 올리기

`web/docker-compose.yml`로 띄웁니다. 앞단의 리버스 프록시(Traefik)가 https를 붙이는 것을 전제로 합니다. 주소와 네트워크 이름은 쓰는 환경에 맞게 바꿔 주세요.

```bash
cd web
docker compose up -d --build
```

컨테이너에는 사용자 파일이 남지 않습니다.

## 아직 하지 않는 것

- 로그인·접근 제한 (주소를 아는 사람은 누구나 쓸 수 있습니다. 시트는 각자 브라우저 안에서만 다룹니다)
- 브라우저를 닫았다 열 때 열려 있던 탭 다시 열기
- 메뉴에서 잘라내기·복사·붙여넣기 (단축키는 됩니다)
