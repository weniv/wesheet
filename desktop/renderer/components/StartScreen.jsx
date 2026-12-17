// 시작 화면: 새 시트, 열기, 최근 파일. 파일을 끌어다 놓아도 연다.
import Icon from "./Icon.jsx";

const fileName = (filePath) => filePath.split(/[\\/]/).pop();
const folderOf = (filePath) => filePath.split(/[\\/]/).slice(0, -1).join("\\");
// 최근 파일은 경로 (웹판을 만들면 { path, name, folder }도 받는다)
const recentOf = (entry) => (typeof entry === "string" ? { path: entry, name: fileName(entry), folder: folderOf(entry) } : entry);
const web = !!window.wsheet?.web;

const StartScreen = ({ recentFiles, onNew, onOpen, onOpenPath, aiConnected, onAi }) => (
  <main className="start">
    <div className="start-card">
      <h1 className="start-title">wesheet</h1>
      <p className="start-lead">
        {web
          ? "브라우저에서 시트 파일을 열고 고쳐요. 파일은 서버로 보내지 않고 이 브라우저에서만 다뤄요."
          : "xlsx·csv 시트를 열고 고쳐요. Claude·ChatGPT·Claude Code에 연결하면 AI가 시트를 고치는 모습을 이 화면에서 바로 볼 수 있어요."}
      </p>
      <div className="start-actions">
        <button type="button" className="button primary large" onClick={onNew}>
          <Icon name="document-plus" />새 시트
        </button>
        <button type="button" className="button large" onClick={onOpen}>
          <Icon name="folder-open" />
          파일 열기
        </button>
        <button type="button" className="button large" onClick={onAi}>
          <Icon name="sparkles" />
          {aiConnected ? "AI 연결 상태" : "AI 연결하기"}
        </button>
      </div>
      <p className="start-drop">xlsx·xlsm·csv 파일을 이 창에 끌어다 놓아도 열려요. 옛 .xls 파일은 엑셀에서 .xlsx로 저장한 뒤 열어 주세요.</p>
      {recentFiles?.length > 0 && (
        <section className="start-recent">
          <h2>최근 파일</h2>
          <ul>
            {recentFiles.map(recentOf).map((recent) => (
              <li key={recent.path}>
                <button type="button" onClick={() => onOpenPath(recent.path)} title={web ? recent.name : recent.path}>
                  <Icon name="table-cells" size="1.1em" />
                  <span className="recent-name">{recent.name}</span>
                  <span className="recent-folder">{recent.folder}</span>
                </button>
              </li>
            ))}
          </ul>
        </section>
      )}
    </div>
  </main>
);

export default StartScreen;
