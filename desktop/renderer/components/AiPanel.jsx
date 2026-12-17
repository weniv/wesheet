// AI 패널: Claude·ChatGPT·Claude Code 연결 상태와, AI가 이 파일에서 한 일을 차례로 보인다.
import Icon from "./Icon.jsx";

const time = (date) => date.toLocaleTimeString("ko-KR", { hour: "2-digit", minute: "2-digit", second: "2-digit" });

const EXAMPLES = [
  "지금 보는 시트 맨 아래에 합계 행을 넣어 줘",
  "점수 열을 큰 순서로 정렬하고 머리글을 굵게 해 줘",
  "부서별 인원과 평균 점수 표를 새 시트에 만들어 줘",
  "이 명단에서 전화번호가 빠진 사람을 찾아 줘",
];

/**
 * @param {{ connected: boolean, folders: string[], log: Array<{ id, at: Date, label, text, error, kind }>, onClose, onConnect: (action) => void, onUndo }} props
 */
const AiPanel = ({ connected, folders, log, onClose, onConnect, onUndo }) => (
  <aside className="ai-panel" aria-label="AI">
    <header className="ai-panel-head">
      <Icon name="sparkles" size="18px" />
      <h2>AI와 함께 쓰기</h2>
      <button type="button" className="icon-button" onClick={onClose} aria-label="AI 패널 닫기" title="닫기">
        <Icon name="x-mark" size="18px" />
      </button>
    </header>
    {!connected ? (
      <section className="ai-connect">
        <p>
          Claude Desktop·Claude Code·ChatGPT Desktop·Codex에 연결하면, 채팅으로 부탁한 일을 AI가 <b>이 화면에서 바로</b> 고쳐요. 고친 칸은 잠시 파랗게 표시되고, 마음에
          들지 않으면 Ctrl+Z로 되돌리면 돼요.
        </p>
        <div className="ai-connect-buttons">
          <button type="button" className="button primary" onClick={() => onConnect("connectClaude")}>
            <Icon name="link" size="16px" />
            Claude Desktop에 연결
          </button>
          <button type="button" className="button" onClick={() => onConnect("connectChatGPT")}>
            <Icon name="link" size="16px" />
            ChatGPT Desktop에 연결
          </button>
          <button type="button" className="button" onClick={() => onConnect("connectClaudeCode")}>
            <Icon name="link" size="16px" />
            Claude Code에 연결
          </button>
          <button type="button" className="button" onClick={() => onConnect("openClaudeCode")}>
            <Icon name="arrow-top-right-on-square" size="16px" />
            Claude Code 열기
          </button>

          <button type="button" className="button" onClick={() => onConnect("connectCodex")}>Codex에 연결</button>
          <button type="button" className="button" onClick={() => onConnect("openCodex")} title="지금 문서의 폴더에서 새 Codex 터미널을 열어요">Codex 열기</button>
        </div>
        <p className="ai-note">
          연결할 때 AI가 볼 폴더를 골라요. 그 폴더 안의 파일과 이 앱에 열린 파일만 AI가 다룰 수 있어요. AI가 읽은 시트 내용은 Claude·ChatGPT로 보내지니, 개인정보가 든 시트는 조심해 주세요.
        </p>
      </section>
    ) : (
      <section className="ai-connect is-connected">
        <p className="ai-status">
          <span className="ai-dot" aria-hidden="true" />
          연결됨 — AI 앱에서 이렇게 부탁해 보세요
        </p>
        <ul className="ai-examples">
          {EXAMPLES.map((example) => (
            <li key={example}>“{example}”</li>
          ))}
        </ul>
        <div className="ai-connect-buttons ai-open-buttons">
          <button type="button" className="button" onClick={() => onConnect("openClaudeCode")} title="새 터미널 창에 Claude Code를 이 파일의 폴더에서 열어요">
            <Icon name="arrow-top-right-on-square" size="16px" />
            Claude Code 열기
          </button>
        </div>
        <div className="ai-folders">
          <span>AI가 볼 폴더</span>
          {folders.length ? folders.map((folder) => <code key={folder}>{folder}</code>) : <em>아직 없어요</em>}
          <button type="button" className="link-button" onClick={() => onConnect("chooseAiFolders")}>
            폴더 바꾸기
          </button>
        </div>
      </section>
    )}
    <section className="ai-log">
      <h3>이 파일에서 AI가 한 일</h3>
      {log.length === 0 ? (
        <p className="ai-empty">아직 없어요. AI가 시트를 읽거나 고치면 여기에 차례로 나와요.</p>
      ) : (
        <ol>
          {[...log].reverse().map((entry) => (
            <li key={entry.id} className={`ai-entry kind-${entry.kind}${entry.error ? " is-error" : ""}`}>
              <div className="ai-entry-head">
                <Icon name={entry.error ? "exclamation-triangle" : entry.kind === "edit" ? "pencil-square" : "eye"} size="15px" />
                <strong>{entry.label}</strong>
                <time>{time(entry.at)}</time>
              </div>
              {entry.text && <p>{entry.text}</p>}
            </li>
          ))}
        </ol>
      )}
      {log.some((entry) => entry.kind === "edit" && !entry.error) && (
        <button type="button" className="button small" onClick={onUndo}>
          <Icon name="arrow-uturn-left" size="15px" />
          마지막 편집 되돌리기
        </button>
      )}
    </section>
  </aside>
);

export default AiPanel;
