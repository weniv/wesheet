// 찾기·바꾸기 막대. 지금 시트(또는 모든 시트)에서 보이는 글과 수식을 찾고, 글 칸만 바꾼다 (수식 칸은 건드리지 않는다).
import { useEffect, useRef, useState } from "react";
import Icon from "./Icon.jsx";

const FindBar = ({ replace, onFind, onReplace, onClose }) => {
  const [query, setQuery] = useState("");
  const [replacement, setReplacement] = useState("");
  const [options, setOptions] = useState({ allSheets: false, matchCase: false, wholeCell: false });
  const [status, setStatus] = useState("");
  const inputRef = useRef(null);
  useEffect(() => inputRef.current?.focus(), [replace]);
  const find = (step) => setStatus(query ? onFind(query, options, step) : "");
  return (
    <div className="findbar" role="search">
      <div className="findbar-row">
        <Icon name="magnifying-glass" size="16px" />
        <input
          ref={inputRef}
          value={query}
          placeholder="찾을 글"
          aria-label="찾을 글"
          onChange={(event) => setQuery(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === "Enter") find(event.shiftKey ? -1 : 1);
            if (event.key === "Escape") onClose();
          }}
        />
        <span className="findbar-count">{status}</span>
        <button type="button" className="icon-button" title="이전 (Shift+Enter)" aria-label="이전" onClick={() => find(-1)}>
          <Icon name="chevron-up" size="16px" />
        </button>
        <button type="button" className="icon-button" title="다음 (Enter)" aria-label="다음" onClick={() => find(1)}>
          <Icon name="chevron-down" size="16px" />
        </button>
        <button type="button" className="icon-button" title="닫기 (Esc)" aria-label="찾기 닫기" onClick={onClose}>
          <Icon name="x-mark" size="16px" />
        </button>
      </div>
      {replace && (
        <div className="findbar-row">
          <Icon name="arrows-right-left" size="16px" />
          <input value={replacement} placeholder="바꿀 글" aria-label="바꿀 글" onChange={(event) => setReplacement(event.target.value)} onKeyDown={(event) => event.key === "Escape" && onClose()} />
          <button type="button" className="button small" onClick={() => setStatus(onReplace(query, replacement, options, false))}>
            바꾸기
          </button>
          <button type="button" className="button small" onClick={() => setStatus(onReplace(query, replacement, options, true))}>
            모두 바꾸기
          </button>
        </div>
      )}
      <div className="findbar-row findbar-options">
        <label>
          <input type="checkbox" checked={options.allSheets} onChange={(event) => setOptions({ ...options, allSheets: event.target.checked })} />
          모든 시트
        </label>
        <label>
          <input type="checkbox" checked={options.matchCase} onChange={(event) => setOptions({ ...options, matchCase: event.target.checked })} />
          대소문자 구분
        </label>
        <label>
          <input type="checkbox" checked={options.wholeCell} onChange={(event) => setOptions({ ...options, wholeCell: event.target.checked })} />
          칸 전체가 같을 때만
        </label>
      </div>
    </div>
  );
};

export default FindBar;
