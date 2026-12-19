// 작은 대화상자: 열 너비·행 높이 숫자로 정하기, 정렬(여러 기준·머리글).
// 고른 값은 AI 도구(set_column_width·set_row_height·sort_range)와 같은 엔진 함수로 간다 (App.jsx).
import { useEffect, useRef, useState } from "react";
import { colToName } from "../../xlsx/formula/refs.js";

/** 틀: Esc로 닫고, Enter(폼 제출)로 확인한다. 열리면 첫 입력 칸에 초점 */
export const Dialog = ({ title, onClose, onSubmit, submitLabel = "확인", children, wide = false }) => {
  const ref = useRef(null);
  useEffect(() => {
    const first = ref.current?.querySelector("input, select, button");
    first?.focus();
    if (first?.select) first.select();
  }, []);
  return (
    <div className="dialog-backdrop" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <form
        ref={ref}
        className={`dialog${wide ? " is-wide" : ""}`}
        role="dialog"
        aria-modal="true"
        aria-label={title}
        onKeyDown={(event) => {
          event.stopPropagation();
          if (event.key === "Escape") {
            event.preventDefault();
            onClose();
          }
        }}
        onSubmit={(event) => {
          event.preventDefault();
          onSubmit();
        }}
      >
        <h2 className="dialog-title">{title}</h2>
        <div className="dialog-body">{children}</div>
        <div className="dialog-actions">
          <button type="button" className="button small" onClick={onClose}>
            취소
          </button>
          <button type="submit" className="button small primary">
            {submitLabel}
          </button>
        </div>
      </form>
    </div>
  );
};

/** 열 너비(글자 수) 또는 행 높이(pt) */
export const SizeDialog = ({ kind, initial, label, onApply, onClose }) => {
  const [text, setText] = useState(String(Math.round(initial * 100) / 100));
  const [error, setError] = useState("");
  const max = kind === "col" ? 255 : 409;
  return (
    <Dialog
      title={kind === "col" ? "열 너비" : "행 높이"}
      onClose={onClose}
      onSubmit={() => {
        const value = Number(text);
        if (!(text.trim() !== "" && value >= 0 && value <= max)) {
          setError(`0~${max} 사이 숫자를 넣어 주세요.`);
          return;
        }
        onApply(value);
      }}
    >
      <label className="dialog-field">
        <span>
          {label} {kind === "col" ? "너비 (글자 수, 0~255)" : "높이 (pt, 0~409)"}
        </span>
        {/* type=number는 고른 자리를 알 수 없어 붙여넣기가 고른 글을 바꾸지 못한다 → 글 칸 + 숫자 자판 */}
        <input type="text" inputMode="decimal" value={text} onChange={(event) => setText(event.target.value)} aria-invalid={!!error} />
      </label>
      {error && <p className="dialog-error">{error}</p>}
    </Dialog>
  );
};

/**
 * 정렬: 기준 여러 개(열·순서), "첫 줄은 머리글" (짐작한 값으로 미리 채운다)
 * @param {{ range, header: boolean, headerNames: (string|null)[], activeCol: number }} props
 */
export const SortDialog = ({ range, header: initialHeader, headerNames, activeCol, onApply, onClose }) => {
  const [header, setHeader] = useState(initialHeader);
  const [levels, setLevels] = useState([{ col: Math.min(Math.max(activeCol, range.left), range.right), desc: false }]);
  const columns = [];
  for (let col = range.left; col <= range.right; col += 1) {
    const name = headerNames[col - range.left];
    columns.push({ col, label: header && name ? `${name} (${colToName(col)}열)` : `${colToName(col)}열` });
  }
  const update = (index, change) => setLevels((list) => list.map((item, i) => (i === index ? { ...item, ...change } : item)));
  return (
    <Dialog title="정렬" wide onClose={onClose} onSubmit={() => onApply({ header, keys: levels })} submitLabel="정렬">
      <p className="dialog-note">
        범위 {colToName(range.left)}
        {range.top + 1}:{colToName(range.right)}
        {range.bottom + 1}
      </p>
      <label className="dialog-check">
        <input type="checkbox" checked={header} onChange={(event) => setHeader(event.target.checked)} />
        첫 줄은 머리글 (정렬하지 않아요)
      </label>
      <ol className="sort-levels">
        {levels.map((level, index) => (
          <li key={index}>
            <span className="sort-level-label">{index === 0 ? "정렬 기준" : "다음 기준"}</span>
            <select value={level.col} aria-label={`${index + 1}번째 기준 열`} onChange={(event) => update(index, { col: Number(event.target.value) })}>
              {columns.map((item) => (
                <option key={item.col} value={item.col}>
                  {item.label}
                </option>
              ))}
            </select>
            <select value={level.desc ? "desc" : "asc"} aria-label={`${index + 1}번째 기준 순서`} onChange={(event) => update(index, { desc: event.target.value === "desc" })}>
              <option value="asc">오름차순 (가→하, 1→9)</option>
              <option value="desc">내림차순 (하→가, 9→1)</option>
            </select>
            {levels.length > 1 && (
              <button type="button" className="link-button" onClick={() => setLevels((list) => list.filter((_, i) => i !== index))}>
                빼기
              </button>
            )}
          </li>
        ))}
      </ol>
      {levels.length < 3 && columns.length > 1 && (
        <button type="button" className="button small" onClick={() => setLevels((list) => [...list, { col: columns.find((item) => !list.some((level) => level.col === item.col))?.col ?? range.left, desc: false }])}>
          기준 더하기
        </button>
      )}
    </Dialog>
  );
};

/** 단축키 표 (도움말 → 단축키). 웹판은 브라우저가 먼저 가져가는 키 대신 쓸 길을 함께 적는다 */
export const shortcutRows = ({ web, mod }) => [
  ["파일", [
    [web ? "Alt+N" : `${mod}+N`, web ? "새 시트 (브라우저가 Ctrl+N을 먼저 가져가요)" : "새 시트"],
    [`${mod}+O`, "열기"],
    [`${mod}+S`, "저장"],
    [`${mod}+Shift+S`, "다른 이름으로 저장"],
    [`${mod}+P`, "인쇄"],
  ]],
  ["칸 고치기", [
    ["F2", "칸 안에서 고치기"],
    ["Alt+Enter", "칸 안에서 줄 바꿈"],
    ["F4", "수식에서 $ 고정 바꾸기"],
    [`${mod}+Enter`, "고른 칸 모두에 같은 내용 넣기"],
    [`${mod}+D`, "아래로 채우기"],
    [`${mod}+;`, "오늘 날짜 넣기"],
    [`${mod}+Shift+;`, "지금 시각 넣기"],
    ["Alt+=", "자동 합계"],
    [`${mod}+Shift+V`, "값만 붙여넣기"],
    [`${mod}+Z / ${mod}+Y`, "실행 취소 / 다시 실행"],
  ]],
  ["이동·고르기", [
    [`${mod}+방향키`, "데이터 끝으로 이동"],
    ["Shift+Space", "행 고르기"],
    [mod === "Cmd" ? "Ctrl+Space" : `${mod}+Space`, mod === "Cmd" ? "열 고르기 (입력기와 겹치면 열 머리를 눌러요)" : "열 고르기"],
    [web ? "행·열 메뉴 → 다음 시트·이전 시트" : mod === "Cmd" ? "아래쪽 시트 탭 · 행·열 메뉴" : `${mod}+PgDn / ${mod}+PgUp`, web ? "시트 옮기기 (브라우저가 Ctrl+PgDn을 먼저 가져가요)" : mod === "Cmd" ? "시트 옮기기 (맥 노트북에는 PgDn 키가 없어요)" : "다음 시트 / 이전 시트"],
    [web ? "행·열 메뉴 → 행 숨기기" : `${mod}+9`, web ? "행 숨기기 (브라우저가 Ctrl+9를 먼저 가져가요)" : "행 숨기기"],
  ]],
];

export const ShortcutsDialog = ({ web = false, mod = "Ctrl", onClose }) => {
  const ref = useRef(null);
  useEffect(() => {
    ref.current?.querySelector("button")?.focus();
  }, []);
  return (
    <div className="dialog-backdrop" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <div
        ref={ref}
        className="dialog is-wide shortcuts-dialog"
        role="dialog"
        aria-modal="true"
        aria-label="단축키"
        onKeyDown={(event) => {
          event.stopPropagation();
          if (event.key === "Escape") {
            event.preventDefault();
            onClose();
          }
        }}
      >
        <h2 className="dialog-title">단축키</h2>
        <div className="dialog-body shortcuts-body">
          {shortcutRows({ web, mod }).map(([group, rows]) => (
            <table key={group} className="shortcuts-table">
              <caption>{group}</caption>
              <tbody>
                {rows.map(([keys, label]) => (
                  <tr key={keys + label}>
                    <th scope="row">
                      <kbd>{keys}</kbd>
                    </th>
                    <td>{label}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          ))}
        </div>
        <div className="dialog-actions">
          <button type="button" className="button small primary" onClick={onClose}>
            닫기
          </button>
        </div>
      </div>
    </div>
  );
};
