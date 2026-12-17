// 차트 넣기·고치기 창: 종류, 쌓기, 데이터 범위, 계열 방향, 제목, 범례, 값 표시, 축 제목.
// 실제 차트는 App이 xlsx/objects.js(addChart·updateChart)로 만든다. 잘못된 범위 등은 그 오류 글을 창 안에 보인다.
import { useEffect, useRef, useState } from "react";

const TYPES = [
  ["column", "세로 막대"],
  ["bar", "가로 막대"],
  ["line", "꺾은선"],
  ["area", "영역"],
  ["pie", "원형"],
  ["doughnut", "도넛"],
  ["scatter", "분산형"],
  ["radar", "방사형"],
];

/** 종류 단추의 작은 그림 (SVG) */
const TypeIcon = ({ type }) => {
  const stroke = { fill: "none", stroke: "currentColor", strokeWidth: 1.6, strokeLinecap: "round", strokeLinejoin: "round" };
  const box = { width: 28, height: 22, viewBox: "0 0 28 22", "aria-hidden": true };
  if (type === "column")
    return (
      <svg {...box}>
        <rect x="4" y="10" width="5" height="10" fill="currentColor" opacity="0.55" />
        <rect x="11.5" y="4" width="5" height="16" fill="currentColor" />
        <rect x="19" y="8" width="5" height="12" fill="currentColor" opacity="0.75" />
      </svg>
    );
  if (type === "bar")
    return (
      <svg {...box}>
        <rect x="3" y="3" width="12" height="4" fill="currentColor" opacity="0.55" />
        <rect x="3" y="9" width="22" height="4" fill="currentColor" />
        <rect x="3" y="15" width="16" height="4" fill="currentColor" opacity="0.75" />
      </svg>
    );
  if (type === "line")
    return (
      <svg {...box}>
        <polyline points="3,17 10,9 16,13 25,4" {...stroke} />
      </svg>
    );
  if (type === "area")
    return (
      <svg {...box}>
        <polygon points="3,20 3,14 10,7 17,11 25,5 25,20" fill="currentColor" opacity="0.6" />
      </svg>
    );
  if (type === "pie")
    return (
      <svg {...box}>
        <circle cx="14" cy="11" r="8" fill="currentColor" opacity="0.45" />
        <path d="M14 11 L14 3 A8 8 0 0 1 21.6 13.5 Z" fill="currentColor" />
      </svg>
    );
  if (type === "doughnut")
    return (
      <svg {...box}>
        <circle cx="14" cy="11" r="6.5" fill="none" stroke="currentColor" strokeWidth="3.4" opacity="0.5" />
        <path d="M14 4.5 A6.5 6.5 0 0 1 20.3 12.6" fill="none" stroke="currentColor" strokeWidth="3.4" />
      </svg>
    );
  if (type === "scatter")
    return (
      <svg {...box}>
        {[
          [6, 16],
          [10, 12],
          [14, 14],
          [17, 8],
          [22, 6],
          [21, 12],
        ].map(([x, y]) => (
          <circle key={`${x}${y}`} cx={x} cy={y} r="1.8" fill="currentColor" />
        ))}
      </svg>
    );
  return (
    <svg {...box}>
      <polygon points="14,2 23,9 19.5,20 8.5,20 5,9" {...stroke} opacity="0.5" />
      <polygon points="14,6 19,10 17,17 10,16 8,10" fill="currentColor" opacity="0.55" />
    </svg>
  );
};

/**
 * @param {{ mode: "new"|"edit", initial: object, onApply: (values) => string|null, onClose: () => void }} props
 *   onApply는 실패하면 보일 오류 글을, 되면 null을 돌려준다
 */
const ChartDialog = ({ mode, initial, onApply, onClose }) => {
  const [values, setValues] = useState(() => ({ type: "column", grouping: "clustered", range: "", by: "auto", title: "", legend: "auto", labels: false, xTitle: "", yTitle: "", ...initial }));
  const [error, setError] = useState(null);
  const rangeRef = useRef(null);
  const set = (key) => (event) => setValues((current) => ({ ...current, [key]: event?.target ? (event.target.type === "checkbox" ? event.target.checked : event.target.value) : event }));
  const canStack = ["column", "bar", "line", "area"].includes(values.type);
  const hasAxes = !["pie", "doughnut", "radar"].includes(values.type);

  useEffect(() => {
    const key = (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        onClose();
      }
    };
    window.addEventListener("keydown", key);
    if (mode === "new") rangeRef.current?.select();
    return () => window.removeEventListener("keydown", key);
  }, [onClose, mode]);

  const submit = (event) => {
    event.preventDefault();
    const message = onApply(values);
    if (message) setError(message);
  };

  return (
    <div className="modal-backdrop" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <form className="modal chart-dialog" role="dialog" aria-label={mode === "new" ? "차트 넣기" : "차트 고치기"} onSubmit={submit}>
        <h2 className="modal-title">{mode === "new" ? "차트 넣기" : "차트 고치기"}</h2>
        <div className="chart-types" role="radiogroup" aria-label="차트 종류">
          {TYPES.map(([type, label]) => (
            <button key={type} type="button" role="radio" aria-checked={values.type === type} className={`chart-type${values.type === type ? " is-on" : ""}`} onClick={() => set("type")(type)}>
              <TypeIcon type={type} />
              <span>{label}</span>
            </button>
          ))}
        </div>
        {canStack && (
          <div className="chart-row">
            <span className="chart-label">쌓기</span>
            <div className="segmented">
              {[
                ["clustered", values.type === "line" || values.type === "area" ? "보통" : "묶은"],
                ["stacked", "누적"],
                ["percent", "100% 누적"],
              ].map(([value, label]) => (
                <button key={value} type="button" className={values.grouping === value ? "is-on" : ""} onClick={() => set("grouping")(value)}>
                  {label}
                </button>
              ))}
            </div>
          </div>
        )}
        <label className="chart-row">
          <span className="chart-label">데이터 범위</span>
          <input ref={rangeRef} className="chart-input" value={values.range} onChange={set("range")} placeholder="예: A1:D13" spellCheck={false} />
        </label>
        <p className="chart-hint">첫 행(머리글)은 계열 이름, 첫 열은 가로축 항목이 돼요. 값을 고치면 차트가 따라 바뀌어요.</p>
        <label className="chart-row">
          <span className="chart-label">계열</span>
          <select className="chart-input" value={values.by} onChange={set("by")}>
            <option value="auto">자동</option>
            <option value="columns">열마다 한 계열</option>
            <option value="rows">행마다 한 계열</option>
          </select>
        </label>
        <label className="chart-row">
          <span className="chart-label">제목</span>
          <input className="chart-input" value={values.title} onChange={set("title")} placeholder={mode === "new" ? "비우면 계열이 하나일 때 그 이름" : "비우면 제목 없음"} />
        </label>
        <label className="chart-row">
          <span className="chart-label">범례</span>
          <select className="chart-input" value={values.legend} onChange={set("legend")}>
            {mode === "new" && <option value="auto">자동</option>}
            <option value="bottom">아래</option>
            <option value="right">오른쪽</option>
            <option value="top">위</option>
            <option value="left">왼쪽</option>
            <option value="none">없음</option>
          </select>
        </label>
        {hasAxes && (
          <div className="chart-row">
            <span className="chart-label">축 제목</span>
            <input className="chart-input chart-half" value={values.xTitle} onChange={set("xTitle")} placeholder="가로축" aria-label="가로축 제목" />
            <input className="chart-input chart-half" value={values.yTitle} onChange={set("yTitle")} placeholder="세로축" aria-label="세로축 제목" />
          </div>
        )}
        <label className="chart-check">
          <input type="checkbox" checked={values.labels} onChange={set("labels")} />
          {values.type === "pie" || values.type === "doughnut" ? "조각에 백분율 쓰기" : "막대·점 위에 값 쓰기"}
        </label>
        {mode === "edit" && <p className="chart-hint">엑셀에서 꾸민 세부 색·글꼴은 기본 모양으로 돌아가요. Ctrl+Z로 되돌릴 수 있어요.</p>}
        {error && (
          <p className="chart-error" role="alert">
            {error}
          </p>
        )}
        <div className="modal-buttons">
          <button type="button" className="modal-button" onClick={onClose}>
            취소
          </button>
          <button type="submit" className="modal-button is-primary">
            {mode === "new" ? "넣기" : "바꾸기"}
          </button>
        </div>
      </form>
    </div>
  );
};

export default ChartDialog;
