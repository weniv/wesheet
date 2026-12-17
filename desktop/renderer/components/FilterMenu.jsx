// 자동 필터 메뉴: 머리글의 필터 단추를 누르면 뜬다. 정렬, 값 고르기(찾기·모두 선택), 조건으로 거르기(크기 비교·포함), 이 열 필터 지우기.
// 조건은 AI 도구 filter_rows의 condition과 같은 꼴({ kind: "custom", and, items })로 만든다.
// 값 목록과 체크는 xlsx/filter.js columnChoices가 만든다. 확인을 누르면 고른 값으로 조건을 만들어 App에 넘긴다.
import { useEffect, useMemo, useRef, useState } from "react";
import { columnChoices, criteriaFromChoices } from "../../xlsx/filter.js";
import Icon from "./Icon.jsx";

const KIND_NOTE = {
  custom: "엑셀에서 만든 조건(크기 비교·무늬)이 걸려 있어요. 값을 고르면 그 조건 대신 들어가요.",
  top10: "엑셀에서 만든 '상위·하위' 조건이 걸려 있어요. 값을 고르면 그 조건 대신 들어가요.",
  dynamic: "엑셀에서 만든 조건(평균·날짜)이 걸려 있어요. 값을 고르면 그 조건 대신 들어가요.",
  other: "이 앱이 계산하지 못하는 조건(색·아이콘)이 걸려 있어요. 값을 고르면 그 조건 대신 들어가요.",
};

// 화면에 보이는 조건 → 엑셀 customFilter (포함·시작·끝은 * 무늬로)
const OPERATORS = [
  ["equal", "같음"],
  ["notEqual", "같지 않음"],
  ["greaterThan", "보다 큼"],
  ["greaterThanOrEqual", "이상"],
  ["lessThan", "보다 작음"],
  ["lessThanOrEqual", "이하"],
  ["contains", "포함"],
  ["notContains", "포함하지 않음"],
  ["beginsWith", "로 시작"],
  ["endsWith", "로 끝남"],
];
const toCustom = ({ operator, value }) => {
  const text = String(value ?? "");
  if (operator === "contains") return { operator: "equal", val: `*${text}*` };
  if (operator === "notContains") return { operator: "notEqual", val: `*${text}*` };
  if (operator === "beginsWith") return { operator: "equal", val: `${text}*` };
  if (operator === "endsWith") return { operator: "equal", val: `*${text}` };
  return { operator, val: text };
};
const fromCustom = ({ operator, val }) => {
  const text = String(val ?? "");
  const inner = /^\*(.*)\*$/.exec(text);
  if (inner && !/[*?]/.test(inner[1])) return { operator: operator === "notEqual" ? "notContains" : "contains", value: inner[1] };
  if (operator === "equal" && /^[^*?]+\*$/.test(text)) return { operator: "beginsWith", value: text.slice(0, -1) };
  if (operator === "equal" && /^\*[^*?]+$/.test(text)) return { operator: "endsWith", value: text.slice(1) };
  return { operator: operator || "equal", value: text };
};

/** 조건 둘까지 (그리고·또는) */
const ConditionForm = ({ initial, onApply, onCancel }) => {
  const [rules, setRules] = useState(() => {
    const items = initial?.kind === "custom" ? initial.items.map(fromCustom) : [];
    return [items[0] || { operator: "greaterThanOrEqual", value: "" }, items[1] || { operator: "", value: "" }];
  });
  const [and, setAnd] = useState(initial?.kind === "custom" ? initial.and : true);
  const firstRef = useRef(null);
  useEffect(() => firstRef.current?.focus(), []);
  const update = (index, change) => setRules((list) => list.map((item, i) => (i === index ? { ...item, ...change } : item)));
  const used = rules.filter((item, index) => item.operator && (index === 0 || item.value !== ""));
  const submit = () => {
    if (!used.length || used[0].value === "") return;
    onApply({ kind: "custom", and, items: used.map(toCustom) });
  };
  const row = (index) => (
    <div className="filter-rule">
      <select value={rules[index].operator} aria-label={`${index + 1}번째 조건`} onChange={(event) => update(index, { operator: event.target.value })}>
        {index > 0 && <option value="">(없음)</option>}
        {OPERATORS.map(([value, label]) => (
          <option key={value} value={value}>
            {label}
          </option>
        ))}
      </select>
      <input
        ref={index === 0 ? firstRef : undefined}
        type="text"
        value={rules[index].value}
        aria-label={`${index + 1}번째 값`}
        disabled={!rules[index].operator}
        onChange={(event) => update(index, { value: event.target.value })}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            submit();
          }
        }}
      />
    </div>
  );
  return (
    <div className="filter-condition" role="group" aria-label="조건으로 거르기">
      <p className="filter-note">이 열 값이 조건에 맞는 행만 보여요.</p>
      {row(0)}
      <div className="filter-join" role="radiogroup" aria-label="두 조건 잇기">
        <label>
          <input type="radio" checked={and} onChange={() => setAnd(true)} />
          그리고
        </label>
        <label>
          <input type="radio" checked={!and} onChange={() => setAnd(false)} />
          또는
        </label>
      </div>
      {row(1)}
      <div className="filter-actions">
        <button type="button" className="button small" onClick={onCancel}>
          값 고르기로
        </button>
        <button type="button" className="button small primary" disabled={!used.length || used[0].value === ""} onClick={submit}>
          확인
        </button>
      </div>
    </div>
  );
};

/**
 * @param {{ wb, sheet, hostId: string, col: number, x: number, y: number, onApply: (criteria) => void, onSort: (desc: boolean) => void, onClose: () => void }} props
 */
const FilterMenu = ({ wb, sheet, hostId, col, x, y, onApply, onSort, onClose }) => {
  const ref = useRef(null);
  const searchRef = useRef(null);
  const choices = useMemo(() => {
    try {
      return columnChoices(wb, sheet, hostId, col);
    } catch {
      return null;
    }
  }, [wb, sheet, hostId, col]);
  const [checked, setChecked] = useState(() => (choices ? choices.items.map((item) => item.checked) : []));
  const [blankChecked, setBlankChecked] = useState(() => !!choices?.blank?.checked);
  const [query, setQuery] = useState("");
  const [mode, setMode] = useState(() => (choices?.criteria.kind === "custom" ? "condition" : "values"));

  useEffect(() => {
    const close = (event) => {
      if (!ref.current?.contains(event.target)) onClose();
    };
    const key = (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        onClose();
      }
    };
    window.addEventListener("mousedown", close);
    window.addEventListener("keydown", key);
    window.addEventListener("blur", onClose);
    searchRef.current?.focus();
    return () => {
      window.removeEventListener("mousedown", close);
      window.removeEventListener("keydown", key);
      window.removeEventListener("blur", onClose);
    };
  }, [onClose]);

  if (!choices) return null;
  const needle = query.trim().toLowerCase();
  const shown = choices.items.map((item, index) => ({ item, index })).filter(({ item }) => !needle || item.text.toLowerCase().includes(needle));
  const blankShown = !!choices.blank && (!needle || "(빈 칸)".includes(needle));
  const allShownChecked = shown.every(({ index }) => checked[index]) && (!blankShown || blankChecked);
  const active = choices.criteria.kind !== "none";

  const toggleAll = () => {
    const next = !allShownChecked;
    setChecked((list) => list.map((value, index) => (shown.some((entry) => entry.index === index) ? next : value)));
    if (blankShown) setBlankChecked(next);
  };

  const apply = () => {
    // 찾는 글이 있으면 찾은 값만 남긴다 (엑셀과 같다)
    const items = choices.items.map((item, index) => ({ ...item, checked: checked[index] && (!needle || item.text.toLowerCase().includes(needle)) }));
    const blank = choices.blank ? { ...choices.blank, checked: blankChecked && blankShown } : null;
    if (!items.some((item) => item.checked) && !blank?.checked) return;
    const criteria = criteriaFromChoices(items, blank);
    // 값을 모두 골랐는데 원래 조건도 없으면 아무것도 하지 않는다
    if (!criteria && !active) {
      onClose();
      return;
    }
    onApply(criteria);
  };

  const nothing = !shown.some(({ index }) => checked[index]) && !(blankShown && blankChecked);
  const width = 260;
  const left = Math.max(4, Math.min(x, window.innerWidth - width - 8));
  const top = Math.max(4, Math.min(y, window.innerHeight - 440));

  return (
    <div className="filter-menu" ref={ref} role="dialog" aria-label="필터" style={{ left, top, width }}>
      <button type="button" className="filter-menu-item" onClick={() => onSort(false)}>
        <Icon name="bars-arrow-up" size="16px" />
        오름차순 정렬
      </button>
      <button type="button" className="filter-menu-item" onClick={() => onSort(true)}>
        <Icon name="bars-arrow-down" size="16px" />
        내림차순 정렬
      </button>
      <button type="button" className="filter-menu-item" disabled={!active} onClick={() => onApply(null)}>
        <Icon name="x-mark" size="16px" />이 열 필터 지우기
      </button>
      {mode === "values" && (
        <button type="button" className="filter-menu-item" onClick={() => setMode("condition")}>
          <Icon name="funnel" size="16px" />
          조건으로 거르기…
        </button>
      )}
      <div className="context-sep" role="separator" />
      {mode === "condition" ? (
        <ConditionForm initial={choices.criteria} onApply={onApply} onCancel={() => setMode("values")} />
      ) : (
        <>
      {active && choices.criteria.kind !== "values" && <p className="filter-note">{KIND_NOTE[choices.criteria.kind] || KIND_NOTE.other}</p>}
      <label className="filter-search">
        <Icon name="magnifying-glass" size="14px" />
        <input
          ref={searchRef}
          type="search"
          value={query}
          placeholder="값 찾기"
          aria-label="값 찾기"
          onChange={(event) => setQuery(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === "Enter") {
              event.preventDefault();
              apply();
            }
          }}
        />
      </label>
      <div className="filter-list" role="group" aria-label="보일 값">
        <label className="filter-choice is-all">
          <input type="checkbox" checked={allShownChecked} onChange={toggleAll} />
          <span>{needle ? "(찾은 값 모두)" : "(모두 선택)"}</span>
        </label>
        {shown.slice(0, choices.limit || 5000).map(({ item, index }) => (
          <label key={index} className="filter-choice">
            <input type="checkbox" checked={checked[index]} onChange={() => setChecked((list) => list.map((value, i) => (i === index ? !value : value)))} />
            <span className="filter-text">{item.text}</span>
            <span className="filter-count">{item.count}</span>
          </label>
        ))}
        {blankShown && (
          <label className="filter-choice">
            <input type="checkbox" checked={blankChecked} onChange={() => setBlankChecked((value) => !value)} />
            <span className="filter-text">(빈 칸)</span>
            <span className="filter-count">{choices.blank.count}</span>
          </label>
        )}
        {!shown.length && !blankShown && <p className="filter-empty">찾는 값이 없어요.</p>}
      </div>
      {choices.truncated && shown.length > (choices.limit || 5000) && <p className="filter-note">값이 많아 앞의 {(choices.limit || 5000).toLocaleString("ko-KR")}개만 보여요. 찾기로 좁혀 고를 수 있어요 (보이지 않는 값은 지금 상태 그대로 둬요).</p>}
      <div className="filter-actions">
        <button type="button" className="button small" onClick={onClose}>
          취소
        </button>
        <button type="button" className="button small primary" disabled={nothing} onClick={apply}>
          확인
        </button>
      </div>
        </>
      )}
    </div>
  );
};

export default FilterMenu;
