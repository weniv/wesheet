// 수식 입력줄: 왼쪽은 주소 칸(B5를 치면 그리로 간다), 오른쪽은 활성 칸의 글·수식. 여기서 고쳐도 칸 편집과 같다.
import { useEffect, useState } from "react";
import { cycleReference } from "../lib/pointRef.js";

const FormulaBar = ({ address, text, editing, onStartEdit, onEditText, onCommit, onCancel, onGoto }) => {
  const [where, setWhere] = useState(address);
  useEffect(() => setWhere(address), [address]);
  return (
    <div className="formula-bar">
      <input
        className="name-box"
        value={where}
        aria-label="주소"
        title="주소 (B5나 A1:C10을 치고 Enter)"
        onChange={(event) => setWhere(event.target.value)}
        onFocus={(event) => event.target.select()}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            onGoto(where);
          } else if (event.key === "Escape") setWhere(address);
        }}
        onBlur={() => setWhere(address)}
      />
      <span className="fx" aria-hidden="true">
        fx
      </span>
      <textarea
        className="formula-input"
        rows={1}
        aria-label="칸 내용"
        spellCheck={false}
        value={editing ? editing.text : text}
        onFocus={() => {
          if (!editing) onStartEdit(text, "edit", "bar");
        }}
        onChange={(event) => onEditText(event.target.value)}
        onKeyDown={(event) => {
          if (event.nativeEvent.isComposing) return;
          if (event.key === "Enter" && !event.altKey) {
            event.preventDefault();
            onCommit(editing ? editing.text : text, { move: true });
          } else if (event.key === "Escape") {
            event.preventDefault();
            onCancel();
          } else if (event.key === "F4" && editing) {
            // 커서 자리 참조의 $ 고정을 돌린다 (칸 편집과 같다)
            event.preventDefault();
            const el = event.target;
            const next = cycleReference(editing.text, el.selectionStart ?? editing.text.length);
            if (next) {
              onEditText(next.text);
              requestAnimationFrame(() => el.setSelectionRange(next.caret, next.caret));
            }
          }
        }}
        onBlur={(event) => {
          if (editing?.source === "bar" && !event.relatedTarget?.classList?.contains("cell-editor") && !event.relatedTarget?.closest?.(".context-menu")) onCommit(editing.text);
        }}
      />
    </div>
  );
};

export default FormulaBar;
