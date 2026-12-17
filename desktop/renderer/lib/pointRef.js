// 수식을 치는 동안 칸을 눌러(또는 방향키로) 참조를 넣는다 (엑셀의 '가리키기'). 화면과 시험이 함께 쓰는 순수 함수.
import { rangeToA1, toA1 } from "../../xlsx/formula/refs.js";

/** 참조를 넣을 수 있는 자리인가: 수식이고, 커서 앞(빈칸 무시)이 = ( , 연산자 따위이거나 방금 넣은 참조 끝 */
export const canPoint = (text, caret, point = null) => {
  if (typeof text !== "string" || !text.startsWith("=")) return false;
  if (point && point.end === caret) return true;
  const before = text.slice(0, caret).replace(/\s+$/, "");
  if (!before.length) return false;
  // 따옴표 안(글자)에서는 넣지 않는다
  if ((before.match(/"/g) || []).length % 2 === 1) return false;
  return /[=+\-*/^&(,;<>:%]$/.test(before);
};

/**
 * 참조를 넣거나(방금 넣은 것이 있으면 바꾼다) 글과 새 가리키기 상태를 돌려준다.
 * @param {{ text: string, caret: number, point: null | { start, end, anchor, cell } }} state
 * @param {{ anchor: { row, col }, cell: { row, col } }} target anchor~cell 범위 (한 칸이면 둘이 같다)
 */
export const insertPoint = ({ text, caret, point }, { anchor, cell }) => {
  const replacing = point && point.end === caret;
  const start = replacing ? point.start : caret;
  const end = replacing ? point.end : caret;
  const ref =
    anchor.row === cell.row && anchor.col === cell.col
      ? toA1(cell.row, cell.col)
      : rangeToA1({ top: Math.min(anchor.row, cell.row), left: Math.min(anchor.col, cell.col), bottom: Math.max(anchor.row, cell.row), right: Math.max(anchor.col, cell.col) });
  return { text: `${text.slice(0, start)}${ref}${text.slice(end)}`, point: { start, end: start + ref.length, anchor, cell } };
};

// 참조 하나: (시트!)$A$1 또는 (시트!)$A$1:$B$2. 함수 이름(LOG10( 등)과 구분하려고 뒤에 '('가 오면 참조가 아니다
const REF = /((?:'[^']*'|[A-Za-z_ㄱ-힝][\w.ㄱ-힝]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\w(])/g;

/** 칸 참조 하나의 다음 고정 모양: A1 → $A$1 → A$1 → $A1 → A1 (엑셀의 F4) */
const nextAnchor = (colFixed, rowFixed) => (!colFixed && !rowFixed ? ["$", "$"] : colFixed && rowFixed ? ["", "$"] : !colFixed && rowFixed ? ["$", ""] : ["", ""]);

/**
 * F4: 커서가 있는(또는 바로 뒤에 있는) 참조의 $ 고정을 돌린다. 범위면 두 끝을 같이.
 * @returns {{ text, caret } | null} 바꿀 참조가 없으면 null
 */
export const cycleReference = (text, caret) => {
  if (typeof text !== "string" || !text.startsWith("=")) return null;
  // 따옴표 안의 글은 건너뛴다
  const quoted = [];
  for (const match of text.matchAll(/"[^"]*"?/g)) quoted.push([match.index, match.index + match[0].length]);
  REF.lastIndex = 0;
  for (const match of text.matchAll(REF)) {
    const start = match.index;
    const end = start + match[0].length;
    if (start > 0 && /[\w$.]/.test(text[start - 1])) continue;
    if (quoted.some(([a, b]) => start >= a && start < b)) continue;
    if (caret < start || caret > end) continue;
    const [, sheet = "", c1, col1, r1, row1, c2, col2, r2, row2] = match;
    const [nc, nr] = nextAnchor(!!c1, !!r1);
    let ref = `${sheet}${nc}${col1}${nr}${row1}`;
    if (col2) ref += `:${nc}${col2}${nr}${row2}`;
    return { text: `${text.slice(0, start)}${ref}${text.slice(end)}`, caret: start + ref.length };
  }
  return null;
};
