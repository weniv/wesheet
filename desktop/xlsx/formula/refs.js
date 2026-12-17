// A1 주소 도우미. 행·열은 0부터 센다 (A1 = { row: 0, col: 0 }).
export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

/** 0 → "A", 26 → "AA" */
export const colToName = (col) => {
  let n = col + 1;
  let name = "";
  while (n > 0) {
    const rest = (n - 1) % 26;
    name = String.fromCharCode(65 + rest) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
};

/** "AA" → 26 (잘못이면 -1) */
export const nameToCol = (name) => {
  const text = String(name).toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(text)) return -1;
  let n = 0;
  for (const ch of text) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
};

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})$/;

/** "$B$3" → { row: 2, col: 1, rowAbs: true, colAbs: true } (잘못이면 null) */
export const parseA1 = (text) => {
  const match = CELL.exec(String(text).trim());
  if (!match) return null;
  const col = nameToCol(match[2]);
  const row = Number(match[4]) - 1;
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null;
  return { row, col, rowAbs: match[3] === "$", colAbs: match[1] === "$" };
};

export const toA1 = (row, col, { rowAbs = false, colAbs = false } = {}) => `${colAbs ? "$" : ""}${colToName(col)}${rowAbs ? "$" : ""}${row + 1}`;

const COLS = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/;
const ROWS = /^\$?([0-9]{1,7}):\$?([0-9]{1,7})$/;

/** "A1:B5" | "B5" | "A:C" | "2:4" → { top, left, bottom, right } (잘못이면 null) */
export const parseRangeA1 = (text) => {
  const source = String(text).trim();
  const cols = COLS.exec(source);
  if (cols) {
    const a = nameToCol(cols[1]);
    const b = nameToCol(cols[2]);
    if (a < 0 || b < 0 || a >= MAX_COLS || b >= MAX_COLS) return null;
    return { top: 0, left: Math.min(a, b), bottom: MAX_ROWS - 1, right: Math.max(a, b) };
  }
  const rows = ROWS.exec(source);
  if (rows) {
    const a = Number(rows[1]) - 1;
    const b = Number(rows[2]) - 1;
    if (a < 0 || b < 0 || a >= MAX_ROWS || b >= MAX_ROWS) return null;
    return { top: Math.min(a, b), left: 0, bottom: Math.max(a, b), right: MAX_COLS - 1 };
  }
  const parts = source.split(":");
  if (parts.length > 2) return null;
  const first = parseA1(parts[0]);
  const second = parts.length === 2 ? parseA1(parts[1]) : first;
  if (!first || !second) return null;
  return { top: Math.min(first.row, second.row), left: Math.min(first.col, second.col), bottom: Math.max(first.row, second.row), right: Math.max(first.col, second.col) };
};

/** { top, left, bottom, right } → "A1:B5" (한 칸이면 "B5", 열·행 전체면 "A:C"·"2:4") */
export const rangeToA1 = ({ top, left, bottom, right }) => {
  if (top === 0 && bottom >= MAX_ROWS - 1 && !(left === 0 && right >= MAX_COLS - 1)) return `${colToName(left)}:${colToName(right)}`;
  if (left === 0 && right >= MAX_COLS - 1 && !(top === 0 && bottom >= MAX_ROWS - 1)) return `${top + 1}:${bottom + 1}`;
  if (top === bottom && left === right) return toA1(top, left);
  return `${toA1(top, left)}:${toA1(bottom, right)}`;
};

/** 엑셀처럼 필요할 때만 '…'로 감싼다 (' 는 '') */
export const quoteSheetName = (name) => {
  const text = String(name);
  const plain = /^(?:[A-Za-z_]|[^\x00-\x7F])(?:[A-Za-z0-9_.]|[^\x00-\x7F])*$/.test(text) && !CELL.test(text) && !/^(R\d*C\d*|R|C)$/i.test(text) && !/^(TRUE|FALSE)$/i.test(text);
  return plain ? text : `'${text.replace(/'/g, "''")}'`;
};

/** "'My Sheet'!A1:B2" → { sheet: "My Sheet" | null, range } (잘못이면 null) */
export const parseSheetRef = (text) => {
  const source = String(text).trim();
  let sheet = null;
  let rest = source;
  if (source.startsWith("'")) {
    let index = 1;
    let name = "";
    while (index < source.length) {
      if (source[index] === "'") {
        if (source[index + 1] === "'") {
          name += "'";
          index += 2;
          continue;
        }
        break;
      }
      name += source[index];
      index += 1;
    }
    if (source[index] !== "'" || source[index + 1] !== "!") return null;
    sheet = name;
    rest = source.slice(index + 2);
  } else {
    const bang = source.lastIndexOf("!");
    if (bang >= 0) {
      sheet = source.slice(0, bang);
      rest = source.slice(bang + 1);
      if (!sheet) return null;
    }
  }
  const range = parseRangeA1(rest);
  return range ? { sheet, range } : null;
};
