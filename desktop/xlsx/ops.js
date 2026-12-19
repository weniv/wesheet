// 시트 편집 동작. 화면(사람이 친 것)과 AI 명령(commands.js)이 같은 함수를 쓴다.
// 모두 편집(wb.begin ~ wb.commit) 안에서 부른다. 행·열은 0부터, 범위는 { top, left, bottom, right }.
//
// 데이터가 조용히 망가지지 않게:
// - AI의 값 쓰기는 글자를 글자 그대로 넣는다 ("010-1234", "00123", "=1+1"도 글자). 숫자처럼 보이는 글자는 결과에 알린다.
// - 수식이 든 칸은 overwriteFormulas 없이 값으로 덮어쓰지 않는다.
// - 병합 칸 가운데나 배열 수식 범위는 고치지 않는다.
import { MAX_COLS, MAX_ROWS, Sheet, cellKey, makeCell } from "./workbook.js";
import { FormulaError } from "./formula/evaluate.js";
import { parseFormula } from "./formula/parser.js";
import { checkFormulaSafety, translateFormula, transposeFormula, renameSheetInFormula, removeSheetFromFormula } from "./formula/transform.js";
import { rangeToA1, toA1 } from "./formula/refs.js";
import { parseDateText } from "./dates.js";
import { formatKind } from "./numfmt.js";
import { BORDER_SIDES } from "./styles.js";
import { parseXml } from "./xml.js";
import { CONTENT_TYPE, REL, kid, kids, prefixed, relKind, relsPathOf } from "./parts.js";
import { sheetFormulaNodes } from "./structure.js";
import { analyzeFormula } from "./calc.js";
import { fillSeries } from "./fill.js";

export class OpError extends Error {
  constructor(message) {
    super(message);
    this.name = "OpError";
  }
}

/** 한 번에 고칠 수 있는 칸 수 (AI가 실수로 시트 전체를 덮어쓰지 않게) */
export const MAX_CELLS_PER_EDIT = 20000;

export const NUMBER_FORMATS = {
  general: "General",
  number: "#,##0",
  number2: "#,##0.00",
  currency: '"₩"#,##0',
  percent: "0%",
  percent2: "0.00%",
  date: "yyyy-mm-dd",
  korean_date: 'yyyy"년" m"월" d"일"',
  datetime: "yyyy-mm-dd hh:mm",
  time: "hh:mm",
  text: "@",
};

const NUMBER_TEXT = /^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/;
const looksNumeric = (text) => NUMBER_TEXT.test(text.trim()) || /^[+-]?\d*\.\d+$/.test(text.trim());
const addr = (row, col) => toA1(row, col);

/** 새 칸이 받을 모양: 칸에 있던 것 → 행 모양 → 열 모양 */
export const styleFor = (sheet, row, col) => {
  const cell = sheet.cells.get(cellKey(row, col));
  if (cell) return cell.s;
  const rowMeta = sheet.meta.rows.get(row);
  if (rowMeta?.attrs?.s && (rowMeta.attrs.customFormat === "1" || rowMeta.attrs.customFormat === "true")) return Number(rowMeta.attrs.s) || 0;
  const colMeta = sheet.meta.cols.find((item) => col + 1 >= item.min && col + 1 <= item.max);
  return Number(colMeta?.attrs?.style) || 0;
};

/** 고칠 수 없는 칸이면 까닭 (병합 칸 가운데, 배열 수식) */
const blockedReason = (sheet, row, col) => {
  const merge = sheet.mergeAt(row, col);
  if (merge && (merge.top !== row || merge.left !== col)) return `${addr(row, col)}은(는) 병합된 칸(${rangeToA1(merge)})의 가운데예요. 왼쪽 위 칸 ${addr(merge.top, merge.left)}에 써 주세요.`;
  for (const cell of sheet.cells.values()) {
    if (cell.fk !== "array" || !cell.fref) continue;
    const [start, end = start] = cell.fref.split(":");
    const range = { ...rangeOfRef(start), ...rangeEnd(end) };
    if (row >= range.top && row <= range.bottom && col >= range.left && col <= range.right) return `${addr(row, col)}은(는) 배열 수식(${cell.fref}) 범위라 고칠 수 없어요.`;
  }
  return null;
};
const rangeOfRef = (text) => {
  const match = /^\$?([A-Z]+)\$?(\d+)$/i.exec(text);
  const col = [...match[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  return { top: Number(match[2]) - 1, left: col };
};
const rangeEnd = (text) => {
  const { top, left } = rangeOfRef(text);
  return { bottom: top, right: left };
};

const hasArrayFormulas = (sheet) => [...sheet.cells.values()].some((cell) => cell.fk === "array");

/** 칸에 공유 수식 첫 칸이 있으면 그 묶음을 먼저 푼다 (첫 칸을 바꾸면 나머지 칸의 수식을 잃는다) */
const releaseShared = (wb, sheet, row, col) => {
  const cell = sheet.cells.get(cellKey(row, col));
  if (cell?.fk === "shared" && cell.fref) wb.expandShared(sheet, cell.fsi);
};

/** 칸 하나에 넣을 수 있는 글자 수 (엑셀 한도. 넘는 글이 든 파일은 엑셀이 열지 못한다) */
export const MAX_CELL_TEXT = 32767;

const checkTextLength = (value, row, col) => {
  if (typeof value === "string" && value.length > MAX_CELL_TEXT) {
    throw new OpError(`${addr(row, col)}: 한 칸에는 ${MAX_CELL_TEXT.toLocaleString()}자까지 넣을 수 있어요 (${value.length.toLocaleString()}자). 나눠서 넣어 주세요.`);
  }
};

/** 칸 하나에 값을 넣는다 (모양은 지킨다). value가 null이면 값만 지운다 */
const putValue = (wb, sheet, row, col, value, { s } = {}) => {
  checkTextLength(value, row, col);
  releaseShared(wb, sheet, row, col);
  const style = s ?? styleFor(sheet, row, col);
  if ((value === null || value === "") && !style) {
    wb.putCell(sheet, row, col, null);
    return;
  }
  wb.putCell(sheet, row, col, makeCell(row, col, { s: style, v: value === "" ? null : value }));
};

const putFormula = (wb, sheet, row, col, formula, { s } = {}) => {
  releaseShared(wb, sheet, row, col);
  wb.putCell(sheet, row, col, makeCell(row, col, { s: s ?? styleFor(sheet, row, col), f: formula, v: null, cached: null, user: true }));
};

/** 날짜·백분율 같은 형식이 필요하면 모양 번호를 바꿔 돌려준다 (일반 형식일 때만) */
const withFormat = (wb, s, code, { replaceNumber = false } = {}) => {
  const look = wb.styles.look(s);
  const kind = formatKind(look.numFmt);
  // 사람이 날짜·백분율을 쳤으면 숫자·통화 서식 칸도 그 서식으로 바꾼다 (안 그러면 46,375나 0.50으로 보인다)
  if (kind !== "general" && !(replaceNumber && (kind === "number" || kind === "currency"))) return s;
  return wb.stylesForEdit().derive(s, { numFmt: code });
};

// ── 사람이 칸에 친 글 ─────────────────────────────────────────────────

/**
 * 사람이 친 글을 엑셀처럼 해석한다. 다만 데이터가 망가지는 자동 변환은 하지 않는다:
 * 앞자리 0("010…", "00123")과 16자리 넘는 숫자는 글자로 두고, 1-2 같은 것을 날짜로 바꾸지 않는다(YYYY-MM-DD 꼴만 날짜).
 * @returns {{ formula?: string, value?: any, format?: string }}
 */
export const parseInput = (text, { textFormat = false, date1904 = false, percentFormat = false } = {}) => {
  const raw = String(text ?? "");
  if (textFormat) return { value: raw };
  const trimmed = raw.trim();
  if (!trimmed) return { value: null };
  if (raw.startsWith("'")) return { value: raw.slice(1) };
  if (trimmed.startsWith("=") && trimmed.length > 1) return { formula: trimmed.slice(1) };
  if (/^(true|false)$/i.test(trimmed)) return { value: trimmed.toUpperCase() === "TRUE" };
  const percent = /^([+-]?[\d,]*\.?\d+)\s*%$/.exec(trimmed);
  if (percent && looksNumeric(percent[1])) return { value: Number(percent[1].replace(/,/g, "")) / 100, format: "0%" };
  const won = /^₩\s*([+-]?[\d,]*\.?\d+)$/.exec(trimmed);
  if (won && looksNumeric(won[1])) return { value: Number(won[1].replace(/,/g, "")), format: NUMBER_FORMATS.currency };
  if (looksNumeric(trimmed)) {
    const digits = trimmed.replace(/[^\d]/g, "");
    if (/^[+-]?0\d/.test(trimmed) || digits.length > 15) return { value: raw };
    const number = Number(trimmed.replace(/,/g, ""));
    if (!Number.isFinite(number)) return { value: raw };
    // 백분율 서식 칸: 엑셀의 '자동 백분율 입력'처럼 5는 5%, 0.1은 10%로 읽는다
    if (percentFormat) return { value: Math.abs(number) >= 1 ? number / 100 : number };
    return trimmed.includes(",") ? { value: number, format: "#,##0" } : { value: number };
  }
  if (/^[+-]?\d+(\.\d+)?[eE][+-]?\d+$/.test(trimmed)) {
    const number = Number(trimmed);
    // 1e400처럼 너무 큰 수는 글자로 둔다 (Infinity가 되어 CSV에서 빈 칸이 되지 않게)
    if (!Number.isFinite(number)) return { value: raw };
    return { value: percentFormat && Math.abs(number) >= 1 ? number / 100 : number };
  }
  const serial = parseDateText(trimmed, date1904);
  if (serial !== null) {
    const hasDate = /\d{4}/.test(trimmed);
    const hasTime = /:/.test(trimmed);
    return { value: serial, format: hasDate && hasTime ? NUMBER_FORMATS.datetime : hasDate ? NUMBER_FORMATS.date : NUMBER_FORMATS.time };
  }
  return { value: raw };
};

/** 사람이 칸 하나에 글을 쳤다 */
export const setCellInput = (wb, sheet, row, col, text) => {
  const reason = blockedReason(sheet, row, col);
  if (reason) throw new OpError(reason);
  let s = styleFor(sheet, row, col);
  const kind = formatKind(wb.styles.look(s).numFmt);
  const textFormat = kind === "text";
  const parsed = parseInput(text, { textFormat, date1904: wb.date1904, percentFormat: kind === "percent" });
  if (parsed.formula !== undefined) {
    try {
      parseFormula(parsed.formula);
    } catch (error) {
      throw new OpError(`수식을 읽을 수 없어요: ${error.message}`);
    }
    putFormula(wb, sheet, row, col, parsed.formula, { s });
    return;
  }
  if (parsed.format) s = withFormat(wb, s, parsed.format, { replaceNumber: ["date", "time", "datetime", "percent"].includes(formatKind(parsed.format)) });
  putValue(wb, sheet, row, col, parsed.value, { s });
};

// ── 값 쓰기 (AI·붙여넣기) ─────────────────────────────────────────────

const toValue = (item, wb) => {
  if (item === null || item === undefined) return { value: null };
  if (typeof item === "number") {
    if (!Number.isFinite(item)) throw new OpError("숫자가 아닌 값(NaN·Infinity)은 넣을 수 없어요.");
    return { value: item };
  }
  if (typeof item === "boolean") return { value: item };
  if (typeof item === "string") return { value: item };
  if (typeof item === "object" && item.date !== undefined) {
    const serial = parseDateText(String(item.date), wb.date1904);
    if (serial === null) throw new OpError(`날짜로 읽을 수 없어요: ${item.date} (2026-10-09 또는 2026-10-09 14:30 꼴로 주세요)`);
    const text = String(item.date);
    return { value: serial, format: /:/.test(text) && /\d{4}/.test(text) ? NUMBER_FORMATS.datetime : /\d{4}/.test(text) ? NUMBER_FORMATS.date : NUMBER_FORMATS.time };
  }
  throw new OpError(`넣을 수 없는 값이에요: ${JSON.stringify(item)} (숫자·글자·true/false·null·{ "date": "2026-10-09" })`);
};

/**
 * 값 여러 개를 top·left부터 채운다.
 * @param {Array<Array<any>>} values 행마다 배열
 * @returns {{ count, numbers, texts, cleared, numberLikeTexts: string[], formulaOverwritten: string[] }}
 */
export const writeValues = (wb, sheet, top, left, values, { overwriteFormulas = false } = {}) => {
  if (!Array.isArray(values) || !values.length || !values.every(Array.isArray)) throw new OpError("values는 [[...], [...]] 처럼 행마다 배열이어야 해요.");
  const total = values.reduce((sum, row) => sum + row.length, 0);
  if (total > MAX_CELLS_PER_EDIT) throw new OpError(`한 번에 ${MAX_CELLS_PER_EDIT.toLocaleString()}칸까지 쓸 수 있어요 (${total.toLocaleString()}칸). 나눠서 써 주세요.`);
  const formulas = [];
  for (let r = 0; r < values.length; r += 1) {
    for (let c = 0; c < values[r].length; c += 1) {
      const row = top + r;
      const col = left + c;
      const reason = blockedReason(sheet, row, col);
      if (reason) throw new OpError(reason);
      if (sheet.cells.get(cellKey(row, col))?.f !== null && sheet.cells.get(cellKey(row, col))?.f !== undefined) formulas.push(addr(row, col));
    }
  }
  if (formulas.length && !overwriteFormulas) {
    throw new OpError(
      `수식이 든 칸 ${formulas.length}개(${formulas.slice(0, 8).join(", ")}${formulas.length > 8 ? " …" : ""})를 값으로 덮어쓰게 돼요. ` +
        "수식을 지키려면 범위를 바꾸고, 정말 덮어쓰려면 overwrite_formulas: true를 주세요."
    );
  }
  const result = { count: 0, numbers: 0, texts: 0, cleared: 0, numberLikeTexts: [], formulaOverwritten: formulas };
  for (let r = 0; r < values.length; r += 1) {
    for (let c = 0; c < values[r].length; c += 1) {
      const row = top + r;
      const col = left + c;
      const { value, format } = toValue(values[r][c], wb);
      let s = styleFor(sheet, row, col);
      if (format) s = withFormat(wb, s, format);
      putValue(wb, sheet, row, col, value, { s });
      result.count += 1;
      if (value === null) result.cleared += 1;
      else if (typeof value === "number") result.numbers += 1;
      else if (typeof value === "string") {
        result.texts += 1;
        if (looksNumeric(value) && result.numberLikeTexts.length < 50) result.numberLikeTexts.push(addr(row, col));
      }
    }
  }
  return result;
};

// ── 수식 쓰기 ─────────────────────────────────────────────────────────

/**
 * 수식을 쓴다. AI가 쓴 수식은 바깥과 통하는 함수·외부 참조를 막는다(checkFormulaSafety).
 * @param {Array<{ row, col, formula }>} items formula는 '='로 시작해도 되고 아니어도 된다
 * @returns {{ count, missing: string[] }} missing: 이 앱이 계산하지 못하는 함수
 */
export const writeFormulas = (wb, sheet, items, { checkSafety = true } = {}) => {
  if (items.length > MAX_CELLS_PER_EDIT) throw new OpError(`한 번에 ${MAX_CELLS_PER_EDIT.toLocaleString()}칸까지 쓸 수 있어요.`);
  const prepared = items.map(({ row, col, formula }) => {
    const text = String(formula ?? "").trim().replace(/^=/, "");
    if (!text) throw new OpError(`${addr(row, col)}: 수식이 비었어요.`);
    const reason = blockedReason(sheet, row, col);
    if (reason) throw new OpError(reason);
    if (checkSafety) {
      const safety = checkFormulaSafety(text);
      if (!safety.ok) throw new OpError(`${addr(row, col)}의 수식을 쓰지 않았어요: ${safety.reasons.join(" ")}`);
    }
    try {
      parseFormula(text);
    } catch (error) {
      throw new OpError(`${addr(row, col)}의 수식을 읽을 수 없어요 (=${text}): ${error.message}`);
    }
    return { row, col, text };
  });
  const missing = new Set();
  for (const { row, col, text } of prepared) {
    putFormula(wb, sheet, row, col, text);
    analyzeFormula(text).missing.forEach((name) => missing.add(name));
  }
  return { count: prepared.length, missing: [...missing] };
};

/** 범위의 왼쪽 위 칸 기준 수식을 범위 전체에 채운다 (상대 참조는 칸마다 옮긴다) */
export const fillFormula = (wb, sheet, range, formula, options) => {
  const text = String(formula ?? "").trim().replace(/^=/, "");
  const items = [];
  for (let row = range.top; row <= range.bottom; row += 1) {
    for (let col = range.left; col <= range.right; col += 1) items.push({ row, col, formula: translateFormula(text, row - range.top, col - range.left) });
  }
  return writeFormulas(wb, sheet, items, options);
};

// ── 붙여넣기·채우기 (화면) ─────────────────────────────────────────────

/**
 * 이 앱에서 복사한 칸을 붙여 넣는다. 수식의 상대 참조는 옮긴 만큼 고친다.
 * @param {Array<Array<null | { v, f, s }>>} grid 복사한 칸 (null은 빈 칸)
 * @param {{ row, col, rows?, sheet? }} origin 복사한 곳의 왼쪽 위 (수식 옮기기에 쓴다). rows: 줄마다 원래 행 (거른 행을 건너뛰고 복사했을 때), sheet: 복사한 시트 이름
 * @param {boolean} sameBook 같은 통합 문서면 모양 번호를 그대로 쓴다
 * @param {"all"|"values"|"formats"} mode values: 값만(수식은 계산한 값으로, 붙일 곳의 모양은 둔다), formats: 모양만
 * @param {boolean} transpose 행과 열을 바꿔 붙인다
 */
export const pasteCells = (wb, sheet, top, left, grid, { origin = { row: top, col: left }, sameBook = true, mode = "all", transpose = false } = {}) => {
  if (mode === "formats" && !sameBook) throw new OpError("다른 파일에서 복사한 모양은 붙일 수 없어요. 값만 붙여 넣어 주세요.");
  // 복사한 범위(원래 자리): 행열 바꿈에서 범위 안을 가리키는 참조는 $가 있어도 바꾼 자리로 옮긴다 (엑셀과 같다)
  const sourceRows = Array.isArray(origin.rows) && origin.rows.length ? origin.rows : null;
  const sourceArea = {
    top: origin.row,
    left: origin.col,
    bottom: sourceRows ? Math.max(...sourceRows) : origin.row + grid.length - 1,
    right: origin.col + Math.max(1, ...grid.map((line) => line.length)) - 1,
  };
  let count = 0;
  grid.forEach((line, r) => {
    line.forEach((item, c) => {
      const row = top + (transpose ? c : r);
      const col = left + (transpose ? r : c);
      // 모양만 붙이기는 값을 쓰지 않으므로 병합 가운데·배열 수식 칸도 된다
      if (mode !== "formats") {
        const reason = blockedReason(sheet, row, col);
        if (reason) throw new OpError(reason);
      }
      count += 1;
      // 복사할 때 오류 값(#DIV/0! 등)은 e 표시와 함께 글로 담았다 → 오류 값으로 되돌린다
      const value = item ? (item.e && typeof item.v === "string" ? new FormulaError(item.v) : item.v) : null;
      if (mode === "formats") {
        const s = item ? item.s : 0;
        const cell = sheet.cells.get(cellKey(row, col));
        if (cell) {
          if (cell.s !== s) wb.putCell(sheet, row, col, { ...cell, s, changed: true });
        } else if (s) wb.putCell(sheet, row, col, makeCell(row, col, { s }));
        return;
      }
      if (mode === "values") {
        // 수식은 계산한 값으로 (복사할 때 담은 값 v)
        putValue(wb, sheet, row, col, value, { s: styleFor(sheet, row, col) });
        return;
      }
      const s = sameBook && item ? item.s : styleFor(sheet, row, col);
      const sourceRow = Array.isArray(origin.rows) && Number.isInteger(origin.rows[r]) ? origin.rows[r] : origin.row + r;
      const sourceCol = origin.col + c;
      // 행열 바꿈이면 상대 참조의 행·열 거리를 서로 바꾼다 (엑셀과 같다)
      if (item?.f !== null && item?.f !== undefined) putFormula(wb, sheet, row, col, transpose ? transposeFormula(item.f, sourceRow, sourceCol, row, col, { area: sourceArea, sheet: origin.sheet ?? null }) : translateFormula(item.f, row - sourceRow, col - sourceCol), { s });
      else putValue(wb, sheet, row, col, value, { s });
    });
  });
  return { count };
};

/** 모양 번호 묶음(styles[행][열])을 range에 되풀이해 입힌다 (모양 복사). 값은 건드리지 않는다 */
export const applyFormats = (wb, sheet, range, styles) => {
  const height = styles.length;
  const width = Math.max(1, ...styles.map((line) => line.length));
  if ((range.bottom - range.top + 1) * (range.right - range.left + 1) > MAX_CELLS_PER_EDIT * 5) throw new OpError("범위가 너무 넓어요. 쓰는 곳만 골라 주세요.");
  let count = 0;
  for (let row = range.top; row <= range.bottom; row += 1) {
    for (let col = range.left; col <= range.right; col += 1) {
      const s = styles[(row - range.top) % height]?.[(col - range.left) % width] ?? 0;
      const cell = sheet.cells.get(cellKey(row, col));
      if (cell) {
        if (cell.s !== s) wb.putCell(sheet, row, col, { ...cell, s, changed: true });
      } else if (s) wb.putCell(sheet, row, col, makeCell(row, col, { s }));
      count += 1;
    }
  }
  return { count };
};

/**
 * 고른 칸 모두에 같은 글을 넣는다 (Ctrl+Enter). 수식은 친 칸(anchor, 보통 활성 칸) 기준이라 상대 참조를 칸마다 그만큼 옮긴다.
 * 병합 칸 가운데와 skipRows(자동 필터로 거른 행)는 건너뛴다.
 */
export const fillInput = (wb, sheet, range, text, { skipRows = null, anchor = { row: range.top, col: range.left } } = {}) => {
  if ((range.bottom - range.top + 1) * (range.right - range.left + 1) > MAX_CELLS_PER_EDIT) throw new OpError(`한 번에 ${MAX_CELLS_PER_EDIT.toLocaleString()}칸까지 넣을 수 있어요.`);
  const parsed = parseInput(text);
  let count = 0;
  for (let row = range.top; row <= range.bottom; row += 1) {
    if (skipRows?.has(row)) continue;
    for (let col = range.left; col <= range.right; col += 1) {
      const merge = sheet.mergeAt(row, col);
      if (merge && (merge.top !== row || merge.left !== col)) continue;
      const input = parsed.formula !== undefined ? `=${translateFormula(parsed.formula, row - anchor.row, col - anchor.col)}` : text;
      setCellInput(wb, sheet, row, col, input);
      count += 1;
    }
  }
  return { count };
};

/**
 * 자동 합계(Alt+=)가 더할 범위: 바로 위로 이어지는 숫자 칸, 없으면 바로 왼쪽으로 이어지는 숫자 칸. 없으면 null
 */
export const autoSumRange = (sheet, row, col) => {
  const isNumber = (r, c) => r >= 0 && c >= 0 && typeof sheet.value(r, c) === "number";
  // 바로 옆이 숫자일 때만 그 방향으로, 숫자가 끊기는 곳(머리글·빈 칸)까지
  const scan = (dr, dc) => {
    if (!isNumber(row + dr, col + dc)) return null;
    let r = row + dr;
    let c = col + dc;
    while (isNumber(r + dr, c + dc)) {
      r += dr;
      c += dc;
    }
    return { top: Math.min(r, row + dr), left: Math.min(c, col + dc), bottom: Math.max(r, row + dr), right: Math.max(c, col + dc) };
  };
  return scan(-1, 0) || scan(0, -1);
};

/**
 * 범위를 고르고 자동 합계(Alt+=)를 누르면 합계를 넣을 자리. 여러 행이면 열마다 아래로, 한 행이면 오른쪽으로.
 * 고른 범위의 마지막 줄(칸)이 비었으면 그 자리에 앞쪽 합계를, 아니면 바로 다음 칸에 넣는다.
 * 넣을 칸에 이미 내용이 있으면 덮어쓰지 않고 skipped에 담는다.
 * @returns {{ items: Array<{ row, col, formula }>, skipped: string[] }}
 */
export const autoSumTargets = (sheet, range) => {
  const empty = (row, col) => {
    const cell = sheet.cells.get(cellKey(row, col));
    return !cell || (cell.f === null && (cell.v === null || cell.v === ""));
  };
  const vertical = range.bottom > range.top;
  const items = [];
  const skipped = [];
  const lines = vertical ? [range.left, range.right] : [range.top, range.bottom];
  for (let line = lines[0]; line <= lines[1]; line += 1) {
    const start = vertical ? range.top : range.left;
    const end = vertical ? range.bottom : range.right;
    const at = (k) => (vertical ? { row: k, col: line } : { row: line, col: k });
    const lastEmpty = end > start && empty(at(end).row, at(end).col);
    const target = at(lastEmpty ? end : end + 1);
    const source = vertical
      ? { top: start, left: line, bottom: lastEmpty ? end - 1 : end, right: line }
      : { top: line, left: start, bottom: line, right: lastEmpty ? end - 1 : end };
    if (target.row >= MAX_ROWS || target.col >= MAX_COLS || !empty(target.row, target.col) || sheet.mergeAt(target.row, target.col)) {
      skipped.push(addr(target.row, target.col));
      continue;
    }
    items.push({ row: target.row, col: target.col, formula: `SUM(${rangeToA1(source)})` });
  }
  return { items, skipped };
};

/**
 * 범위에 머리글 줄이 있는지 짐작한다 (엑셀의 정렬처럼). 첫 줄에 숫자가 없고,
 * (1) 첫 줄이 글자인 열 가운데 바로 아래가 숫자·논리값인 열이 있거나
 * (2) 둘째·셋째 줄은 모양이 같은데 첫 줄만 다르면(굵게·채우기 등) 머리글로 본다.
 * 줄무늬 표(한 줄 걸러 색)나 첫 줄의 빈 칸 아래 숫자는 근거로 쓰지 않는다. 짐작은 틀릴 수 있으니 화면은 알리고 되돌리게 한다.
 */
export const guessHeader = (wb, sheet, range) => {
  if (range.bottom <= range.top) return false;
  let texts = 0;
  for (let col = range.left; col <= range.right; col += 1) {
    const value = sheet.value(range.top, col);
    if (value === null || value === undefined || value === "") continue;
    if (typeof value !== "string") return false;
    texts += 1;
  }
  if (!texts) return false;
  for (let col = range.left; col <= range.right; col += 1) {
    const head = sheet.value(range.top, col);
    if (typeof head !== "string" || head === "") continue;
    const below = sheet.value(range.top + 1, col);
    if (typeof below === "number" || typeof below === "boolean") return true;
  }
  if (range.bottom - range.top < 2) return false;
  const looks = (row) => {
    const items = [];
    for (let col = range.left; col <= range.right; col += 1) {
      const look = wb.styles.look(styleFor(sheet, row, col));
      items.push(`${!!look.font.bold}|${look.fill || ""}|${!!look.font.italic}`);
    }
    return items.join(",");
  };
  const second = looks(range.top + 1);
  return second === looks(range.top + 2) && looks(range.top) !== second;
};

/** 다른 프로그램에서 복사한 글(탭으로 나눈 표)을 붙여 넣는다. 사람이 친 것처럼 해석하되 바깥과 통하는 수식은 글자로 둔다 */
export const pasteText = (wb, sheet, top, left, rows, { formulas = true } = {}) => {
  if (rows.reduce((sum, line) => sum + line.length, 0) > MAX_CELLS_PER_EDIT * 5) throw new OpError("붙여 넣을 칸이 너무 많아요.");
  let count = 0;
  rows.forEach((line, r) => {
    line.forEach((text, c) => {
      const row = top + r;
      const col = left + c;
      const reason = blockedReason(sheet, row, col);
      if (reason) throw new OpError(reason);
      let s = styleFor(sheet, row, col);
      const kind = formatKind(wb.styles.look(s).numFmt);
      const parsed = parseInput(text, { textFormat: kind === "text", date1904: wb.date1904, percentFormat: kind === "percent" });
      if (parsed.formula !== undefined) {
        // 값만 붙여넣기(formulas: false)는 "=…" 글도 글자로
        if (formulas && checkFormulaSafety(parsed.formula).ok) putFormula(wb, sheet, row, col, parsed.formula, { s });
        else putValue(wb, sheet, row, col, text, { s });
      } else {
        if (parsed.format) s = withFormat(wb, s, parsed.format, { replaceNumber: ["date", "time", "datetime", "percent"].includes(formatKind(parsed.format)) });
        putValue(wb, sheet, row, col, parsed.value, { s });
      }
      count += 1;
    });
  });
  return { count };
};

/**
 * 범위의 첫 행(down) 또는 첫 열(right)을 나머지에 채운다 (Ctrl+D, Ctrl+R). 수식은 칸마다 옮긴다.
 * @param {{ skipRows?: Set<number> }} options skipRows: 건너뛸 행 (자동 필터로 거른 행 — 엑셀처럼 보이는 행에만 채운다)
 */
export const fillRange = (wb, sheet, range, direction = "down", { skipRows = null } = {}) => {
  let count = 0;
  if (direction === "down") {
    let top = range.top;
    while (skipRows?.has(top) && top < range.bottom) top += 1;
    const source = [];
    for (let col = range.left; col <= range.right; col += 1) source.push(sheet.cells.get(cellKey(top, col)) || null);
    for (let row = top + 1; row <= range.bottom; row += 1) {
      if (skipRows?.has(row)) continue;
      count += pasteCells(wb, sheet, row, range.left, [source], { origin: { row: top, col: range.left } }).count;
    }
    return { count };
  }
  for (let row = range.top; row <= range.bottom; row += 1) {
    if (skipRows?.has(row)) continue;
    const source = sheet.cells.get(cellKey(row, range.left)) || null;
    for (let col = range.left + 1; col <= range.right; col += 1) count += pasteCells(wb, sheet, row, col, [[source]], { origin: { row, col: range.left } }).count;
  }
  return { count };
};

/**
 * 끌어서 채우기 (채우기 핸들). source를 target까지 늘리거나(아래·위·오른쪽·왼쪽) 줄인다(줄이면 빠진 칸의 값을 지운다).
 * 늘어나는 숫자·날짜·글 끝 숫자·요일 같은 목록은 이어 가고, 그 밖의 값과 수식은 되풀이해 복사한다 (fill.js).
 * @param {{ alternate?: boolean }} options alternate: Ctrl을 누르고 끈 경우 (숫자 하나는 1씩 늘리고, 나머지는 그대로 복사)
 */
export const autoFill = (wb, sheet, source, target, { alternate = false, skipRows = null } = {}) => {
  const same = (a, b) => a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;
  if (same(source, target)) return { count: 0 };
  const vertical = target.left === source.left && target.right === source.right;
  const horizontal = target.top === source.top && target.bottom === source.bottom;
  if (!vertical && !horizontal) throw new OpError("채우기는 아래·위·오른쪽·왼쪽 한쪽으로만 끌어 주세요.");
  const inside = target.top >= source.top && target.bottom <= source.bottom && target.left >= source.left && target.right <= source.right;
  if (inside) {
    // 안으로 끌면 빠진 칸의 값을 지운다 (엑셀과 같다)
    const parts = vertical ? [{ ...source, top: target.bottom + 1 }] : [{ ...source, left: target.right + 1 }];
    let count = 0;
    for (const part of parts) if (part.top <= part.bottom && part.left <= part.right) count += clearRange(wb, sheet, part, "values").count;
    return { count, cleared: true };
  }
  const cells = (target.bottom - target.top + 1) * (target.right - target.left + 1);
  if (cells > MAX_CELLS_PER_EDIT * 5) throw new OpError("한 번에 채울 칸이 너무 많아요. 범위를 나눠 채워 주세요.");
  if (sheet.meta.merges.some((m) => !(m.bottom < target.top || m.top > target.bottom || m.right < target.left || m.left > target.right))) {
    throw new OpError("병합된 칸이 있는 곳은 끌어서 채울 수 없어요. 병합을 풀고 다시 해 주세요.");
  }
  const careful = hasArrayFormulas(sheet);
  const lines = vertical ? source.right - source.left + 1 : source.bottom - source.top + 1;
  const length = vertical ? source.bottom - source.top + 1 : source.right - source.left + 1;
  const from = vertical ? target.top - source.top : target.left - source.left;
  const to = vertical ? target.bottom - source.top : target.right - source.left;
  let count = 0;
  for (let line = 0; line < lines; line += 1) {
    const at = (k) => (vertical ? { row: source.top + k, col: source.left + line } : { row: source.top + line, col: source.left + k });
    // 자동 필터로 거른 행은 채우지 않는다 (Ctrl+D와 같다)
    if (!vertical && skipRows?.has(source.top + line)) continue;
    const items = [];
    for (let k = 0; k < length; k += 1) {
      const { row, col } = at(k);
      const cell = sheet.cells.get(cellKey(row, col)) || null;
      const value = sheet.value(row, col);
      const kind = cell ? formatKind(wb.styles.look(cell.s).numFmt) : "";
      items.push({ cell, row, col, value: value instanceof FormulaError ? null : value, formula: cell?.f ?? null, isDate: kind === "date" || kind === "datetime", isTime: kind === "time" });
    }
    const single = length === 1 && typeof items[0].value === "number" && !items[0].isDate && !items[0].isTime && items[0].formula === null;
    const series = fillSeries(items, { mode: alternate ? (single ? "series" : "copy") : "auto", date1904: wb.date1904 });
    // 채울 자리와 차례 번호(k). 거른 행은 건너뛰고 차례를 이어 간다
    const targets = [];
    let forward = length;
    for (let k = length; k <= to; k += 1) if (!(vertical && skipRows?.has(at(k).row))) targets.push([k, forward++]);
    let backward = -1;
    for (let k = -1; k >= from; k -= 1) if (!(vertical && skipRows?.has(at(k).row))) targets.push([k, backward--]);
    for (const [place, k] of targets) {
      const { row, col } = at(place);
      if (careful) {
        const reason = blockedReason(sheet, row, col);
        if (reason) throw new OpError(reason);
      }
      const origin = items[((k % length) + length) % length];
      const s = origin.cell?.s ?? 0;
      if (series.kind === "copy") {
        if (origin.formula !== null) putFormula(wb, sheet, row, col, translateFormula(origin.formula, row - origin.row, col - origin.col), { s });
        else if (origin.cell && origin.cell.v instanceof FormulaError) putValue(wb, sheet, row, col, origin.cell.v, { s });
        else putValue(wb, sheet, row, col, origin.cell ? origin.cell.v : null, { s });
      } else putValue(wb, sheet, row, col, series.valueAt(k), { s });
      count += 1;
    }
  }
  return { count };
};

// ── 지우기 ────────────────────────────────────────────────────────────

/**
 * @param {"values"|"formats"|"all"} what values: 값·수식만(모양은 둔다), formats: 모양만, all: 둘 다
 */
export const clearRange = (wb, sheet, range, what = "values") => {
  let count = 0;
  for (const cell of [...sheet.cells.values()]) {
    if (cell.row < range.top || cell.row > range.bottom || cell.col < range.left || cell.col > range.right) continue;
    const reason = cell.fk === "array" ? blockedReason(sheet, cell.row, cell.col) : null;
    if (reason && what !== "formats") throw new OpError(reason);
    releaseShared(wb, sheet, cell.row, cell.col);
    const current = sheet.cells.get(cellKey(cell.row, cell.col));
    if (what === "formats") {
      if (current.s) wb.putCell(sheet, cell.row, cell.col, { ...current, s: 0, changed: true });
    } else if (what === "all" || !current.s) wb.putCell(sheet, cell.row, cell.col, null);
    else wb.putCell(sheet, cell.row, cell.col, makeCell(cell.row, cell.col, { s: current.s }));
    count += 1;
  }
  return { count };
};

// ── 모양 ──────────────────────────────────────────────────────────────

/**
 * 범위 모양 바꾸기.
 * @param {{ bold?, italic?, underline?, strike?, size?, color?, font?, fill?, numFmt?, horizontal?, vertical?, wrap?, indent?, border?: "all"|"outline"|"none"|"bottom"|"top"|"inner", borderColor?, borderStyle? }} change
 * @param {{ frame? }} options frame: 바깥 테두리를 그릴 틀 (걸러진 범위를 조각마다 칠할 때 조각마다 테두리가 생기지 않게)
 */
export const formatRange = (wb, sheet, range, change, { frame = range } = {}) => {
  const styles = wb.stylesForEdit();
  const { border, borderColor, borderStyle, ...rest } = change;
  if (rest.numFmt && NUMBER_FORMATS[rest.numFmt]) rest.numFmt = NUMBER_FORMATS[rest.numFmt];
  const cells = (range.bottom - range.top + 1) * (range.right - range.left + 1);
  if (cells > MAX_CELLS_PER_EDIT * 5) throw new OpError("범위가 너무 넓어요. 쓰는 곳만 골라 주세요.");
  const line = { style: borderStyle || "thin", color: borderColor || "#000000" };
  const sidesFor = (row, col) => {
    if (!border) return null;
    if (border === "none") return { left: null, right: null, top: null, bottom: null };
    if (border === "all") return { left: line, right: line, top: line, bottom: line };
    const sides = {};
    if (border === "outline" || border === "top") if (row === frame.top) sides.top = line;
    if (border === "outline" || border === "bottom") if (row === frame.bottom) sides.bottom = line;
    if (border === "outline") {
      if (col === frame.left) sides.left = line;
      if (col === frame.right) sides.right = line;
    }
    if (border === "inner") {
      if (row > frame.top) sides.top = line;
      if (col > frame.left) sides.left = line;
    }
    return Object.keys(sides).length ? sides : null;
  };
  const cache = new Map();
  let count = 0;
  for (let row = range.top; row <= range.bottom; row += 1) {
    for (let col = range.left; col <= range.right; col += 1) {
      const base = styleFor(sheet, row, col);
      const sides = sidesFor(row, col);
      if (!Object.keys(rest).length && !sides) continue;
      const cacheKey = `${base}|${sides ? BORDER_SIDES.map((side) => (side in sides ? (sides[side] ? "1" : "0") : "-")).join("") : ""}`;
      let s = cache.get(cacheKey);
      if (s === undefined) {
        s = styles.derive(base, { ...rest, ...(sides ? { border: sides } : {}) });
        cache.set(cacheKey, s);
      }
      const cell = sheet.cells.get(cellKey(row, col));
      if (cell) {
        if (cell.s !== s) wb.putCell(sheet, row, col, { ...cell, s, changed: true });
      } else wb.putCell(sheet, row, col, makeCell(row, col, { s }));
      count += 1;
    }
  }
  return { count };
};

export const mergeRange = (wb, sheet, range) => {
  if (range.top === range.bottom && range.left === range.right) throw new OpError("두 칸 이상을 골라야 합칠 수 있어요.");
  // 왼쪽 위 칸만 값을 남긴다 (엑셀과 같다). 지워지는 값이 있으면 알린다
  const lost = [];
  for (const cell of sheet.cells.values()) {
    if (cell.row < range.top || cell.row > range.bottom || cell.col < range.left || cell.col > range.right) continue;
    if (cell.row === range.top && cell.col === range.left) continue;
    if (cell.f !== null || (cell.v !== null && cell.v !== "")) lost.push(addr(cell.row, cell.col));
  }
  for (const cell of [...sheet.cells.values()]) {
    if (cell.row < range.top || cell.row > range.bottom || cell.col < range.left || cell.col > range.right) continue;
    if (cell.row === range.top && cell.col === range.left) continue;
    if (cell.f !== null || (cell.v !== null && cell.v !== "")) putValue(wb, sheet, cell.row, cell.col, null);
  }
  wb.updateMeta(sheet, (meta) => {
    // 겹치는 병합은 새 병합에 녹인다
    meta.merges = meta.merges.filter((m) => m.bottom < range.top || m.top > range.bottom || m.right < range.left || m.left > range.right);
    meta.merges.push({ ...range });
  });
  return { lost };
};

export const unmergeRange = (wb, sheet, range) => {
  const before = sheet.meta.merges.length;
  wb.updateMeta(sheet, (meta) => {
    meta.merges = meta.merges.filter((m) => m.bottom < range.top || m.top > range.bottom || m.right < range.left || m.left > range.right);
  });
  return { count: before - sheet.meta.merges.length };
};

/** 열 너비(글자 수). width가 null이면 기본 너비로 */
export const setColumnWidth = (wb, sheet, fromCol, toCol, width) => {
  wb.updateMeta(sheet, (meta) => {
    const next = [];
    for (const item of meta.cols) {
      // 겹치는 열 정의는 잘라 낸다
      if (item.max < fromCol + 1 || item.min > toCol + 1) {
        next.push(item);
        continue;
      }
      if (item.min < fromCol + 1) next.push({ ...item, max: fromCol, attrs: { ...item.attrs } });
      if (item.max > toCol + 1) next.push({ ...item, min: toCol + 2, attrs: { ...item.attrs } });
    }
    if (width !== null && width !== undefined) {
      const base = meta.cols.find((item) => item.min <= fromCol + 1 && item.max >= fromCol + 1);
      const attrs = { ...(base?.attrs || {}), width: String(Math.max(0, Math.min(255, Math.round(width * 100) / 100))), customWidth: "1" };
      delete attrs.hidden;
      delete attrs.bestFit;
      next.push({ min: fromCol + 1, max: toCol + 1, width: Number(attrs.width), hidden: false, attrs });
    }
    meta.cols = next.sort((a, b) => a.min - b.min);
  });
};

/** 행 높이(pt). height가 null이면 기본 높이로 */
export const setRowHeight = (wb, sheet, fromRow, toRow, height) => {
  wb.updateMeta(sheet, (meta) => {
    for (let row = fromRow; row <= toRow; row += 1) {
      const attrs = { ...(meta.rows.get(row)?.attrs || {}) };
      if (height === null || height === undefined) {
        delete attrs.ht;
        delete attrs.customHeight;
      } else {
        attrs.ht = String(Math.max(0, Math.min(409, Math.round(height * 4) / 4)));
        attrs.customHeight = "1";
      }
      if (Object.keys(attrs).length) meta.rows.set(row, { attrs, ht: attrs.ht !== undefined ? Number(attrs.ht) : undefined, hidden: attrs.hidden === "1" });
      else meta.rows.delete(row);
    }
  });
};

/**
 * 행 숨기기·숨김 풀기 (row hidden="1"). 높이 등 다른 속성은 그대로 둔다.
 * 숨김을 풀 때는 범위 안에서 숨어 있던 행만 본다 (범위가 시트 전체여도 빠르다).
 * @returns {{ count }} 바뀐 행 수
 */
export const setRowsHidden = (wb, sheet, fromRow, toRow, hidden) => {
  const rows = [];
  if (hidden) {
    if (toRow - fromRow + 1 > MAX_CELLS_PER_EDIT * 5) throw new OpError("한 번에 숨길 수 있는 행이 너무 많아요.");
    for (let row = fromRow; row <= toRow; row += 1) if (!sheet.rowHidden(row)) rows.push(row);
  } else {
    for (const [row, meta] of sheet.meta.rows) if (meta.hidden && row >= fromRow && row <= toRow) rows.push(row);
  }
  if (!rows.length) return { count: 0 };
  wb.updateMeta(sheet, (meta) => {
    for (const row of rows) {
      const attrs = { ...(meta.rows.get(row)?.attrs || {}) };
      if (hidden) attrs.hidden = "1";
      else delete attrs.hidden;
      if (Object.keys(attrs).length) meta.rows.set(row, { attrs, ht: attrs.ht !== undefined ? Number(attrs.ht) : undefined, hidden });
      else meta.rows.delete(row);
    }
  });
  return { count: rows.length };
};

/**
 * 열 숨기기·숨김 풀기 (col hidden="1"). 너비·모양은 그대로 둔다.
 * @returns {{ count }} 바뀐 열 수
 */
export const setColsHidden = (wb, sheet, fromCol, toCol, hidden) => {
  let count = 0;
  if (hidden) {
    for (let col = fromCol; col <= toCol; col += 1) if (!sheet.colHidden(col)) count += 1;
  } else {
    for (const item of sheet.meta.cols) if (item.hidden) count += Math.max(0, Math.min(item.max, toCol + 1) - Math.max(item.min, fromCol + 1) + 1);
  }
  if (!count) return { count: 0 };
  wb.updateMeta(sheet, (meta) => {
    const next = [];
    // 범위와 겹치는 열 정의는 범위 밖 조각과 안 조각으로 나눈다
    for (const item of meta.cols) {
      if (item.max < fromCol + 1 || item.min > toCol + 1) {
        next.push(item);
        continue;
      }
      if (item.min < fromCol + 1) next.push({ ...item, max: fromCol, attrs: { ...item.attrs } });
      if (item.max > toCol + 1) next.push({ ...item, min: toCol + 2, attrs: { ...item.attrs } });
      const inner = { ...item, min: Math.max(item.min, fromCol + 1), max: Math.min(item.max, toCol + 1), attrs: { ...item.attrs } };
      if (hidden) inner.attrs.hidden = "1";
      else delete inner.attrs.hidden;
      inner.hidden = hidden;
      // 숨기려고 더한 너비뿐이면 숨김을 풀 때 정의를 뺀다 (원래 파일처럼)
      const keys = Object.keys(inner.attrs).filter((key) => key !== "min" && key !== "max");
      if (!hidden && (!keys.length || (keys.length === 1 && keys[0] === "width" && inner.attrs.width === String(meta.defaultColWidth)))) continue;
      next.push(inner);
    }
    if (hidden) {
      // 정의가 없던 열은 새로 만든다
      for (let col = fromCol; col <= toCol; col += 1) {
        if (next.some((item) => col + 1 >= item.min && col + 1 <= item.max)) continue;
        let end = col;
        while (end + 1 <= toCol && !next.some((item) => end + 2 >= item.min && end + 2 <= item.max)) end += 1;
        next.push({ min: col + 1, max: end + 1, width: meta.defaultColWidth, hidden: true, attrs: { width: String(meta.defaultColWidth), hidden: "1" } });
        col = end;
      }
    }
    meta.cols = next.sort((a, b) => a.min - b.min);
  });
  return { count };
};

export const setFreeze = (wb, sheet, rows, cols) => {
  wb.updateMeta(sheet, (meta) => {
    meta.freeze = rows || cols ? { rows: Math.max(0, rows), cols: Math.max(0, cols) } : null;
  });
};

// ── 정렬 ──────────────────────────────────────────────────────────────

/** 엑셀 정렬 순서: 숫자 < 글자 < 논리 < 오류, 빈 칸은 오름·내림 모두 맨 뒤 */
const rank = (value) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : typeof value === "boolean" ? 2 : value instanceof FormulaError ? 3 : 4);
const collator = new Intl.Collator("ko", { sensitivity: "base", numeric: false });

/**
 * 범위의 행을 열 값으로 정렬한다. 수식의 상대 참조는 행이 옮겨진 만큼 고친다.
 * @param {Array<{ col: number, desc?: boolean }>} keys
 */
export const sortRange = (wb, sheet, range, keys, { header = false } = {}) => {
  const top = range.top + (header ? 1 : 0);
  if (top >= range.bottom) return { count: 0 };
  if (sheet.meta.merges.some((m) => !(m.bottom < top || m.top > range.bottom || m.right < range.left || m.left > range.right))) {
    throw new OpError("정렬할 범위에 병합된 칸이 있어요. 병합을 풀고 정렬해 주세요.");
  }
  if (hasArrayFormulas(sheet)) {
    for (const cell of sheet.cells.values()) if (cell.fk === "array" && cell.row >= top && cell.row <= range.bottom) throw new OpError("정렬할 범위에 배열 수식이 있어요.");
  }
  // 숨은 행(필터로 거른 것이든 손으로 숨긴 것이든)은 제자리에 두고 보이는 행끼리만 정렬한다 (엑셀과 같다).
  // 숨은 행의 내용이 드러나거나 보이던 행이 숨은 자리로 들어가 사라지지 않게
  const rows = [];
  const slots = [];
  let skipped = 0;
  for (let row = top; row <= range.bottom; row += 1) {
    if (sheet.rowHidden(row)) {
      skipped += 1;
      continue;
    }
    slots.push(row);
    const cells = [];
    for (let col = range.left; col <= range.right; col += 1) {
      releaseShared(wb, sheet, row, col);
      cells.push(sheet.cells.get(cellKey(row, col)) || null);
    }
    rows.push({ row, cells, values: keys.map((key) => sheet.value(row, key.col)) });
  }
  rows.sort((a, b) => {
    for (let i = 0; i < keys.length; i += 1) {
      const x = a.values[i];
      const y = b.values[i];
      const blankX = x === null || x === "";
      const blankY = y === null || y === "";
      if (blankX || blankY) {
        if (blankX && blankY) continue;
        return blankX ? 1 : -1;
      }
      let diff = rank(x) - rank(y);
      if (!diff) diff = typeof x === "number" ? x - y : typeof x === "string" ? collator.compare(x, y) : typeof x === "boolean" ? Number(x) - Number(y) : 0;
      if (diff) return keys[i].desc ? -diff : diff;
    }
    return a.row - b.row;
  });
  let moved = 0;
  rows.forEach((source, index) => {
    const row = slots[index];
    if (source.row !== row) moved += 1;
    source.cells.forEach((cell, i) => {
      const col = range.left + i;
      if (!cell) {
        if (sheet.cells.has(cellKey(row, col))) wb.putCell(sheet, row, col, null);
        return;
      }
      if (source.row === row) return;
      const f = cell.f !== null ? translateFormula(cell.f, row - source.row, 0) : null;
      wb.putCell(sheet, row, col, { ...cell, f, el: cell.f !== null ? null : cell.el, changed: true, moved: true, fk: cell.fk === "shared" ? null : cell.fk });
    });
  });
  return { count: rows.length, moved, skipped };
};

// ── 시트 ──────────────────────────────────────────────────────────────

const INVALID_SHEET_NAME = /[\\/?*[\]:]/;

export const checkSheetName = (wb, name, except = null) => {
  const text = String(name ?? "").trim();
  if (!text) throw new OpError("시트 이름이 비었어요.");
  if (text.length > 31) throw new OpError("시트 이름은 31자까지예요.");
  if (INVALID_SHEET_NAME.test(text)) throw new OpError("시트 이름에 \\ / ? * [ ] : 는 쓸 수 없어요.");
  if (text.startsWith("'") || text.endsWith("'")) throw new OpError("시트 이름은 ' 로 시작하거나 끝날 수 없어요.");
  if (text.toLowerCase() === "history") throw new OpError("'History'는 엑셀이 쓰는 이름이라 쓸 수 없어요.");
  const same = wb.sheet(text);
  if (same && same !== except) throw new OpError(`'${text}' 시트가 이미 있어요.`);
  return text;
};

/** 비어 있는 새 시트를 index 자리(없으면 맨 뒤)에 넣는다 */
export const addSheet = (wb, name, index = wb.sheets.length) => {
  const sheetName = checkSheetName(wb, name || nextSheetName(wb));
  const workbookXml = wb.touchPart(wb.path);
  wb.touchPart("[Content_Types].xml");
  const relsPath = `${wb.path.slice(0, wb.path.lastIndexOf("/") + 1)}_rels/${wb.path.split("/").pop()}.rels`;
  wb.touchPart(relsPath);
  let number = wb.sheets.length + 1;
  const pathOf = (n) => `${wb.path.slice(0, wb.path.lastIndexOf("/") + 1)}worksheets/sheet${n}.xml`;
  while (wb.pkg.has(pathOf(number))) number += 1;
  const path = pathOf(number);
  wb.rememberPart(path);
  const xml = parseXml(BLANK_SHEET);
  wb.pkg.setBytes(path, new TextEncoder().encode(BLANK_SHEET));
  const rId = wb.pkg.addRel(wb.path, REL.worksheet, path);
  wb.pkg.setContentType(path, CONTENT_TYPE.worksheet);
  const root = workbookXml.root;
  const sheetsEl = kid(root, "sheets");
  const sheetId = String(Math.max(0, ...kids(sheetsEl, "sheet").map((item) => Number(item.attrs.sheetId) || 0)) + 1);
  const position = Math.max(0, Math.min(index, wb.sheets.length));
  const element = { name: prefixed(root, "sheet"), attrs: { name: sheetName, sheetId, "r:id": rId }, children: [] };
  ensureRelNamespace(root);
  const sheetEls = kids(sheetsEl, "sheet");
  if (position >= sheetEls.length) sheetsEl.children.push(element);
  else sheetsEl.children.splice(sheetsEl.children.indexOf(sheetEls[position]), 0, element);
  shiftLocalNames(wb, position, 1);
  wb.rememberSheets();
  const sheet = new Sheet(wb, { name: sheetName, sheetId, rId, path, kind: "worksheet" });
  sheet.xml = xml;
  sheet.dirty = true;
  wb.sheets.splice(position, 0, sheet);
  return sheet;
};

const ensureRelNamespace = (root) => {
  if (!root.attrs["xmlns:r"]) root.attrs["xmlns:r"] = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
};

export const nextSheetName = (wb) => {
  let n = wb.sheets.length + 1;
  while (wb.sheet(`Sheet${n}`)) n += 1;
  return `Sheet${n}`;
};

/** 정의된 이름의 localSheetId를 시트를 넣거나 뺀 만큼 옮긴다 */
const shiftLocalNames = (wb, from, delta, removed = null) => {
  const root = wb.workbookXml.root;
  const names = kid(root, "definedNames");
  if (!names) return;
  names.children = names.children.filter((item) => !(typeof item === "object" && item.attrs?.localSheetId !== undefined && Number(item.attrs.localSheetId) === removed));
  for (const item of kids(names, "definedName")) {
    if (item.attrs.localSheetId === undefined) continue;
    const id = Number(item.attrs.localSheetId);
    if (id >= from) item.attrs.localSheetId = String(id + delta);
  }
  if (!kids(names, "definedName").length) root.children = root.children.filter((item) => item !== names);
};

/** 모든 수식(셀·정의된 이름·차트)의 글을 함께 고친다 */
const rewriteAllFormulas = (wb, rewrite) => {
  for (const sheet of wb.worksheets) {
    for (const cell of [...sheet.cells.values()]) {
      if (cell.f === null) continue;
      const next = rewrite(cell.f);
      if (next === cell.f) continue;
      if (cell.fk === "shared") wb.expandShared(sheet, cell.fsi);
      const current = sheet.cells.get(cellKey(cell.row, cell.col));
      wb.putCell(sheet, cell.row, cell.col, { ...current, f: next, fk: current.fk === "shared" ? null : current.fk, changed: true });
    }
  }
  // 시트 XML 안의 수식(조건부 서식·데이터 유효성·x14 확장)과 하이퍼링크의 시트 안 위치
  for (const sheet of wb.worksheets) {
    if (!sheet.xml) continue;
    const sheetRoot = sheet.xml.root;
    const updates = [];
    for (const node of sheetFormulaNodes(sheetRoot)) {
      const text = node.children.filter((child) => typeof child === "string").join("");
      const next = rewrite(text);
      if (next !== text) updates.push(() => (node.children = [next]));
    }
    for (const link of kids(kid(sheetRoot, "hyperlinks"), "hyperlink")) {
      if (!link.attrs.location) continue;
      const next = rewrite(link.attrs.location);
      if (next !== link.attrs.location) updates.push(() => (link.attrs.location = next));
    }
    if (!updates.length) continue;
    wb.touchSheetXml(sheet);
    updates.forEach((apply) => apply());
  }
  const root = wb.workbookXml.root;
  for (const item of kids(kid(root, "definedNames"), "definedName")) {
    const text = item.children.filter((child) => typeof child === "string").join("");
    const next = rewrite(text);
    if (next !== text) item.children = [next];
  }
  for (const path of [...wb.pkg.files.keys()].filter((name) => /^xl\/charts\/chart\d*\.xml$/i.test(name))) {
    const xml = wb.pkg.xml(path);
    let changed = false;
    const visit = (node) => {
      if (!node || typeof node !== "object" || !node.children) return;
      if (node.name?.endsWith(":f") || node.name === "f") {
        const text = node.children.filter((child) => typeof child === "string").join("");
        const next = rewrite(text);
        if (next !== text) {
          if (!changed) wb.touchPart(path);
          changed = true;
          node.children = [next];
        }
        return;
      }
      node.children.forEach(visit);
    };
    visit(xml.root);
  }
};

export const renameSheet = (wb, sheet, name) => {
  const next = checkSheetName(wb, name, sheet);
  if (next === sheet.name) return { from: next, to: next };
  const from = sheet.name;
  const root = wb.touchPart(wb.path).root;
  const element = kids(kid(root, "sheets"), "sheet").find((item) => item.attrs.name === from);
  if (element) element.attrs.name = next;
  wb.rememberSheetProps(sheet);
  rewriteAllFormulas(wb, (text) => renameSheetInFormula(text, from, next));
  // 피벗 표의 원본 시트 이름 (그대로 두면 엑셀에서 피벗을 새로 고칠 때 원본을 찾지 못한다)
  for (const rel of wb.pkg.rels(wb.path)) {
    if (relKind(rel.type) !== "pivotCacheDefinition" || !rel.path || !wb.pkg.has(rel.path)) continue;
    const source = kid(kid(wb.pkg.xml(rel.path).root, "cacheSource"), "worksheetSource");
    if (!source || source.attrs.sheet?.toLowerCase() !== from.toLowerCase()) continue;
    wb.touchPart(rel.path);
    source.attrs.sheet = next;
  }
  sheet.name = next;
  sheet.dirty = true;
  return { from, to: next };
};

/** 시작 관계(_rels/.rels)에서 관계를 따라 닿는 묶음 안 파트들 */
const reachableParts = (wb) => {
  const seen = new Set();
  const visit = (partPath) => {
    for (const rel of wb.pkg.rels(partPath)) {
      if (!rel.path || seen.has(rel.path) || !wb.pkg.has(rel.path)) continue;
      seen.add(rel.path);
      visit(rel.path);
    }
  };
  visit("");
  return seen;
};

export const deleteSheet = (wb, sheet) => {
  const visible = wb.sheets.filter((item) => item.isWorksheet && item.state === "visible");
  if (visible.length <= 1 && visible.includes(sheet)) throw new OpError("마지막 남은 시트는 지울 수 없어요.");
  const index = wb.sheets.indexOf(sheet);
  const root = wb.touchPart(wb.path).root;
  wb.touchPart("[Content_Types].xml");
  const relsPath = `${wb.path.slice(0, wb.path.lastIndexOf("/") + 1)}_rels/${wb.path.split("/").pop()}.rels`;
  wb.touchPart(relsPath);
  const sheetsEl = kid(root, "sheets");
  sheetsEl.children = sheetsEl.children.filter((item) => !(typeof item === "object" && item.attrs?.name === sheet.name && item.name?.endsWith("sheet")));
  rewriteAllFormulas(wb, (text) => removeSheetFromFormula(text, sheet.name));
  shiftLocalNames(wb, index + 1, -1, index);
  const view = kid(kid(root, "bookViews"), "workbookView");
  if (view) {
    const active = Number(view.attrs.activeTab) || 0;
    if (active >= index && active > 0) view.attrs.activeTab = String(active - 1);
    if (view.attrs.firstSheet && Number(view.attrs.firstSheet) >= wb.sheets.length - 1) view.attrs.firstSheet = "0";
  }
  if (sheet.path) {
    const before = reachableParts(wb);
    wb.rememberPart(sheet.path);
    wb.pkg.removeRel(wb.path, sheet.rId);
    wb.pkg.remove(sheet.path);
    wb.pkg.removeContentType(sheet.path);
    // 그 시트만 쓰던 파트(그림·차트·메모·표·피벗 표와 그 관계 파일)도 뺀다. 남겨 두면 같은 이름으로 새 시트를 만들 때
    // 옛 관계 파일(sheetN.xml.rels)을 물려받고, 표 이름이 겹쳐 엑셀이 파일을 고쳐 연다
    const after = reachableParts(wb);
    for (const part of [sheet.path, ...[...before].filter((item) => !after.has(item))]) {
      const rels = relsPathOf(part);
      if (wb.pkg.has(rels)) {
        wb.rememberPart(rels);
        wb.pkg.remove(rels);
      }
      if (part === sheet.path) continue;
      wb.rememberPart(part);
      wb.pkg.remove(part);
      wb.pkg.removeContentType(part);
    }
  }
  wb.rememberSheets();
  wb.sheets.splice(index, 1);
  return { name: sheet.name };
};

export const BLANK_SHEET =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  '<dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/><sheetData/>' +
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';
