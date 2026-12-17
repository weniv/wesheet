// 수식 값과 형 변환. 계산기(evaluate.js)와 함수(functions.js)가 함께 쓴다.
//
// 값: number | string | boolean | null(빈 칸) | FormulaError, 그리고 계산 중에만 RangeRef(범위 참조)·Matrix(배열)·MISSING(생략한 인수).
import { MAX_COLS, MAX_ROWS } from "./refs.js";
import { parseDateText } from "../dates.js";

export const ERRORS = { DIV0: "#DIV/0!", NA: "#N/A", NAME: "#NAME?", NULL: "#NULL!", NUM: "#NUM!", REF: "#REF!", VALUE: "#VALUE!", CALC: "#CALC!" };

export class FormulaError {
  constructor(code) {
    this.code = code;
  }

  toString() {
    return this.code;
  }
}

export const isError = (value) => value instanceof FormulaError;
export const err = (code) => new FormulaError(code);

/** 생략한 인수 (IF(A1,,1)의 가운데) */
export const MISSING = Symbol("missing");

/** 범위 참조. 칸 값은 쓸 때 ctx.cell로 읽는다 */
export class RangeRef {
  constructor(sheet, top, left, bottom, right, whole = null) {
    this.sheet = sheet;
    this.top = top;
    this.left = left;
    this.bottom = bottom;
    this.right = right;
    this.whole = whole;
  }

  get rows() {
    return this.bottom - this.top + 1;
  }

  get cols() {
    return this.right - this.left + 1;
  }
}

/** 배열 값. origin은 범위에서 온 배열의 왼쪽 위 (암묵적 교차에 쓴다) */
export class Matrix {
  constructor(rows, origin = null) {
    this.rows = rows;
    this.origin = origin;
  }

  get height() {
    return this.rows.length;
  }

  get width() {
    return this.rows[0]?.length ?? 0;
  }
}

/** 전체 열·행이나 아주 큰 범위는 실제 쓴 곳(아래·오른쪽 끝)까지만 읽는다. 위·왼쪽은 그대로 두어 위치(MATCH 등)가 맞게 한다 */
export const clipRange = (ref, ctx) => {
  if (!ref.whole && ref.rows * ref.cols <= 1_000_000) return ref;
  const used = ctx.usedRange?.(ref.sheet);
  if (!used) return new RangeRef(ref.sheet, ref.top, ref.left, ref.top - 1, ref.left - 1, ref.whole);
  return new RangeRef(ref.sheet, ref.top, ref.left, Math.min(ref.bottom, used.bottom), Math.min(ref.right, used.right), ref.whole);
};

/** 범위 칸을 차례로: cb(value, rowOffset, colOffset) */
export const forEachCell = (ref, ctx, cb) => {
  const clipped = clipRange(ref, ctx);
  for (let row = clipped.top; row <= clipped.bottom; row += 1) {
    for (let col = clipped.left; col <= clipped.right; col += 1) cb(ctx.cell(ref.sheet, row, col), row - ref.top, col - ref.left);
  }
};

/** 값 → Matrix (범위는 칸 값을 읽고, 하나짜리 값은 1×1) */
export const toMatrix = (value, ctx) => {
  if (value instanceof Matrix) return value;
  if (value instanceof RangeRef) {
    const clipped = clipRange(value, ctx);
    const rows = [];
    for (let row = clipped.top; row <= clipped.bottom; row += 1) {
      const line = [];
      for (let col = clipped.left; col <= clipped.right; col += 1) line.push(ctx.cell(value.sheet, row, col));
      rows.push(line);
    }
    return new Matrix(rows, { sheet: value.sheet, top: value.top, left: value.left });
  }
  return new Matrix([[value === MISSING ? null : value]]);
};

/** 범위·배열을 한 값으로 (엑셀 예전 방식의 암묵적 교차) */
export const implicit = (value, ctx) => {
  if (value instanceof RangeRef) {
    if (value.rows === 1 && value.cols === 1) return ctx.cell(value.sheet, value.top, value.left);
    if (value.cols === 1 && ctx.row >= value.top && ctx.row <= value.bottom) return ctx.cell(value.sheet, ctx.row, value.left);
    if (value.rows === 1 && ctx.col >= value.left && ctx.col <= value.right) return ctx.cell(value.sheet, value.top, ctx.col);
    return err(ERRORS.VALUE);
  }
  if (value instanceof Matrix) {
    if (!value.height || !value.width) return err(ERRORS.VALUE);
    if (value.height === 1 && value.width === 1) return value.rows[0][0];
    const origin = value.origin;
    if (origin) {
      if (value.width === 1 && ctx.row >= origin.top && ctx.row < origin.top + value.height) return value.rows[ctx.row - origin.top][0];
      if (value.height === 1 && ctx.col >= origin.left && ctx.col < origin.left + value.width) return value.rows[0][ctx.col - origin.left];
      return err(ERRORS.VALUE);
    }
    return value.rows[0][0];
  }
  return value === MISSING ? null : value;
};

// ── 형 변환 ───────────────────────────────────────────────────────────

const NUMBER_TEXT = /^([+-])?(?:₩|\$)?\s*((?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)?(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?)\s*(%?)$/;

/** 숫자처럼 보이는 글 → 숫자 (아니면 null). "1,000", "50%", "₩1,000", "(12)", 날짜·시각 글도 */
export const parseNumberText = (input) => {
  let text = String(input).trim();
  if (!text) return null;
  let negative = false;
  if (/^\(.*\)$/.test(text)) {
    negative = true;
    text = text.slice(1, -1).trim();
  }
  const match = NUMBER_TEXT.exec(text);
  if (match && match[2] && /[0-9]/.test(match[2])) {
    let value = Number(match[2].replace(/,/g, ""));
    if (!Number.isFinite(value)) return null;
    if (match[1] === "-") value = -value;
    if (match[3]) value /= 100;
    return negative ? -value : value;
  }
  if (negative) return null;
  return parseDateText(text);
};

/** 실수 잡음을 엑셀처럼 15자리에서 정리한다 */
export const clean15 = (value) => (Number.isFinite(value) && value !== 0 ? Number(value.toPrecision(15)) : value === 0 ? 0 : value);

const expandExponent = (text) => {
  const match = /^(-?)(\d)(?:\.(\d+))?e([+-]\d+)$/.exec(text);
  if (!match) return text;
  const digits = match[2] + (match[3] || "");
  const exponent = Number(match[4]);
  if (exponent < 0) return `${match[1]}0.${"0".repeat(-exponent - 1)}${digits}`.replace(/0+$/, "");
  return `${match[1]}${digits.padEnd(exponent + 1, "0")}`;
};

/** 숫자 → 글 (엑셀이 &·TEXT 없이 글로 바꿀 때처럼 15자리까지) */
export const numberToText = (value) => {
  if (!Number.isFinite(value)) return "#NUM!";
  if (value === 0) return "0";
  const rounded = Number(value.toPrecision(15));
  const abs = Math.abs(rounded);
  if (abs >= 1e15 || abs < 1e-9) {
    const [mantissa, exponent] = rounded.toExponential(14).split("e");
    const trimmed = mantissa.includes(".") ? mantissa.replace(/0+$/, "").replace(/\.$/, "") : mantissa;
    return `${trimmed}E${Number(exponent) >= 0 ? "+" : "-"}${Math.abs(Number(exponent))}`;
  }
  const text = String(rounded);
  return text.includes("e") ? expandExponent(text) : text;
};

/** 한 값 → 숫자 (오류는 그대로) */
export const toNumber = (value) => {
  if (typeof value === "number") return value;
  if (value === null || value === undefined || value === MISSING) return 0;
  if (typeof value === "boolean") return value ? 1 : 0;
  if (value instanceof FormulaError) return value;
  if (typeof value === "string") {
    const parsed = parseNumberText(value);
    return parsed === null ? err(ERRORS.VALUE) : parsed;
  }
  return err(ERRORS.VALUE);
};

/** 한 값 → 글 (오류는 그대로) */
export const toText = (value) => {
  if (typeof value === "string") return value;
  if (value === null || value === undefined || value === MISSING) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return numberToText(value);
  if (value instanceof FormulaError) return value;
  return err(ERRORS.VALUE);
};

/** 한 값 → 논리 (오류는 그대로) */
export const toBool = (value) => {
  if (typeof value === "boolean") return value;
  if (value === null || value === undefined || value === MISSING) return false;
  if (typeof value === "number") return value !== 0;
  if (value instanceof FormulaError) return value;
  if (typeof value === "string") {
    const upper = value.trim().toUpperCase();
    if (upper === "TRUE") return true;
    if (upper === "FALSE") return false;
  }
  return err(ERRORS.VALUE);
};

// ── 비교 ──────────────────────────────────────────────────────────────

const collator = new Intl.Collator("ko", { sensitivity: "accent", numeric: false });
const typeRank = (value) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : 2);

/** 엑셀 비교: 숫자 < 글자 < 논리, 글자는 대소문자 무시, 빈 칸은 상대 형의 빈 값. -1/0/1 */
export const compareValues = (left, right) => {
  let a = left === MISSING ? null : left;
  let b = right === MISSING ? null : right;
  if (a === null && b === null) return 0;
  if (a === null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b === null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
  const rankA = typeRank(a);
  const rankB = typeRank(b);
  if (rankA !== rankB) return rankA < rankB ? -1 : 1;
  if (rankA === 0) {
    const x = clean15(a);
    const y = clean15(b);
    return x === y ? 0 : x < y ? -1 : 1;
  }
  if (rankA === 1) return Math.sign(collator.compare(a, b));
  return a === b ? 0 : a ? 1 : -1;
};

/** 글자 비교 (대소문자 무시) */
export const sameText = (a, b) => collator.compare(a, b) === 0;

// ── 조건 (COUNTIF 등) ─────────────────────────────────────────────────

const escapeRegex = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** 와일드카드(* ? ~) 글 → 정규식. 와일드카드가 없으면 null */
export const wildcardRegex = (pattern) => {
  if (!/[*?]/.test(pattern)) return null;
  let source = "";
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i];
    if (ch === "~" && i + 1 < pattern.length && /[*?~]/.test(pattern[i + 1])) {
      source += escapeRegex(pattern[i + 1]);
      i += 1;
    } else if (ch === "*") source += "[\\s\\S]*";
    else if (ch === "?") source += "[\\s\\S]";
    else source += escapeRegex(ch);
  }
  return new RegExp(`^${source}$`, "i");
};

const unescapeTilde = (text) => text.replace(/~([*?~])/g, "$1");

/** 엑셀 조건(">=10", "<>", "가*", 3, TRUE) → 칸 값을 받아 맞는지 알려 주는 함수 */
export const makeCriteria = (criteria) => {
  if (criteria instanceof FormulaError) return (value) => value instanceof FormulaError && value.code === criteria.code;
  if (criteria === null || criteria === MISSING) return (value) => value === null || value === "";
  if (typeof criteria === "number") {
    return (value) => (typeof value === "number" ? clean15(value) === clean15(criteria) : typeof value === "string" && parseNumberText(value) === criteria);
  }
  if (typeof criteria === "boolean") return (value) => value === criteria;
  const text = String(criteria);
  const match = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(text);
  const op = match[1] || "=";
  const operand = match[2];
  if (operand === "") {
    if (op === "=") return (value) => value === null || value === "";
    if (op === "<>") return (value) => value !== null && value !== "";
    return () => false;
  }
  const errorMatch = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)$/i.exec(operand);
  if (errorMatch) {
    const code = operand.toUpperCase();
    if (op === "=") return (value) => value instanceof FormulaError && value.code === code;
    if (op === "<>") return (value) => !(value instanceof FormulaError && value.code === code);
    return () => false;
  }
  const number = parseNumberText(operand);
  if (number !== null) {
    const numeric = (value) => (typeof value === "number" ? value : null);
    switch (op) {
      case "=":
        return (value) => (typeof value === "number" ? clean15(value) === clean15(number) : typeof value === "string" && parseNumberText(value) === number);
      case "<>":
        return (value) => !(typeof value === "number" ? clean15(value) === clean15(number) : typeof value === "string" && parseNumberText(value) === number);
      case "<":
        return (value) => numeric(value) !== null && clean15(value) < number;
      case "<=":
        return (value) => numeric(value) !== null && clean15(value) <= number;
      case ">":
        return (value) => numeric(value) !== null && clean15(value) > number;
      default:
        return (value) => numeric(value) !== null && clean15(value) >= number;
    }
  }
  const upper = operand.toUpperCase();
  if (upper === "TRUE" || upper === "FALSE") {
    const flag = upper === "TRUE";
    if (op === "=") return (value) => value === flag;
    if (op === "<>") return (value) => value !== flag;
  }
  const regex = wildcardRegex(operand);
  const plain = unescapeTilde(operand);
  const matches = (value) => typeof value === "string" && (regex ? regex.test(value) : sameText(value, plain));
  switch (op) {
    case "=":
      return matches;
    case "<>":
      return (value) => !matches(value);
    case "<":
      return (value) => typeof value === "string" && collator.compare(value, plain) < 0;
    case "<=":
      return (value) => typeof value === "string" && collator.compare(value, plain) <= 0;
    case ">":
      return (value) => typeof value === "string" && collator.compare(value, plain) > 0;
    default:
      return (value) => typeof value === "string" && collator.compare(value, plain) >= 0;
  }
};

export { MAX_ROWS, MAX_COLS };
