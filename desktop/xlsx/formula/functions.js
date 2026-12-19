// 수식 함수. 이름(대문자) → (args, ctx) => 값.
//
// args는 계산한 값이다: 하나짜리 값, RangeRef(범위), Matrix(배열), MISSING(생략). LAZY_FUNCTIONS(IF 등)는 계산하지 않은 함수(thunk)를 받는다.
// 엑셀처럼: 범위 안 글자·논리는 SUM 등에서 건너뛰고, 직접 준 "3"은 숫자로 바꾼다. 하나짜리 인수 자리에 범위를 주면 원소별로 계산해
// 배열을 내고(SUMPRODUCT 안에서 쓰인다), 맨 위에서는 암묵적 교차로 한 값이 된다.
import { formatValue } from "../numfmt.js";
import { dateToSerial, jsDateToSerial, parseDateText, serialToParts } from "../dates.js";
import { MAX_COLS, MAX_ROWS, colToName, parseRangeA1, quoteSheetName } from "./refs.js";
import { cp949Char, cp949Code } from "../cp949.js";
import {
  ERRORS,
  FormulaError,
  MISSING,
  Matrix,
  RangeRef,
  clean15,
  clipRange,
  compareValues,
  err,
  implicit,
  isError,
  makeCriteria,
  parseNumberText,
  sameText,
  toBool,
  toMatrix,
  toNumber,
  toText,
  wildcardRegex,
} from "./values.js";

const isArrayValue = (value) => value instanceof Matrix || (value instanceof RangeRef && (value.rows > 1 || value.cols > 1));
const blank = (value) => value === null || value === undefined || value === MISSING;

/** 하나짜리 인수 자리: 범위·배열이면 원소별로 (크기 맞춰 퍼뜨리기), 아니면 바로 */
const lift = (fn) => (args, ctx) => {
  if (!args.some(isArrayValue)) return fn(args.map((arg) => implicit(arg, ctx)), ctx);
  const matrices = args.map((arg) => (isArrayValue(arg) ? toMatrix(arg, ctx) : null));
  const height = Math.max(...matrices.map((matrix) => matrix?.height ?? 1));
  const width = Math.max(...matrices.map((matrix) => matrix?.width ?? 1));
  const rows = [];
  for (let row = 0; row < height; row += 1) {
    const line = [];
    for (let col = 0; col < width; col += 1) {
      const values = args.map((arg, index) => {
        const matrix = matrices[index];
        if (!matrix) return implicit(arg, ctx);
        const r = matrix.height === 1 ? 0 : row;
        const c = matrix.width === 1 ? 0 : col;
        return r < matrix.height && c < matrix.width ? matrix.rows[r][c] : err(ERRORS.NA);
      });
      line.push(fn(values, ctx));
    }
    rows.push(line);
  }
  const origin = matrices.find((matrix) => matrix?.origin && matrix.height === height && matrix.width === width)?.origin ?? null;
  return new Matrix(rows, origin);
};

const finite = (value) => (Number.isFinite(value) ? value : err(ERRORS.NUM));

/** 숫자 인수를 꺼내 fn에 넘긴다 (오류는 그대로) */
const numbers = (fn) =>
  lift((values) => {
    const nums = [];
    for (const value of values) {
      const number = toNumber(value);
      if (isError(number)) return number;
      nums.push(number);
    }
    const result = fn(...nums);
    return typeof result === "number" ? finite(result) : result;
  });

/** 인수가 주어졌는지 (생략·없음이면 기본값) */
const given = (value) => value !== undefined && value !== MISSING;

/** 하나짜리 값으로 (범위면 암묵적 교차) */
const one = (value, ctx) => implicit(value, ctx);
const numberOf = (value, ctx) => toNumber(one(value, ctx));
const textOf = (value, ctx) => toText(one(value, ctx));

/** 배열·범위·값을 차례로 돈다. cb(value, fromRange) */
const eachValue = (args, ctx, cb) => {
  for (const arg of args) {
    if (arg instanceof RangeRef) {
      const clipped = clipRange(arg, ctx);
      for (let row = clipped.top; row <= clipped.bottom; row += 1) {
        for (let col = clipped.left; col <= clipped.right; col += 1) if (cb(ctx.cell(arg.sheet, row, col), true) === false) return;
      }
    } else if (arg instanceof Matrix) {
      for (const line of arg.rows) for (const value of line) if (cb(value, true) === false) return;
    } else if (cb(arg, false) === false) return;
  }
};

/**
 * 숫자 모으기. mode "A"면 범위 안 글자는 0, 논리는 1·0 (AVERAGEA 등).
 * 범위 안: 숫자만 (글자·논리·빈 칸 건너뜀). 직접 준 값: 논리·숫자 글자도 숫자로, 숫자가 아닌 글자는 #VALUE!
 */
const collectNumbers = (args, ctx, mode = "") => {
  const out = [];
  let error = null;
  eachValue(args, ctx, (value, fromRange) => {
    if (value instanceof FormulaError) {
      error = value;
      return false;
    }
    if (typeof value === "number") out.push(value);
    else if (fromRange) {
      if (mode === "A" && typeof value === "string") out.push(0);
      else if (mode === "A" && typeof value === "boolean") out.push(value ? 1 : 0);
    } else if (value === MISSING) out.push(0);
    else if (typeof value === "boolean") out.push(value ? 1 : 0);
    else if (typeof value === "string") {
      const parsed = parseNumberText(value);
      if (parsed === null) {
        error = err(ERRORS.VALUE);
        return false;
      }
      out.push(parsed);
    }
    return true;
  });
  return error || out;
};

const withNumbers = (fn, mode) => (args, ctx) => {
  const values = collectNumbers(args, ctx, mode);
  if (isError(values)) return values;
  const result = fn(values, args, ctx);
  return typeof result === "number" ? finite(result) : result;
};

const sum = (values) => values.reduce((total, value) => total + value, 0);
const sumSlow = withNumbers((values) => sum(values));

/**
 * 시작이 같은 세로 범위의 SUM(누계: SUM($A$1:A1), SUM($A$1:A2) …)은 앞에서 더한 값에서 이어 더한다.
 * 칸마다 처음부터 더하면 행이 늘수록 이차 시간이 된다. 더하는 차례는 처음부터 위에서 아래라 부동소수점 결과가 같다.
 * 오류 칸을 만나거나 앞선 범위가 이미 지나갔으면 undefined (보통 계산으로 간다).
 */
const prefixSum = (args, ctx) => {
  const arg = args[0];
  if (args.length !== 1 || !(arg instanceof RangeRef) || !(ctx.cache instanceof Map)) return undefined;
  const clipped = clipRange(arg, ctx);
  if (clipped.left !== clipped.right || clipped.bottom - clipped.top < 64) return undefined;
  const key = `sum|${String(arg.sheet).toLowerCase()}|${clipped.left}|${clipped.top}`;
  let state = ctx.cache.get(key);
  if (!state) ctx.cache.set(key, (state = { next: clipped.top, total: 0 }));
  if (clipped.bottom + 1 < state.next) return undefined;
  const start = state.next;
  let total = state.total;
  for (let row = start; row <= clipped.bottom; row += 1) {
    const value = ctx.cell(arg.sheet, row, clipped.left);
    if (isError(value)) return undefined;
    if (typeof value === "number") total += value;
  }
  // 칸을 읽다가 같은 누계가 안쪽에서 먼저 더해졌으면 그 결과를 지우지 않는다
  if (state.next === start) {
    state.next = clipped.bottom + 1;
    state.total = total;
  }
  return finite(total);
};
const mean = (values) => sum(values) / values.length;
const variance = (values, sample) => {
  const m = mean(values);
  return values.reduce((total, value) => total + (value - m) ** 2, 0) / (values.length - (sample ? 1 : 0));
};

// ── 반올림 ──
const shiftDecimal = (value, places) => {
  const [mantissa, exponent = "0"] = String(value).split("e");
  return Number(`${mantissa}e${Number(exponent) + places}`);
};
const roundWith = (mode) => (value, digits = 0) => {
  const places = Math.trunc(digits);
  const sign = value < 0 ? -1 : 1;
  const shifted = clean15(shiftDecimal(Math.abs(value), places));
  const rounded = mode === "half" ? Math.round(shifted) : mode === "up" ? Math.ceil(shifted) : Math.floor(shifted);
  return sign * shiftDecimal(rounded, -places) || 0;
};
const round = roundWith("half");
const roundUp = roundWith("up");
const roundDown = roundWith("down");

// ── 찾기 ──
const typeRank = (value) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : typeof value === "boolean" ? 2 : 3);

/** 정확히 같은지 (글자는 대소문자 무시, 와일드카드 허용) */
const lookupMatcher = (target, wildcard) => {
  if (typeof target === "string") {
    const regex = wildcard ? wildcardRegex(target) : null;
    return (value) => typeof value === "string" && (regex ? regex.test(value) : sameText(value, target.replace(/~([*?~])/g, wildcard ? "$1" : "~$1")));
  }
  return (value) => !blank(value) && typeRank(value) === typeRank(target) && compareValues(value, target) === 0;
};

/** 정렬된 목록에서 lookup 이하인 마지막 자리 (엑셀 근사 찾기). 없으면 -1 */
const approxIndex = (list, target, descending = false) => {
  let found = -1;
  for (let i = 0; i < list.length; i += 1) {
    const value = list[i];
    if (blank(value) || typeRank(value) !== typeRank(target)) continue;
    const order = compareValues(value, target);
    if (descending ? order >= 0 : order <= 0) found = i;
    else break;
  }
  return found;
};

/** 한 줄(행 또는 열)짜리 배열의 값 목록. 두 방향 다 길면 null */
const vectorOf = (value, ctx) => {
  const matrix = toMatrix(value, ctx);
  if (matrix.height === 1) return { values: matrix.rows[0] || [], horizontal: matrix.width > 1 || false };
  if (matrix.width === 1) return { values: matrix.rows.map((row) => row[0]), horizontal: false };
  return null;
};

// ── 찾기 색인 ──
// VLOOKUP·MATCH·SUMIF 같은 함수 수천 개가 같은 열을 볼 때(실제 파일에 흔하다) 칸마다 범위를 통째로 다시 읽으면 아주 느리다.
// 한 번 다시 계산하는 동안(ctx.cache) 한 줄 범위의 값 목록과 "값 → 자리" 색인을 한 번만 만든다.
// 다시 계산은 의존 순서대로 하므로, 범위 안 수식 칸은 이 범위를 읽는 수식보다 먼저 계산되어 있다.

const isLine = (value) => value instanceof RangeRef && (value.rows === 1 || value.cols === 1);

/** 한 줄 범위·배열의 값 목록 { values, horizontal, index } (범위는 계산 동안 한 번만 읽는다). 두 방향 다 길면 null */
const lineValues = (value, ctx) => {
  if (isLine(value)) {
    const clipped = clipRange(value, ctx);
    const key = `L|${value.sheet}|${value.top}|${value.left}|${clipped.bottom}|${clipped.right}`;
    let entry = ctx.cache?.get(key);
    if (!entry) {
      const values = [];
      if (value.cols === 1) for (let r = clipped.top; r <= clipped.bottom; r += 1) values.push(ctx.cell(value.sheet, r, value.left));
      else for (let c = clipped.left; c <= clipped.right; c += 1) values.push(ctx.cell(value.sheet, value.top, c));
      entry = { values, horizontal: value.rows === 1 && value.cols > 1, index: null, criteria: null };
      ctx.cache?.set(key, entry);
    }
    return entry;
  }
  const vector = vectorOf(value, ctx);
  return vector ? { values: vector.values, horizontal: vector.horizontal, index: null, criteria: null } : null;
};

/** 같다고 볼 값은 같은 열쇠 (글자는 대소문자 무시) */
const lookupKey = (value) =>
  typeof value === "number" ? `n${clean15(value)}` : typeof value === "string" ? `s${value.toLowerCase()}` : typeof value === "boolean" ? `b${value}` : value instanceof FormulaError ? null : null;

/** 정확히 같은 값의 첫 자리 (없으면 -1). 와일드카드·~가 든 글은 차례로 본다 */
const exactIndex = (entry, target, wildcard = true) => {
  if (typeof target === "string" && /[*?~]/.test(target)) return entry.values.findIndex(lookupMatcher(target, wildcard));
  const key = lookupKey(target);
  if (key === null) return entry.values.findIndex(lookupMatcher(target, wildcard));
  if (!entry.index) {
    const index = new Map();
    entry.values.forEach((value, i) => {
      const k = lookupKey(value);
      if (k !== null && !index.has(k)) index.set(k, i);
    });
    entry.index = index;
  }
  return entry.index.get(key) ?? -1;
};

/**
 * 조건이 "이 값과 같음"(연산자·와일드카드 없음)이면 색인 열쇠, 아니면 null.
 * 숫자 조건은 숫자 칸과 그 숫자로 읽히는 글 칸에, 글 조건은 같은 글 칸(대소문자 무시)에 맞는다 (makeCriteria와 같다).
 */
const criteriaKey = (criteria) => {
  if (typeof criteria === "number") return `n${clean15(criteria)}`;
  if (typeof criteria !== "string") return null;
  const text = criteria.startsWith("=") ? criteria.slice(1) : criteria;
  if (!text || /^(<|>|<>)/.test(criteria) || /[*?~]/.test(text) || /^#/.test(text) || /^(TRUE|FALSE)$/i.test(text)) return null;
  const number = parseNumberText(text);
  return number !== null ? `n${clean15(number)}` : `s${text.toLowerCase()}`;
};

/** 열쇠 → 그 값이 있는 자리 목록 */
const criteriaIndex = (entry) => {
  if (!entry.criteria) {
    const index = new Map();
    const add = (key, i) => {
      const list = index.get(key);
      if (list) list.push(i);
      else index.set(key, [i]);
    };
    entry.values.forEach((value, i) => {
      if (typeof value === "number") add(`n${clean15(value)}`, i);
      else if (typeof value === "string" && value !== "") {
        add(`s${value.toLowerCase()}`, i);
        const number = parseNumberText(value);
        if (number !== null) add(`n${clean15(number)}`, i);
      }
    });
    entry.criteria = index;
  }
  return entry.criteria;
};

/** 범위·배열의 i번째 행(또는 열) */
const sliceOf = (value, index, horizontal, ctx) => {
  if (value instanceof RangeRef) {
    if (horizontal) return new RangeRef(value.sheet, value.top, value.left + index, value.bottom, value.left + index);
    return new RangeRef(value.sheet, value.top + index, value.left, value.top + index, value.right);
  }
  const matrix = toMatrix(value, ctx);
  if (horizontal) return new Matrix(matrix.rows.map((row) => [row[index] ?? err(ERRORS.NA)]));
  return new Matrix([matrix.rows[index] ?? [err(ERRORS.NA)]]);
};

const dims = (value) => {
  if (value instanceof RangeRef) return { rows: value.rows, cols: value.cols };
  if (value instanceof Matrix) return { rows: value.height, cols: value.width };
  return { rows: 1, cols: 1 };
};

/** 조건 함수(…IF, …IFS)의 짝들 → 맞는 칸 자리 목록 */
const matchingCells = (pairs, ctx) => {
  const size = dims(pairs[0][0]);
  for (const [range] of pairs) {
    const d = dims(range);
    if (d.rows !== size.rows || d.cols !== size.cols) return err(ERRORS.VALUE);
  }
  // 한 줄 범위끼리면 줄 값 목록과 색인을 쓴다 (같은 열을 보는 SUMIF 수천 개가 한 번만 읽는다)
  if (pairs.every(([range]) => isLine(range)) && (size.rows === 1 || size.cols === 1)) {
    const horizontal = size.rows === 1 && size.cols > 1;
    const tests = pairs.map(([range, criteria]) => {
      const value = one(criteria, ctx);
      return { entry: lineValues(range, ctx), value, test: makeCriteria(value) };
    });
    const length = Math.min(...tests.map((item) => item.entry.values.length));
    const at = (i) => (horizontal ? [0, i] : [i, 0]);
    const keyed = tests.find((item) => criteriaKey(item.value) !== null);
    if (keyed) {
      const candidates = criteriaIndex(keyed.entry).get(criteriaKey(keyed.value)) || [];
      const cells = [];
      for (const i of candidates) if (i < length && tests.every(({ entry, test }) => test(entry.values[i]))) cells.push(at(i));
      return cells;
    }
    const cells = [];
    for (let i = 0; i < length; i += 1) if (tests.every(({ entry, test }) => test(entry.values[i]))) cells.push(at(i));
    return cells;
  }
  const tests = pairs.map(([range, criteria]) => ({ matrix: toMatrix(range, ctx), test: makeCriteria(one(criteria, ctx)) }));
  const height = Math.min(...tests.map((item) => item.matrix.height));
  const width = Math.min(...tests.map((item) => item.matrix.width));
  const cells = [];
  for (let row = 0; row < height; row += 1) {
    for (let col = 0; col < width; col += 1) if (tests.every(({ matrix, test }) => test(matrix.rows[row][col]))) cells.push([row, col]);
  }
  return cells;
};

/** 범위를 다른 범위 크기에 맞춘다 (SUMIF의 sum_range) */
const resizeLike = (target, like) => {
  if (!(target instanceof RangeRef)) return target;
  const d = dims(like);
  return new RangeRef(target.sheet, target.top, target.left, target.top + d.rows - 1, target.left + d.cols - 1, target.whole);
};

const valuesAt = (range, cells, ctx) => {
  if (isLine(range)) {
    const entry = lineValues(range, ctx);
    const vertical = range.cols === 1;
    return cells.map(([row, col]) => entry.values[vertical ? row : col] ?? null);
  }
  const matrix = toMatrix(range, ctx);
  return cells.map(([row, col]) => matrix.rows[row]?.[col] ?? null);
};

/** 조건으로 고른 값 중 숫자만 (오류는 그대로) */
const numbersAt = (range, cells, ctx) => {
  const out = [];
  for (const value of valuesAt(range, cells, ctx)) {
    if (value instanceof FormulaError) return value;
    if (typeof value === "number") out.push(value);
  }
  return out;
};

const ifsPairs = (args, start) => {
  const pairs = [];
  for (let i = start; i + 1 < args.length; i += 2) pairs.push([args[i], args[i + 1]]);
  return pairs;
};

// ── 날짜 ──
const dateParts = (serial, ctx) => serialToParts(serial, !!ctx.date1904);
const toSerial = (value, ctx) => {
  const v = one(value, ctx);
  if (typeof v === "string") {
    const parsed = parseDateText(v, !!ctx.date1904);
    if (parsed !== null) return parsed;
  }
  const number = toNumber(v);
  if (isError(number)) return number;
  return number < 0 ? err(ERRORS.NUM) : number;
};
const daysInMonth = (year, month, ctx) => dateToSerial(year, month + 1, 1, !!ctx.date1904) - dateToSerial(year, month, 1, !!ctx.date1904);
const addMonths = (serial, months, ctx) => {
  const p = dateParts(serial, ctx);
  const target = dateToSerial(p.year, p.month + months, 1, !!ctx.date1904);
  const tp = dateParts(target, ctx);
  return target + Math.min(p.day, daysInMonth(tp.year, tp.month, ctx)) - 1;
};
const isWeekend = (serial, ctx) => {
  const weekday = dateParts(serial, ctx).weekday;
  return weekday === 0 || weekday === 6;
};
const holidaySet = (value, ctx) => {
  const set = new Set();
  if (!given(value)) return set;
  let error = null;
  eachValue([value], ctx, (item) => {
    if (item instanceof FormulaError) {
      error = item;
      return false;
    }
    if (typeof item === "number") set.add(Math.floor(item));
    else if (typeof item === "string") {
      const parsed = parseDateText(item, !!ctx.date1904);
      if (parsed !== null) set.add(Math.floor(parsed));
    }
    return true;
  });
  return error || set;
};

// ── 재무 ──
const pmt = (rate, nper, pv, fv = 0, type = 0) => {
  if (rate === 0) return -(pv + fv) / nper;
  const factor = (1 + rate) ** nper;
  return -(rate * (fv + pv * factor)) / ((1 + rate * type) * (factor - 1));
};
const fv = (rate, nper, payment, pv = 0, type = 0) => {
  if (rate === 0) return -(pv + payment * nper);
  const factor = (1 + rate) ** nper;
  return -(pv * factor + (payment * (1 + rate * type) * (factor - 1)) / rate);
};
const ipmt = (rate, per, nper, pv, future = 0, type = 0) => {
  const payment = pmt(rate, nper, pv, future, type);
  if (per === 1 && type === 1) return 0;
  const interest = type === 1 ? fv(rate, per - 2, payment, pv, 1) - payment : fv(rate, per - 1, payment, pv, 0);
  return interest * rate;
};

const SUBTOTALS = { 1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV", 8: "STDEVP", 9: "SUM", 10: "VAR", 11: "VARP" };

/** 글자 안에서 와일드카드로 찾기 (SEARCH) */
const searchRegex = (pattern) => {
  let source = "";
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i];
    if (ch === "~" && i + 1 < pattern.length && /[*?~]/.test(pattern[i + 1])) {
      source += pattern[i + 1].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      i += 1;
    } else if (ch === "*") source += "[\\s\\S]*?";
    else if (ch === "?") source += "[\\s\\S]";
    else source += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(source, "i");
};

const withCommas = (text) => {
  const [whole, fraction] = text.split(".");
  const sign = whole.startsWith("-") ? "-" : "";
  const digits = sign ? whole.slice(1) : whole;
  return `${sign}${digits.replace(/\B(?=(\d{3})+(?!\d))/g, ",")}${fraction !== undefined ? `.${fraction}` : ""}`;
};

/** 숫자를 정해진 소수 자리 글로 (FIXED, 음수 자리는 정수 쪽 반올림) */
const fixedText = (value, decimals, commas) => {
  const rounded = round(value, decimals);
  const text = rounded.toFixed(Math.max(0, Math.min(127, decimals)));
  return commas ? withCommas(text) : text;
};

export const FUNCTIONS = {
  // ── 수학 ──
  SUM: (args, ctx) => {
    const fast = prefixSum(args, ctx);
    return fast === undefined ? sumSlow(args, ctx) : fast;
  },
  PRODUCT: withNumbers((values) => (values.length ? values.reduce((total, value) => total * value, 1) : 0)),
  AVERAGE: withNumbers((values) => (values.length ? mean(values) : err(ERRORS.DIV0))),
  AVERAGEA: withNumbers((values) => (values.length ? mean(values) : err(ERRORS.DIV0)), "A"),
  MIN: withNumbers((values) => (values.length ? Math.min(...values) : 0)),
  MAX: withNumbers((values) => (values.length ? Math.max(...values) : 0)),
  MINA: withNumbers((values) => (values.length ? Math.min(...values) : 0), "A"),
  MAXA: withNumbers((values) => (values.length ? Math.max(...values) : 0), "A"),
  MEDIAN: withNumbers((values) => {
    if (!values.length) return err(ERRORS.NUM);
    const sorted = [...values].sort((a, b) => a - b);
    const middle = Math.floor(sorted.length / 2);
    return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
  }),
  MODE: withNumbers((values) => {
    // 가장 많이 나온 값. 같으면 먼저 나온 값, 겹치는 값이 없으면 #N/A
    const counts = new Map();
    for (const value of values) counts.set(value, (counts.get(value) || 0) + 1);
    let best = null;
    let bestCount = 1;
    for (const value of values) {
      if (counts.get(value) > bestCount) {
        best = value;
        bestCount = counts.get(value);
      }
    }
    return best === null ? err(ERRORS.NA) : best;
  }),
  STDEV: withNumbers((values) => (values.length < 2 ? err(ERRORS.DIV0) : Math.sqrt(variance(values, true)))),
  STDEVP: withNumbers((values) => (values.length < 1 ? err(ERRORS.DIV0) : Math.sqrt(variance(values, false)))),
  VAR: withNumbers((values) => (values.length < 2 ? err(ERRORS.DIV0) : variance(values, true))),
  VARP: withNumbers((values) => (values.length < 1 ? err(ERRORS.DIV0) : variance(values, false))),
  LARGE: (args, ctx) => {
    const values = collectNumbers([args[0]], ctx);
    if (isError(values)) return values;
    const k = numberOf(args[1], ctx);
    if (isError(k)) return k;
    const index = Math.ceil(k) - 1;
    if (index < 0 || index >= values.length) return err(ERRORS.NUM);
    return [...values].sort((a, b) => b - a)[index];
  },
  SMALL: (args, ctx) => {
    const values = collectNumbers([args[0]], ctx);
    if (isError(values)) return values;
    const k = numberOf(args[1], ctx);
    if (isError(k)) return k;
    const index = Math.ceil(k) - 1;
    if (index < 0 || index >= values.length) return err(ERRORS.NUM);
    return [...values].sort((a, b) => a - b)[index];
  },
  RANK: (args, ctx) => {
    const number = numberOf(args[0], ctx);
    if (isError(number)) return number;
    const values = collectNumbers([args[1]], ctx);
    if (isError(values)) return values;
    const ascending = given(args[2]) && numberOf(args[2], ctx) !== 0;
    if (!values.some((value) => clean15(value) === clean15(number))) return err(ERRORS.NA);
    return 1 + values.filter((value) => (ascending ? value < number : value > number) && clean15(value) !== clean15(number)).length;
  },
  "RANK.AVG": (args, ctx) => {
    const first = FUNCTIONS.RANK(args, ctx);
    if (isError(first)) return first;
    const number = numberOf(args[0], ctx);
    const values = collectNumbers([args[1]], ctx);
    const ties = values.filter((value) => clean15(value) === clean15(number)).length;
    return first + (ties - 1) / 2;
  },
  ROUND: numbers((value, digits = 0) => round(value, digits)),
  ROUNDUP: numbers((value, digits = 0) => roundUp(value, digits)),
  ROUNDDOWN: numbers((value, digits = 0) => roundDown(value, digits)),
  INT: numbers((value) => Math.floor(clean15(value))),
  TRUNC: numbers((value, digits = 0) => roundDown(value, digits)),
  ABS: numbers((value) => Math.abs(value)),
  MOD: numbers((value, divisor) => {
    if (divisor === 0) return err(ERRORS.DIV0);
    return clean15(value - divisor * Math.floor(clean15(value / divisor)));
  }),
  QUOTIENT: numbers((value, divisor) => (divisor === 0 ? err(ERRORS.DIV0) : Math.trunc(value / divisor))),
  POWER: numbers((base, exponent) => {
    if (base === 0 && exponent < 0) return err(ERRORS.DIV0);
    if (base === 0 && exponent === 0) return err(ERRORS.NUM);
    const result = base ** exponent;
    return Number.isNaN(result) ? err(ERRORS.NUM) : result;
  }),
  SQRT: numbers((value) => (value < 0 ? err(ERRORS.NUM) : Math.sqrt(value))),
  EXP: numbers((value) => Math.exp(value)),
  LN: numbers((value) => (value <= 0 ? err(ERRORS.NUM) : Math.log(value))),
  LOG10: numbers((value) => (value <= 0 ? err(ERRORS.NUM) : Math.log10(value))),
  LOG: numbers((value, base = 10) => (value <= 0 || base <= 0 || base === 1 ? err(base === 1 ? ERRORS.DIV0 : ERRORS.NUM) : Math.log(value) / Math.log(base))),
  PI: () => Math.PI,
  SIGN: numbers((value) => Math.sign(value)),
  CEILING: numbers((value, significance = 1) => {
    if (significance === 0) return 0;
    if (value > 0 && significance < 0) return err(ERRORS.NUM);
    return clean15(Math.ceil(clean15(value / significance)) * significance);
  }),
  "CEILING.MATH": numbers((value, significance = 1, mode = 0) => {
    const step = Math.abs(significance) || 1;
    if (significance === 0) return 0;
    if (value < 0 && mode !== 0) return clean15(-Math.ceil(clean15(-value / step)) * step);
    return clean15(Math.ceil(clean15(value / step)) * step);
  }),
  FLOOR: numbers((value, significance) => {
    if (significance === undefined) return err(ERRORS.VALUE);
    if (significance === 0) return err(ERRORS.DIV0);
    if (value > 0 && significance < 0) return err(ERRORS.NUM);
    return clean15(Math.floor(clean15(value / significance)) * significance);
  }),
  "FLOOR.MATH": numbers((value, significance = 1, mode = 0) => {
    const step = Math.abs(significance) || 1;
    if (significance === 0) return 0;
    if (value < 0 && mode !== 0) return clean15(-Math.floor(clean15(-value / step)) * step);
    return clean15(Math.floor(clean15(value / step)) * step);
  }),
  MROUND: numbers((value, multiple) => {
    if (multiple === 0) return 0;
    if (Math.sign(value) * Math.sign(multiple) < 0) return err(ERRORS.NUM);
    return clean15(round(value / multiple, 0) * multiple);
  }),
  EVEN: numbers((value) => {
    const up = Math.ceil(clean15(Math.abs(value)) / 2) * 2;
    return value < 0 ? -up : up;
  }),
  ODD: numbers((value) => {
    let up = Math.ceil(clean15(Math.abs(value)));
    if (up % 2 === 0) up += 1;
    return value < 0 ? -up : up;
  }),
  GCD: withNumbers((values) => {
    if (values.some((value) => value < 0)) return err(ERRORS.NUM);
    const gcd = (a, b) => (b ? gcd(b, a % b) : a);
    return values.map(Math.trunc).reduce((a, b) => gcd(a, b), 0);
  }),
  LCM: withNumbers((values) => {
    if (values.some((value) => value < 0)) return err(ERRORS.NUM);
    const gcd = (a, b) => (b ? gcd(b, a % b) : a);
    return values.map(Math.trunc).reduce((a, b) => (a === 0 || b === 0 ? 0 : (a * b) / gcd(a, b)), 1);
  }),
  FACT: numbers((value) => {
    if (value < 0) return err(ERRORS.NUM);
    let result = 1;
    for (let i = 2; i <= Math.floor(value); i += 1) result *= i;
    return result;
  }),
  RAND: (_args, ctx) => (ctx.random ? ctx.random() : Math.random()),
  RANDBETWEEN: (args, ctx) => {
    const low = numberOf(args[0], ctx);
    if (isError(low)) return low;
    const high = numberOf(args[1], ctx);
    if (isError(high)) return high;
    const a = Math.ceil(low);
    const b = Math.floor(high);
    if (a > b) return err(ERRORS.NUM);
    return a + Math.floor((ctx.random ? ctx.random() : Math.random()) * (b - a + 1));
  },
  SUMPRODUCT: (args, ctx) => {
    const matrices = args.map((arg) => toMatrix(arg, ctx));
    const { height, width } = matrices[0];
    if (matrices.some((matrix) => matrix.height !== height || matrix.width !== width)) return err(ERRORS.VALUE);
    let total = 0;
    for (let row = 0; row < height; row += 1) {
      for (let col = 0; col < width; col += 1) {
        let product = 1;
        for (const matrix of matrices) {
          const value = matrix.rows[row][col];
          if (value instanceof FormulaError) return value;
          product *= typeof value === "number" ? value : 0;
        }
        total += product;
      }
    }
    return finite(total);
  },
  SUBTOTAL: (args, ctx) => {
    const code = numberOf(args[0], ctx);
    if (isError(code)) return code;
    const name = SUBTOTALS[Math.trunc(code) % 100];
    if (!name || (code > 11 && code < 101) || code > 111) return err(ERRORS.VALUE);
    // 엑셀처럼: 범위 안의 다른 SUBTOTAL·AGGREGATE 결과는 빼고, 자동 필터로 거른 행은 늘 빼고, 101~111이면 숨긴 행도 뺀다
    const skipHidden = code >= 101;
    const refs = args.slice(1).map((arg) => {
      if (!(arg instanceof RangeRef) || (!ctx.formula && !ctx.rowHidden)) return arg;
      const matrix = toMatrix(arg, ctx);
      matrix.rows = matrix.rows.map((row, r) => {
        const hidden = ctx.rowHidden ? ctx.rowHidden(arg.sheet, arg.top + r) : null;
        if (hidden === "filtered" || (hidden && skipHidden)) return row.map(() => null);
        return row.map((value, c) => (/(SUBTOTAL|AGGREGATE)\s*\(/i.test(ctx.formula?.(arg.sheet, arg.top + r, arg.left + c) || "") ? null : value));
      });
      return matrix;
    });
    return FUNCTIONS[name](refs, ctx);
  },

  // ── 조건 집계 ──
  SUMIF: (args, ctx) => {
    const range = args[0];
    const cells = matchingCells([[range, args[1]]], ctx);
    if (isError(cells)) return cells;
    const values = numbersAt(given(args[2]) ? resizeLike(args[2], range) : range, cells, ctx);
    return isError(values) ? values : finite(sum(values));
  },
  SUMIFS: (args, ctx) => {
    const cells = matchingCells(ifsPairs(args, 1), ctx);
    if (isError(cells)) return cells;
    const d = dims(args[0]);
    const first = dims(args[1]);
    if (d.rows !== first.rows || d.cols !== first.cols) return err(ERRORS.VALUE);
    const values = numbersAt(args[0], cells, ctx);
    return isError(values) ? values : finite(sum(values));
  },
  COUNTIF: (args, ctx) => {
    const cells = matchingCells([[args[0], args[1]]], ctx);
    if (isError(cells)) return cells;
    let count = cells.length;
    // 잘라 읽은 큰 범위의 나머지 빈 칸
    if (args[0] instanceof RangeRef && makeCriteria(one(args[1], ctx))(null)) {
      const clipped = clipRange(args[0], ctx);
      count += args[0].rows * args[0].cols - Math.max(0, clipped.bottom - clipped.top + 1) * Math.max(0, clipped.right - clipped.left + 1);
    }
    return count;
  },
  COUNTIFS: (args, ctx) => {
    const cells = matchingCells(ifsPairs(args, 0), ctx);
    return isError(cells) ? cells : cells.length;
  },
  AVERAGEIF: (args, ctx) => {
    const range = args[0];
    const cells = matchingCells([[range, args[1]]], ctx);
    if (isError(cells)) return cells;
    const values = numbersAt(given(args[2]) ? resizeLike(args[2], range) : range, cells, ctx);
    if (isError(values)) return values;
    return values.length ? mean(values) : err(ERRORS.DIV0);
  },
  AVERAGEIFS: (args, ctx) => {
    const cells = matchingCells(ifsPairs(args, 1), ctx);
    if (isError(cells)) return cells;
    const values = numbersAt(args[0], cells, ctx);
    if (isError(values)) return values;
    return values.length ? mean(values) : err(ERRORS.DIV0);
  },
  MINIFS: (args, ctx) => {
    const cells = matchingCells(ifsPairs(args, 1), ctx);
    if (isError(cells)) return cells;
    const values = numbersAt(args[0], cells, ctx);
    if (isError(values)) return values;
    return values.length ? Math.min(...values) : 0;
  },
  MAXIFS: (args, ctx) => {
    const cells = matchingCells(ifsPairs(args, 1), ctx);
    if (isError(cells)) return cells;
    const values = numbersAt(args[0], cells, ctx);
    if (isError(values)) return values;
    return values.length ? Math.max(...values) : 0;
  },
  COUNT: (args, ctx) => {
    let count = 0;
    eachValue(args, ctx, (value, fromRange) => {
      if (typeof value === "number") count += 1;
      else if (!fromRange && (typeof value === "boolean" || value === MISSING || (typeof value === "string" && parseNumberText(value) !== null))) count += 1;
    });
    return count;
  },
  COUNTA: (args, ctx) => {
    let count = 0;
    eachValue(args, ctx, (value, fromRange) => {
      if (fromRange ? value !== null && value !== undefined : true) count += 1;
    });
    return count;
  },
  COUNTBLANK: (args, ctx) => {
    const range = args[0];
    let filled = 0;
    eachValue([range], ctx, (value) => {
      if (value !== null && value !== "" && value !== undefined) filled += 1;
    });
    const d = dims(range);
    return d.rows * d.cols - filled;
  },

  // ── 논리 ──
  IF: (thunks, ctx) => {
    const condition = thunks[0]();
    const pick = (flag) => {
      const thunk = flag ? thunks[1] : thunks[2];
      if (!thunk) return flag ? true : false;
      const value = thunk();
      return value === MISSING ? 0 : value;
    };
    if (isArrayValue(condition)) {
      const yes = thunks[1] ? thunks[1]() : true;
      const no = thunks[2] ? thunks[2]() : false;
      return lift(([c, a, b]) => {
        if (isError(c)) return c;
        const flag = toBool(c);
        if (isError(flag)) return flag;
        const value = flag ? a : b;
        return value === MISSING ? 0 : value;
      })([condition, yes, no], ctx);
    }
    const value = one(condition, ctx);
    if (isError(value)) return value;
    const flag = toBool(value);
    if (isError(flag)) return flag;
    return pick(flag);
  },
  IFS: (thunks, ctx) => {
    for (let i = 0; i + 1 < thunks.length; i += 2) {
      const value = one(thunks[i](), ctx);
      if (isError(value)) return value;
      const flag = toBool(value);
      if (isError(flag)) return flag;
      if (flag) return thunks[i + 1]();
    }
    return err(ERRORS.NA);
  },
  IFERROR: (thunks, ctx) => {
    const value = thunks[0]();
    if (isArrayValue(value)) {
      const fallback = thunks[1] ? thunks[1]() : 0;
      return lift(([item, alt]) => (isError(item) ? (alt === MISSING ? 0 : alt) : item))([value, fallback], ctx);
    }
    const single = one(value, ctx);
    if (isError(single)) {
      const alt = thunks[1] ? thunks[1]() : 0;
      return alt === MISSING ? 0 : alt;
    }
    return single;
  },
  IFNA: (thunks, ctx) => {
    const value = thunks[0]();
    const isNa = (item) => item instanceof FormulaError && item.code === ERRORS.NA;
    if (isArrayValue(value)) {
      const fallback = thunks[1] ? thunks[1]() : 0;
      return lift(([item, alt]) => (isNa(item) ? (alt === MISSING ? 0 : alt) : item))([value, fallback], ctx);
    }
    const single = one(value, ctx);
    if (isNa(single)) {
      const alt = thunks[1] ? thunks[1]() : 0;
      return alt === MISSING ? 0 : alt;
    }
    return single;
  },
  SWITCH: (thunks, ctx) => {
    const target = one(thunks[0](), ctx);
    if (isError(target)) return target;
    let i = 1;
    for (; i + 1 < thunks.length; i += 2) {
      const candidate = one(thunks[i](), ctx);
      if (isError(candidate)) return candidate;
      if (typeRank(candidate) === typeRank(target) && compareValues(candidate, target) === 0) return thunks[i + 1]();
    }
    return i < thunks.length ? thunks[i]() : err(ERRORS.NA);
  },
  CHOOSE: (thunks, ctx) => {
    const index = toNumber(one(thunks[0](), ctx));
    if (isError(index)) return index;
    const n = Math.trunc(index);
    if (n < 1 || n >= thunks.length) return err(ERRORS.VALUE);
    const value = thunks[n]();
    return value === MISSING ? 0 : value;
  },
  AND: (args, ctx) => logical(args, ctx, (flags) => flags.every(Boolean)),
  OR: (args, ctx) => logical(args, ctx, (flags) => flags.some(Boolean)),
  XOR: (args, ctx) => logical(args, ctx, (flags) => flags.filter(Boolean).length % 2 === 1),
  NOT: lift(([value]) => {
    if (isError(value)) return value;
    const flag = toBool(value);
    return isError(flag) ? flag : !flag;
  }),
  TRUE: () => true,
  FALSE: () => false,

  // ── 글자 ──
  LEN: lift(([value]) => {
    const text = toText(value);
    return isError(text) ? text : text.length;
  }),
  LEFT: lift(([value, count = 1]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const n = toNumber(count === MISSING ? 0 : count);
    if (isError(n)) return n;
    return n < 0 ? err(ERRORS.VALUE) : text.slice(0, Math.trunc(n));
  }),
  RIGHT: lift(([value, count = 1]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const n = toNumber(count === MISSING ? 0 : count);
    if (isError(n)) return n;
    if (n < 0) return err(ERRORS.VALUE);
    return Math.trunc(n) === 0 ? "" : text.slice(-Math.trunc(n));
  }),
  MID: lift(([value, start, count]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const s = toNumber(start);
    if (isError(s)) return s;
    const n = toNumber(count);
    if (isError(n)) return n;
    if (s < 1 || n < 0) return err(ERRORS.VALUE);
    return text.substr(Math.trunc(s) - 1, Math.trunc(n));
  }),
  UPPER: lift(([value]) => mapText(value, (text) => text.toUpperCase())),
  LOWER: lift(([value]) => mapText(value, (text) => text.toLowerCase())),
  PROPER: lift(([value]) => mapText(value, (text) => text.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_all, before, letter) => before + letter.toUpperCase()))),
  TRIM: lift(([value]) => mapText(value, (text) => text.replace(/ +/g, " ").replace(/^ | $/g, ""))),
  CLEAN: lift(([value]) => mapText(value, (text) => text.replace(/[\x00-\x1f]/g, ""))),
  CONCATENATE: (args, ctx) => {
    let out = "";
    for (const arg of args) {
      const text = textOf(arg, ctx);
      if (isError(text)) return text;
      out += text;
    }
    return out;
  },
  CONCAT: (args, ctx) => {
    let out = "";
    let error = null;
    eachValue(args, ctx, (value) => {
      const text = toText(value);
      if (isError(text)) {
        error = text;
        return false;
      }
      out += text;
      return true;
    });
    return error || out;
  },
  TEXTJOIN: (args, ctx) => {
    const delimiter = textOf(args[0], ctx);
    if (isError(delimiter)) return delimiter;
    const ignoreEmpty = toBool(one(args[1], ctx));
    if (isError(ignoreEmpty)) return ignoreEmpty;
    const parts = [];
    let error = null;
    eachValue(args.slice(2), ctx, (value) => {
      const text = toText(value);
      if (isError(text)) {
        error = text;
        return false;
      }
      if (!(ignoreEmpty && text === "")) parts.push(text);
      return true;
    });
    return error || parts.join(delimiter);
  },
  TEXT: lift(([value, format], ctx) => {
    if (isError(value)) return value;
    const code = toText(format);
    if (isError(code)) return code;
    let input = blank(value) ? 0 : value;
    if (typeof input === "string") {
      const parsed = parseNumberText(input);
      if (parsed !== null) input = parsed;
    }
    if (typeof input === "boolean") return input ? "TRUE" : "FALSE";
    return formatValue(input, code, { date1904: !!ctx.date1904, formula: true }).text;
  }),
  FIXED: lift(([value, decimals = 2, noCommas = false]) => {
    const number = toNumber(value);
    if (isError(number)) return number;
    const places = toNumber(decimals === MISSING ? 2 : decimals);
    if (isError(places)) return places;
    const plain = toBool(noCommas === MISSING ? false : noCommas);
    if (isError(plain)) return plain;
    return fixedText(number, Math.trunc(places), !plain);
  }),
  VALUE: lift(([value]) => {
    if (isError(value)) return value;
    if (typeof value === "number") return value;
    if (blank(value)) return 0;
    if (typeof value === "boolean") return err(ERRORS.VALUE);
    const parsed = parseNumberText(value);
    return parsed === null ? err(ERRORS.VALUE) : parsed;
  }),
  NUMBERVALUE: lift(([value, decimal = ".", group = ","]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const dec = decimal === MISSING ? "." : String(toText(decimal))[0] || ".";
    const grp = group === MISSING ? "," : String(toText(group))[0] || ",";
    let source = text.replace(/\s/g, "");
    if (!source) return 0;
    let percent = 0;
    while (source.endsWith("%")) {
      percent += 1;
      source = source.slice(0, -1);
    }
    source = source.split(grp).join("");
    const parts = source.split(dec);
    if (parts.length > 2) return err(ERRORS.VALUE);
    const number = Number(parts.join("."));
    if (!/^[+-]?(\d*\.?\d*)(e[+-]?\d+)?$/i.test(parts.join(".")) || !Number.isFinite(number)) return err(ERRORS.VALUE);
    return number / 100 ** percent;
  }),
  FIND: lift(([needle, haystack, start = 1]) => {
    const find = toText(needle);
    if (isError(find)) return find;
    const text = toText(haystack);
    if (isError(text)) return text;
    const from = toNumber(start === MISSING ? 1 : start);
    if (isError(from)) return from;
    if (from < 1 || from > text.length + 1) return err(ERRORS.VALUE);
    const index = text.indexOf(find, Math.trunc(from) - 1);
    return index < 0 ? err(ERRORS.VALUE) : index + 1;
  }),
  SEARCH: lift(([needle, haystack, start = 1]) => {
    const find = toText(needle);
    if (isError(find)) return find;
    const text = toText(haystack);
    if (isError(text)) return text;
    const from = toNumber(start === MISSING ? 1 : start);
    if (isError(from)) return from;
    if (from < 1 || from > text.length + 1) return err(ERRORS.VALUE);
    if (find === "") return Math.trunc(from);
    const match = searchRegex(find).exec(text.slice(Math.trunc(from) - 1));
    return match ? match.index + Math.trunc(from) : err(ERRORS.VALUE);
  }),
  SUBSTITUTE: lift(([value, oldText, newText, instance]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const from = toText(oldText);
    if (isError(from)) return from;
    const to = toText(newText);
    if (isError(to)) return to;
    if (from === "") return text;
    if (instance === undefined || instance === MISSING) return text.split(from).join(to);
    const nth = toNumber(instance);
    if (isError(nth)) return nth;
    if (nth < 1) return err(ERRORS.VALUE);
    let index = -1;
    for (let i = 0; i < Math.trunc(nth); i += 1) {
      index = text.indexOf(from, index + 1);
      if (index < 0) return text;
    }
    return text.slice(0, index) + to + text.slice(index + from.length);
  }),
  REPLACE: lift(([value, start, count, newText]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const s = toNumber(start);
    if (isError(s)) return s;
    const n = toNumber(count);
    if (isError(n)) return n;
    const to = toText(newText);
    if (isError(to)) return to;
    if (s < 1 || n < 0) return err(ERRORS.VALUE);
    return text.slice(0, Math.trunc(s) - 1) + to + text.slice(Math.trunc(s) - 1 + Math.trunc(n));
  }),
  REPT: lift(([value, times]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const n = toNumber(times);
    if (isError(n)) return n;
    if (n < 0 || text.length * Math.trunc(n) > 32767) return err(ERRORS.VALUE);
    return text.repeat(Math.trunc(n));
  }),
  EXACT: lift(([a, b]) => {
    const x = toText(a);
    if (isError(x)) return x;
    const y = toText(b);
    if (isError(y)) return y;
    return x === y;
  }),
  // CHAR·CODE는 아래 "더한 함수"에 (한국어 엑셀처럼 CP949)
  UNICHAR: numbers((code) => {
    const n = Math.trunc(code);
    if (n < 1 || n > 0x10ffff || (n >= 0xd800 && n <= 0xdfff)) return err(ERRORS.VALUE);
    return String.fromCodePoint(n);
  }),
  UNICODE: lift(([value]) => {
    const text = toText(value);
    if (isError(text)) return text;
    return text ? text.codePointAt(0) : err(ERRORS.VALUE);
  }),
  T: lift(([value]) => (isError(value) ? value : typeof value === "string" ? value : "")),
  N: lift(([value]) => (isError(value) ? value : typeof value === "number" ? value : typeof value === "boolean" ? (value ? 1 : 0) : 0)),

  // ── 찾기·참조 ──
  VLOOKUP: (args, ctx) => tableLookup(args, ctx, false),
  HLOOKUP: (args, ctx) => tableLookup(args, ctx, true),
  MATCH: (args, ctx) => {
    const target = one(args[0], ctx);
    if (isError(target)) return target;
    const vector = lineValues(args[1], ctx);
    if (!vector) return err(ERRORS.NA);
    const type = given(args[2]) ? toNumber(one(args[2], ctx)) : 1;
    if (isError(type)) return type;
    let index;
    if (type === 0) index = exactIndex(vector, target);
    else index = approxIndex(vector.values, target, type < 0);
    return index < 0 ? err(ERRORS.NA) : index + 1;
  },
  XMATCH: (args, ctx) => {
    const target = one(args[0], ctx);
    if (isError(target)) return target;
    const vector = lineValues(args[1], ctx);
    if (!vector) return err(ERRORS.VALUE);
    const mode = given(args[2]) ? toNumber(one(args[2], ctx)) : 0;
    const search = given(args[3]) ? toNumber(one(args[3], ctx)) : 1;
    if (isError(mode)) return mode;
    if (isError(search)) return search;
    const index = xIndex(vector, target, mode, search);
    return index < 0 ? err(ERRORS.NA) : index + 1;
  },
  XLOOKUP: (args, ctx) => {
    const target = one(args[0], ctx);
    if (isError(target)) return target;
    const vector = lineValues(args[1], ctx);
    if (!vector) return err(ERRORS.VALUE);
    const mode = given(args[4]) ? toNumber(one(args[4], ctx)) : 0;
    const search = given(args[5]) ? toNumber(one(args[5], ctx)) : 1;
    if (isError(mode)) return mode;
    if (isError(search)) return search;
    const index = xIndex(vector, target, mode, search);
    if (index < 0) return given(args[3]) ? args[3] : err(ERRORS.NA);
    // 가로로 찾았으면 결과의 그 열, 세로로 찾았으면 그 행
    return sliceOf(args[2], index, vector.horizontal, ctx);
  },
  LOOKUP: (args, ctx) => {
    const target = one(args[0], ctx);
    if (isError(target)) return target;
    const lookup = args[1];
    let result = given(args[2]) ? args[2] : null;
    let vector = vectorOf(lookup, ctx);
    if (!vector) {
      // 두 방향 배열: 넓으면 첫 행에서 찾아 마지막 행, 아니면 첫 열에서 찾아 마지막 열
      const matrix = toMatrix(lookup, ctx);
      if (matrix.width > matrix.height) {
        vector = { values: matrix.rows[0], horizontal: true };
        result = result || new Matrix([matrix.rows[matrix.height - 1]]);
      } else {
        vector = { values: matrix.rows.map((row) => row[0]), horizontal: false };
        result = result || new Matrix(matrix.rows.map((row) => [row[matrix.width - 1]]));
      }
    }
    const index = approxIndex(vector.values, target);
    if (index < 0) return err(ERRORS.NA);
    const out = vectorOf(result || lookup, ctx);
    if (!out) return err(ERRORS.NA);
    return index < out.values.length ? out.values[index] : err(ERRORS.NA);
  },
  INDEX: (args, ctx) => {
    const source = args[0];
    const d = dims(source);
    let row = given(args[1]) ? toNumber(one(args[1], ctx)) : 0;
    let col = given(args[2]) ? toNumber(one(args[2], ctx)) : 0;
    if (isError(row)) return row;
    if (isError(col)) return col;
    row = Math.trunc(row);
    col = Math.trunc(col);
    // 한 줄짜리에 번호 하나면 그 줄을 따라 센다
    if (!given(args[2]) && d.rows === 1 && d.cols > 1) {
      col = row;
      row = 1;
    }
    if (row < 0 || col < 0 || row > d.rows || col > d.cols) return err(ERRORS.REF);
    if (source instanceof RangeRef) {
      const top = row ? source.top + row - 1 : source.top;
      const bottom = row ? top : source.bottom;
      const left = col ? source.left + col - 1 : source.left;
      const right = col ? left : source.right;
      return new RangeRef(source.sheet, top, left, bottom, right);
    }
    const matrix = toMatrix(source, ctx);
    if (row && col) return matrix.rows[row - 1][col - 1];
    if (row) return new Matrix([matrix.rows[row - 1]]);
    if (col) return new Matrix(matrix.rows.map((line) => [line[col - 1]]));
    return matrix;
  },
  ROW: (args, ctx) => (given(args[0]) ? (args[0] instanceof RangeRef ? args[0].top + 1 : err(ERRORS.VALUE)) : ctx.row + 1),
  COLUMN: (args, ctx) => (given(args[0]) ? (args[0] instanceof RangeRef ? args[0].left + 1 : err(ERRORS.VALUE)) : ctx.col + 1),
  ROWS: (args) => (isError(args[0]) ? args[0] : dims(args[0]).rows),
  COLUMNS: (args) => (isError(args[0]) ? args[0] : dims(args[0]).cols),
  ADDRESS: (args, ctx) => {
    const row = numberOf(args[0], ctx);
    if (isError(row)) return row;
    const col = numberOf(args[1], ctx);
    if (isError(col)) return col;
    const abs = given(args[2]) ? numberOf(args[2], ctx) : 1;
    const a1 = given(args[3]) ? toBool(one(args[3], ctx)) : true;
    if (isError(abs)) return abs;
    if (isError(a1)) return a1;
    const r = Math.trunc(row);
    const c = Math.trunc(col);
    if (r < 1 || c < 1 || abs < 1 || abs > 4) return err(ERRORS.VALUE);
    const rowAbs = abs === 1 || abs === 2;
    const colAbs = abs === 1 || abs === 3;
    const body = a1 ? `${colAbs ? "$" : ""}${colToName(c - 1)}${rowAbs ? "$" : ""}${r}` : `R${rowAbs ? r : `[${r}]`}C${colAbs ? c : `[${c}]`}`;
    if (!given(args[4])) return body;
    const sheet = textOf(args[4], ctx);
    if (isError(sheet)) return sheet;
    return `${quoteSheetName(sheet)}!${body}`;
  },

  // ── 날짜 ──
  DATE: (args, ctx) => {
    const year = numberOf(args[0], ctx);
    const month = numberOf(args[1], ctx);
    const day = numberOf(args[2], ctx);
    for (const value of [year, month, day]) if (isError(value)) return value;
    if (year < 0 || year >= 10000) return err(ERRORS.NUM);
    const serial = dateToSerial(Math.trunc(year), Math.trunc(month), Math.trunc(day), !!ctx.date1904);
    return serial < 0 ? err(ERRORS.NUM) : serial;
  },
  TIME: numbers((hour, minute, second) => {
    const total = Math.trunc(hour) * 3600 + Math.trunc(minute) * 60 + Math.trunc(second);
    if (total < 0) return err(ERRORS.NUM);
    return (total % 86400) / 86400;
  }),
  YEAR: (args, ctx) => datePart(args, ctx, (p) => p.year),
  MONTH: (args, ctx) => datePart(args, ctx, (p) => p.month),
  DAY: (args, ctx) => datePart(args, ctx, (p) => p.day),
  HOUR: (args, ctx) => timePart(args, ctx, (seconds) => Math.floor(seconds / 3600)),
  MINUTE: (args, ctx) => timePart(args, ctx, (seconds) => Math.floor((seconds % 3600) / 60)),
  SECOND: (args, ctx) => timePart(args, ctx, (seconds) => seconds % 60),
  TODAY: (_args, ctx) => Math.floor(jsDateToSerial(ctx.now ? ctx.now() : new Date(), !!ctx.date1904)),
  NOW: (_args, ctx) => jsDateToSerial(ctx.now ? ctx.now() : new Date(), !!ctx.date1904),
  WEEKDAY: (args, ctx) => {
    const serial = toSerial(args[0], ctx);
    if (isError(serial)) return serial;
    const type = given(args[1]) ? numberOf(args[1], ctx) : 1;
    if (isError(type)) return type;
    const w = dateParts(Math.floor(serial), ctx).weekday;
    const start = { 1: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6, 17: 0 }[type];
    if (type === 3) return (w + 6) % 7;
    if (start === undefined) return err(ERRORS.NUM);
    return ((w - start + 7) % 7) + 1;
  },
  WEEKNUM: (args, ctx) => {
    const serial = toSerial(args[0], ctx);
    if (isError(serial)) return serial;
    const type = given(args[1]) ? numberOf(args[1], ctx) : 1;
    if (isError(type)) return type;
    const day = Math.floor(serial);
    const p = dateParts(day, ctx);
    if (type === 21) {
      const isoDay = ((p.weekday + 6) % 7) + 1;
      const thursday = day - isoDay + 4;
      const year = dateParts(thursday, ctx).year;
      return Math.floor((thursday - dateToSerial(year, 1, 1, !!ctx.date1904)) / 7) + 1;
    }
    const start = { 1: 0, 17: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6 }[type];
    if (start === undefined) return err(ERRORS.NUM);
    const jan1 = dateToSerial(p.year, 1, 1, !!ctx.date1904);
    const offset = (dateParts(jan1, ctx).weekday - start + 7) % 7;
    return Math.floor((day - jan1 + offset) / 7) + 1;
  },
  EDATE: (args, ctx) => {
    const serial = toSerial(args[0], ctx);
    if (isError(serial)) return serial;
    const months = numberOf(args[1], ctx);
    if (isError(months)) return months;
    const result = addMonths(Math.floor(serial), Math.trunc(months), ctx);
    return result < 0 ? err(ERRORS.NUM) : result;
  },
  EOMONTH: (args, ctx) => {
    const serial = toSerial(args[0], ctx);
    if (isError(serial)) return serial;
    const months = numberOf(args[1], ctx);
    if (isError(months)) return months;
    const p = dateParts(Math.floor(serial), ctx);
    const result = dateToSerial(p.year, p.month + Math.trunc(months) + 1, 1, !!ctx.date1904) - 1;
    return result < 0 ? err(ERRORS.NUM) : result;
  },
  DATEDIF: (args, ctx) => {
    const start = toSerial(args[0], ctx);
    if (isError(start)) return start;
    const end = toSerial(args[1], ctx);
    if (isError(end)) return end;
    const unit = textOf(args[2], ctx);
    if (isError(unit)) return unit;
    const s = Math.floor(start);
    const e = Math.floor(end);
    if (s > e) return err(ERRORS.NUM);
    const a = dateParts(s, ctx);
    const b = dateParts(e, ctx);
    const before = b.month < a.month || (b.month === a.month && b.day < a.day);
    switch (unit.toUpperCase()) {
      case "Y":
        return b.year - a.year - (before ? 1 : 0);
      case "M":
        return (b.year - a.year) * 12 + b.month - a.month - (b.day < a.day ? 1 : 0);
      case "D":
        return e - s;
      case "MD": {
        if (b.day >= a.day) return b.day - a.day;
        const prevMonth = b.month === 1 ? 12 : b.month - 1;
        const prevYear = b.month === 1 ? b.year - 1 : b.year;
        return b.day + daysInMonth(prevYear, prevMonth, ctx) - a.day;
      }
      case "YM":
        return (((b.month - a.month - (b.day < a.day ? 1 : 0)) % 12) + 12) % 12;
      case "YD": {
        let anniversary = dateToSerial(b.year, a.month, a.day, !!ctx.date1904);
        if (anniversary > e) anniversary = dateToSerial(b.year - 1, a.month, a.day, !!ctx.date1904);
        return e - anniversary;
      }
      default:
        return err(ERRORS.NUM);
    }
  },
  DATEVALUE: lift(([value], ctx) => {
    if (isError(value)) return value;
    if (typeof value !== "string") return err(ERRORS.VALUE);
    const serial = parseDateText(value, !!ctx.date1904);
    return serial === null ? err(ERRORS.VALUE) : Math.floor(serial);
  }),
  TIMEVALUE: lift(([value], ctx) => {
    if (isError(value)) return value;
    if (typeof value !== "string") return err(ERRORS.VALUE);
    const serial = parseDateText(value, !!ctx.date1904);
    return serial === null ? err(ERRORS.VALUE) : clean15(serial - Math.floor(serial));
  }),
  DAYS: (args, ctx) => {
    const end = toSerial(args[0], ctx);
    if (isError(end)) return end;
    const start = toSerial(args[1], ctx);
    if (isError(start)) return start;
    return Math.trunc(end) - Math.trunc(start);
  },
  NETWORKDAYS: (args, ctx) => {
    const start = toSerial(args[0], ctx);
    if (isError(start)) return start;
    const end = toSerial(args[1], ctx);
    if (isError(end)) return end;
    const holidays = holidaySet(args[2], ctx);
    if (isError(holidays)) return holidays;
    const from = Math.floor(Math.min(start, end));
    const to = Math.floor(Math.max(start, end));
    let count = 0;
    for (let day = from; day <= to; day += 1) if (!isWeekend(day, ctx) && !holidays.has(day)) count += 1;
    return start <= end ? count : -count;
  },
  WORKDAY: (args, ctx) => {
    const start = toSerial(args[0], ctx);
    if (isError(start)) return start;
    const days = numberOf(args[1], ctx);
    if (isError(days)) return days;
    const holidays = holidaySet(args[2], ctx);
    if (isError(holidays)) return holidays;
    let day = Math.floor(start);
    let left = Math.trunc(days);
    const step = left < 0 ? -1 : 1;
    while (left !== 0) {
      day += step;
      if (day < 0) return err(ERRORS.NUM);
      if (!isWeekend(day, ctx) && !holidays.has(day)) left -= step;
    }
    return day;
  },
  YEARFRAC: (args, ctx) => {
    const first = toSerial(args[0], ctx);
    if (isError(first)) return first;
    const second = toSerial(args[1], ctx);
    if (isError(second)) return second;
    const basis = given(args[2]) ? Math.trunc(numberOf(args[2], ctx)) : 0;
    if (isError(basis)) return basis;
    if (basis < 0 || basis > 4) return err(ERRORS.NUM);
    const s = Math.floor(Math.min(first, second));
    const e = Math.floor(Math.max(first, second));
    const a = dateParts(s, ctx);
    const b = dateParts(e, ctx);
    if (basis === 0 || basis === 4) {
      let d1 = a.day;
      let d2 = b.day;
      if (basis === 0) {
        const lastFeb = (p) => p.month === 2 && p.day === daysInMonth(p.year, 2, ctx);
        if (lastFeb(a) && lastFeb(b)) d2 = 30;
        if (lastFeb(a)) d1 = 30;
        if (d2 === 31 && d1 >= 30) d2 = 30;
        if (d1 === 31) d1 = 30;
      } else {
        if (d1 === 31) d1 = 30;
        if (d2 === 31) d2 = 30;
      }
      return ((b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)) / 360;
    }
    if (basis === 2) return (e - s) / 360;
    if (basis === 3) return (e - s) / 365;
    const yearLength = (year) => dateToSerial(year + 1, 1, 1, !!ctx.date1904) - dateToSerial(year, 1, 1, !!ctx.date1904);
    if (a.year === b.year) return (e - s) / yearLength(a.year);
    const withinYear = b.year === a.year + 1 && (b.month < a.month || (b.month === a.month && b.day <= a.day));
    if (withinYear) {
      const leap = (a.year % 4 === 0 && a.month <= 2) || (b.year % 4 === 0 && (b.month > 2 || (b.month === 2 && b.day === 29)));
      return (e - s) / (leap ? 366 : 365);
    }
    let total = 0;
    for (let year = a.year; year <= b.year; year += 1) total += yearLength(year);
    return (e - s) / (total / (b.year - a.year + 1));
  },

  // ── 정보 ──
  ISBLANK: (args, ctx) => mapIs(args[0], ctx, (value) => value === null || value === undefined),
  ISNUMBER: (args, ctx) => mapIs(args[0], ctx, (value) => typeof value === "number"),
  ISTEXT: (args, ctx) => mapIs(args[0], ctx, (value) => typeof value === "string"),
  ISNONTEXT: (args, ctx) => mapIs(args[0], ctx, (value) => typeof value !== "string"),
  ISLOGICAL: (args, ctx) => mapIs(args[0], ctx, (value) => typeof value === "boolean"),
  ISERROR: (args, ctx) => mapIs(args[0], ctx, (value) => value instanceof FormulaError),
  ISERR: (args, ctx) => mapIs(args[0], ctx, (value) => value instanceof FormulaError && value.code !== ERRORS.NA),
  ISNA: (args, ctx) => mapIs(args[0], ctx, (value) => value instanceof FormulaError && value.code === ERRORS.NA),
  ISREF: (args) => args[0] instanceof RangeRef,
  ISEVEN: numbers((value) => Math.trunc(value) % 2 === 0),
  ISODD: numbers((value) => Math.abs(Math.trunc(value) % 2) === 1),
  NA: () => err(ERRORS.NA),

  // ── 재무 ──
  PMT: numbers((rate, nper, pv, future = 0, type = 0) => (nper === 0 ? err(ERRORS.NUM) : pmt(rate, nper, pv, future, type ? 1 : 0))),
  FV: numbers((rate, nper, payment, pv = 0, type = 0) => fv(rate, nper, payment, pv, type ? 1 : 0)),
  PV: numbers((rate, nper, payment, future = 0, type = 0) => {
    const t = type ? 1 : 0;
    if (rate === 0) return -(future + payment * nper);
    const factor = (1 + rate) ** nper;
    return -(future + (payment * (1 + rate * t) * (factor - 1)) / rate) / factor;
  }),
  NPER: numbers((rate, payment, pv, future = 0, type = 0) => {
    const t = type ? 1 : 0;
    if (rate === 0) return payment === 0 ? err(ERRORS.NUM) : -(pv + future) / payment;
    const numerator = payment * (1 + rate * t) - future * rate;
    const denominator = payment * (1 + rate * t) + pv * rate;
    if (numerator / denominator <= 0) return err(ERRORS.NUM);
    return Math.log(numerator / denominator) / Math.log(1 + rate);
  }),
  RATE: numbers((nper, payment, pv, future = 0, type = 0, guess = 0.1) => {
    const t = type ? 1 : 0;
    let rate = guess;
    const f = (r) => (Math.abs(r) < 1e-12 ? pv + payment * nper + future : pv * (1 + r) ** nper + (payment * (1 + r * t) * ((1 + r) ** nper - 1)) / r + future);
    for (let i = 0; i < 200; i += 1) {
      const value = f(rate);
      const delta = 1e-7;
      const slope = (f(rate + delta) - value) / delta;
      if (!Number.isFinite(slope) || slope === 0) return err(ERRORS.NUM);
      const next = rate - value / slope;
      if (!Number.isFinite(next)) return err(ERRORS.NUM);
      if (Math.abs(next - rate) < 1e-12) return next;
      rate = next;
    }
    return Math.abs(f(rate)) < 1e-6 ? rate : err(ERRORS.NUM);
  }),
  NPV: (args, ctx) => {
    const rate = numberOf(args[0], ctx);
    if (isError(rate)) return rate;
    const values = collectNumbers(args.slice(1), ctx);
    if (isError(values)) return values;
    return finite(values.reduce((total, value, index) => total + value / (1 + rate) ** (index + 1), 0));
  },
  IPMT: numbers((rate, per, nper, pv, future = 0, type = 0) => (per < 1 || per > nper ? err(ERRORS.NUM) : ipmt(rate, per, nper, pv, future, type ? 1 : 0))),
  PPMT: numbers((rate, per, nper, pv, future = 0, type = 0) =>
    per < 1 || per > nper ? err(ERRORS.NUM) : pmt(rate, nper, pv, future, type ? 1 : 0) - ipmt(rate, per, nper, pv, future, type ? 1 : 0)
  ),
};

// 같은 함수의 다른 이름
Object.assign(FUNCTIONS, {
  "MODE.SNGL": FUNCTIONS.MODE,
  "RANK.EQ": FUNCTIONS.RANK,
  "STDEV.S": FUNCTIONS.STDEV,
  "STDEV.P": FUNCTIONS.STDEVP,
  "VAR.S": FUNCTIONS.VAR,
  "VAR.P": FUNCTIONS.VARP,
  "CEILING.PRECISE": FUNCTIONS["CEILING.MATH"],
  "FLOOR.PRECISE": FUNCTIONS["FLOOR.MATH"],
});

// ── 더한 함수 (실제 파일에서 쓰는 것, 엑셀로 값을 맞춰 봄: scripts/excel-check.mjs) ──

/** 두 범위의 짝지은 숫자 (둘 다 숫자인 자리만). 크기가 다르면 #N/A */
const pairedNumbers = (a, b, ctx) => {
  if (isError(a)) return a;
  if (isError(b)) return b;
  const xs = toMatrix(a, ctx).rows.flat();
  const ys = toMatrix(b, ctx).rows.flat();
  if (xs.length !== ys.length) return err(ERRORS.NA);
  const outX = [];
  const outY = [];
  for (let i = 0; i < xs.length; i += 1) {
    if (xs[i] instanceof FormulaError) return xs[i];
    if (ys[i] instanceof FormulaError) return ys[i];
    if (typeof xs[i] === "number" && typeof ys[i] === "number") {
      outX.push(xs[i]);
      outY.push(ys[i]);
    }
  }
  return [outX, outY];
};

/** 짝지은 숫자의 합들: n, 평균, Σdx², Σdy², Σdxdy */
const pairStats = (xs, ys) => {
  const n = xs.length;
  const mx = mean(xs);
  const my = mean(ys);
  let sxx = 0;
  let syy = 0;
  let sxy = 0;
  for (let i = 0; i < n; i += 1) {
    const dx = xs[i] - mx;
    const dy = ys[i] - my;
    sxx += dx * dx;
    syy += dy * dy;
    sxy += dx * dy;
  }
  return { n, mx, my, sxx, syy, sxy };
};

/** (known_y, known_x)로 fn(통계) */
const regression = (fn) => (args, ctx) => {
  const pairs = pairedNumbers(args[1], args[0], ctx);
  if (isError(pairs)) return pairs;
  const [xs, ys] = pairs;
  if (!xs.length) return err(ERRORS.DIV0);
  const result = fn(pairStats(xs, ys), args, ctx);
  return typeof result === "number" ? finite(result) : result;
};

const pairwiseSum = (fn) => (args, ctx) => {
  const pairs = pairedNumbers(args[0], args[1], ctx);
  if (isError(pairs)) return pairs;
  const [xs, ys] = pairs;
  return finite(xs.reduce((total, x, i) => total + fn(x, ys[i]), 0));
};

const sortedNumbers = (arg, ctx) => {
  const values = collectNumbers([arg], ctx);
  return isError(values) ? values : [...values].sort((a, b) => a - b);
};

const percentileInc = (sorted, k) => {
  if (!sorted.length || k < 0 || k > 1) return err(ERRORS.NUM);
  const h = (sorted.length - 1) * k;
  const lo = Math.floor(h);
  return lo + 1 < sorted.length ? sorted[lo] + (h - lo) * (sorted[lo + 1] - sorted[lo]) : sorted[lo];
};

const percentileExc = (sorted, k) => {
  const n = sorted.length;
  if (!n || k <= 0 || k >= 1) return err(ERRORS.NUM);
  const h = (n + 1) * k - 1;
  if (h < 0 || h > n - 1) return err(ERRORS.NUM);
  const lo = Math.floor(h);
  return lo + 1 < n ? sorted[lo] + (h - lo) * (sorted[lo + 1] - sorted[lo]) : sorted[lo];
};

/** PERCENTRANK: 같은 값이 있으면 (작은 값 수)/(n-1), 없으면 이웃 사이를 잇고, 유효 자리(sig)에서 버린다 */
const percentRank = (sorted, x, sig, exclusive) => {
  const n = sorted.length;
  if (!n) return err(ERRORS.NUM);
  if (sig < 1) return err(ERRORS.NUM);
  if (x < sorted[0] || x > sorted[n - 1]) return err(ERRORS.NA);
  const below = (value) => sorted.filter((item) => item < value).length;
  const rank = (value) => (exclusive ? (below(value) + 1) / (n + 1) : n === 1 ? 1 : below(value) / (n - 1));
  let result;
  if (sorted.includes(x)) result = rank(x);
  else {
    let lower = sorted[0];
    let upper = sorted[n - 1];
    for (const value of sorted) {
      if (value < x) lower = value;
      else {
        upper = value;
        break;
      }
    }
    result = rank(lower) + ((x - lower) / (upper - lower)) * (rank(upper) - rank(lower));
  }
  const scale = 10 ** Math.trunc(sig);
  return Math.floor(clean15(result * scale)) / scale;
};

// 표준 정규 분포: 누적(Hart 5666 / West 2005, 배정밀도)과 역함수(Acklam + 한 번 다듬기)
const normalCdf = (x) => {
  const z = Math.abs(x);
  let cumulative;
  if (z > 37) cumulative = 0;
  else {
    const exponential = Math.exp((-z * z) / 2);
    if (z < 7.07106781186547) {
      let build = 3.52624965998911e-2 * z + 0.700383064443688;
      build = build * z + 6.37396220353165;
      build = build * z + 33.912866078383;
      build = build * z + 112.079291497871;
      build = build * z + 221.213596169931;
      build = build * z + 220.206867912376;
      cumulative = exponential * build;
      build = 8.83883476483184e-2 * z + 1.75566716318264;
      build = build * z + 16.064177579207;
      build = build * z + 86.7807322029461;
      build = build * z + 296.564248779674;
      build = build * z + 637.333633378831;
      build = build * z + 793.826512519948;
      build = build * z + 440.413735824752;
      cumulative /= build;
    } else {
      let build = z + 0.65;
      build = z + 4 / build;
      build = z + 3 / build;
      build = z + 2 / build;
      build = z + 1 / build;
      cumulative = exponential / build / 2.506628274631;
    }
  }
  return x > 0 ? 1 - cumulative : cumulative;
};
const normalPdf = (x) => Math.exp((-x * x) / 2) / Math.sqrt(2 * Math.PI);
const normalInv = (p) => {
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const low = 0.02425;
  let x;
  if (p < low) {
    const q = Math.sqrt(-2 * Math.log(p));
    x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
  } else if (p <= 1 - low) {
    const q = p - 0.5;
    const r = q * q;
    x = ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1);
  } else {
    const q = Math.sqrt(-2 * Math.log(1 - p));
    x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
  }
  for (let i = 0; i < 2; i += 1) {
    const e = normalCdf(x) - p;
    const u = e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2);
    x -= u / (1 + (x * u) / 2);
  }
  return x;
};

/** 주말 지정 (NETWORKDAYS.INTL·WORKDAY.INTL): 1~7 이틀, 11~17 하루, "0000011"(월~일, 1이 쉬는 날) → 요일(0=일)별 쉬는 날인지 */
const weekendMask = (value, ctx) => {
  const v = given(value) ? one(value, ctx) : 1;
  if (isError(v)) return v;
  if (typeof v === "string") {
    if (!/^[01]{7}$/.test(v)) return err(ERRORS.VALUE);
    // 글은 월요일부터
    return [6, 0, 1, 2, 3, 4, 5].map((index) => v[index] === "1");
  }
  const n = toNumber(v);
  if (isError(n)) return n;
  const code = Math.trunc(n);
  const mask = [false, false, false, false, false, false, false];
  if (code >= 1 && code <= 7) {
    // 1: 토·일, 2: 일·월, … 7: 금·토
    const first = (code + 5) % 7;
    mask[first] = true;
    mask[(first + 1) % 7] = true;
    return mask;
  }
  if (code >= 11 && code <= 17) {
    mask[(code - 11) % 7] = true;
    return mask;
  }
  return err(ERRORS.NUM);
};

// CP949(한국어 윈도우의 ANSI 코드)로 본 글: CODE·CHAR·…B 함수는 한국어 엑셀에서 이 코드로 셈한다
const ansiBytes = (text) => {
  const bytes = [];
  for (const ch of String(text)) {
    for (let i = 0; i < ch.length; i += 1) {
      const unit = ch[i];
      const code = unit.charCodeAt(0);
      if (code < 0x80) bytes.push({ ch: unit, size: 1 });
      else if (ch.length === 1 && cp949Code(unit) !== undefined) bytes.push({ ch: unit, size: 2 });
      else bytes.push({ ch: unit, size: 1 }); // CP949에 없는 글자는 엑셀이 '?' 한 바이트로 센다
    }
  }
  return bytes;
};
/** 바이트 [start, start+length) 안의 글 (반만 걸친 두 바이트 글자는 빈칸) */
const sliceBytes = (text, start, length) => {
  let at = 0;
  let out = "";
  const end = start + length;
  for (const item of ansiBytes(text)) {
    const from = at;
    const to = at + item.size;
    at = to;
    if (to <= start || from >= end) continue;
    out += from >= start && to <= end ? item.ch : " ";
  }
  return out;
};
const byteLength = (text) => ansiBytes(text).reduce((total, item) => total + item.size, 0);
/** 글자 자리(0부터) → 바이트 자리(0부터) */
const bytePosition = (text, charIndex) => ansiBytes(String(text).slice(0, charIndex)).reduce((total, item) => total + item.size, 0);
const charPositionOfByte = (text, byteIndex) => {
  let at = 0;
  const units = ansiBytes(text);
  for (let i = 0; i < units.length; i += 1) {
    if (at >= byteIndex) return i;
    at += units[i].size;
  }
  return units.length;
};

// NUMBERSTRING: 한국어 엑셀의 숫자 → 한글·한자 읽기 (엑셀로 맞춰 봄)
const HANGUL_DIGITS = ["영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"];
// 엑셀은 CP949 한자 영역의 호환 한자(零 U+F9B2, 參 U+F96B, 六 U+F9D1, 拾 U+F973)를 쓴다
const HANJA_DIGITS = ["零", "壹", "貳", "參", "四", "伍", "六", "七", "八", "九"];
const numberString = (value, type) => {
  // 엑셀처럼 15자리까지만 (그 밑은 0)
  const rounded = Number(value.toPrecision(15));
  let digitsText = "0";
  if (rounded >= 1) {
    const [mantissa, exponent] = rounded.toExponential(14).split("e");
    digitsText = mantissa.replace(".", "").padEnd(Number(exponent) + 1, "0").slice(0, Number(exponent) + 1);
  }
  if (type === 3) return [...digitsText].map((d) => HANGUL_DIGITS[d]).join("");
  const names = type === 2 ? HANJA_DIGITS : HANGUL_DIGITS;
  const small = type === 2 ? ["", "拾", "百", "阡"] : ["", "십", "백", "천"];
  const big = type === 2 ? ["", "萬", "億", "兆"] : ["", "만", "억", "조"];
  if (/^0+$/.test(digitsText)) return names[0];
  const groupText = (group) => {
    let out = "";
    const padded = group.padStart(4, "0");
    for (let i = 0; i < 4; i += 1) {
      const d = Number(padded[i]);
      if (d) out += names[d] + small[3 - i];
    }
    return out;
  };
  // 조 위(앞의 남은 자리)는 4자리가 넘으면 한 자리씩 읽는다
  const lowDigits = digitsText.slice(-12).padStart(12, "0");
  const high = digitsText.length > 12 ? digitsText.slice(0, -12) : "";
  let out = "";
  if (high) out += (high.length > 4 ? [...high].map((d) => names[d]).join("") : groupText(high)) + big[3];
  for (let g = 0; g < 3; g += 1) {
    const group = lowDigits.slice(g * 4, g * 4 + 4);
    if (Number(group)) out += groupText(group) + big[2 - g];
  }
  return out;
};

/** INDIRECT의 R1C1 글 → 범위 (상대 R[1]C[-1]는 수식 칸 기준) */
const parseR1C1 = (text, ctx) => {
  const part = /^R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?$/i;
  const pieces = text.split(":");
  if (pieces.length > 2) return null;
  const points = [];
  for (const piece of pieces) {
    const match = part.exec(piece);
    if (!match) return null;
    const axis = (token, base) => (token === undefined ? base : token.startsWith("[") ? base + Number(token.slice(1, -1)) : Number(token) - 1);
    points.push({ row: axis(match[1], ctx.row), col: axis(match[2], ctx.col) });
  }
  const [a, b = a] = points;
  if ([a.row, b.row].some((r) => r < 0 || r >= MAX_ROWS) || [a.col, b.col].some((c) => c < 0 || c >= MAX_COLS)) return null;
  return { top: Math.min(a.row, b.row), left: Math.min(a.col, b.col), bottom: Math.max(a.row, b.row), right: Math.max(a.col, b.col) };
};

/** 재무: 현금 흐름 목록 */
const cashFlows = (arg, ctx) => {
  const values = collectNumbers([arg], ctx);
  return values;
};

const npvAt = (rate, values) => values.reduce((total, value, index) => total + value / (1 + rate) ** index, 0);

const solveRate = (f, guess) => {
  let rate = guess;
  for (let i = 0; i < 100; i += 1) {
    const value = f(rate);
    const delta = Math.max(1e-7, Math.abs(rate) * 1e-7);
    const slope = (f(rate + delta) - value) / delta;
    if (!Number.isFinite(slope) || slope === 0) return err(ERRORS.NUM);
    const next = rate - value / slope;
    if (!Number.isFinite(next) || next <= -1) return err(ERRORS.NUM);
    if (Math.abs(next - rate) < 1e-10) return next;
    rate = next;
  }
  return Math.abs(f(rate)) < 1e-6 ? rate : err(ERRORS.NUM);
};

const daysOf = (serial, ctx) => dateParts(Math.floor(serial), ctx);

Object.assign(FUNCTIONS, {
  // ── 수학·삼각 ──
  SUMSQ: withNumbers((values) => values.reduce((total, value) => total + value * value, 0)),
  SUMXMY2: pairwiseSum((x, y) => (x - y) ** 2),
  SUMX2MY2: pairwiseSum((x, y) => x * x - y * y),
  SUMX2PY2: pairwiseSum((x, y) => x * x + y * y),
  SIN: numbers((x) => Math.sin(x)),
  COS: numbers((x) => Math.cos(x)),
  TAN: numbers((x) => Math.tan(x)),
  ASIN: numbers((x) => (x < -1 || x > 1 ? err(ERRORS.NUM) : Math.asin(x))),
  ACOS: numbers((x) => (x < -1 || x > 1 ? err(ERRORS.NUM) : Math.acos(x))),
  ATAN: numbers((x) => Math.atan(x)),
  ATAN2: numbers((x, y) => (x === 0 && y === 0 ? err(ERRORS.DIV0) : Math.atan2(y, x))),
  SINH: numbers((x) => Math.sinh(x)),
  COSH: numbers((x) => Math.cosh(x)),
  TANH: numbers((x) => Math.tanh(x)),
  RADIANS: numbers((x) => (x * Math.PI) / 180),
  DEGREES: numbers((x) => (x * 180) / Math.PI),
  SQRTPI: numbers((x) => (x < 0 ? err(ERRORS.NUM) : Math.sqrt(x * Math.PI))),
  COMBIN: numbers((n, k) => {
    const a = Math.trunc(n);
    const b = Math.trunc(k);
    if (a < 0 || b < 0 || a < b) return err(ERRORS.NUM);
    let result = 1;
    for (let i = 1; i <= b; i += 1) result = (result * (a - b + i)) / i;
    return Math.round(result);
  }),
  PERMUT: numbers((n, k) => {
    const a = Math.trunc(n);
    const b = Math.trunc(k);
    if (a < 0 || b < 0 || a < b) return err(ERRORS.NUM);
    let result = 1;
    for (let i = 0; i < b; i += 1) result *= a - i;
    return result;
  }),

  // ── 통계 ──
  SLOPE: regression(({ n, sxx, sxy }) => (n < 2 || sxx === 0 ? err(ERRORS.DIV0) : sxy / sxx)),
  INTERCEPT: regression(({ n, mx, my, sxx, sxy }) => (n < 2 || sxx === 0 ? err(ERRORS.DIV0) : my - (sxy / sxx) * mx)),
  RSQ: regression(({ n, sxx, syy, sxy }) => (n < 2 || sxx === 0 || syy === 0 ? err(ERRORS.DIV0) : (sxy * sxy) / (sxx * syy))),
  STEYX: regression(({ n, sxx, syy, sxy }) => (n < 3 || sxx === 0 ? err(ERRORS.DIV0) : Math.sqrt(Math.max(0, syy - (sxy * sxy) / sxx) / (n - 2)))),
  CORREL: (args, ctx) => {
    const pairs = pairedNumbers(args[0], args[1], ctx);
    if (isError(pairs)) return pairs;
    const [xs, ys] = pairs;
    if (xs.length < 2) return err(ERRORS.DIV0);
    const { sxx, syy, sxy } = pairStats(xs, ys);
    return sxx === 0 || syy === 0 ? err(ERRORS.DIV0) : finite(sxy / Math.sqrt(sxx * syy));
  },
  COVAR: (args, ctx) => {
    const pairs = pairedNumbers(args[0], args[1], ctx);
    if (isError(pairs)) return pairs;
    const [xs, ys] = pairs;
    return xs.length ? finite(pairStats(xs, ys).sxy / xs.length) : err(ERRORS.DIV0);
  },
  "COVARIANCE.S": (args, ctx) => {
    const pairs = pairedNumbers(args[0], args[1], ctx);
    if (isError(pairs)) return pairs;
    const [xs, ys] = pairs;
    return xs.length >= 2 ? finite(pairStats(xs, ys).sxy / (xs.length - 1)) : err(ERRORS.DIV0);
  },
  FORECAST: (args, ctx) => {
    const x = numberOf(args[0], ctx);
    if (isError(x)) return x;
    const pairs = pairedNumbers(args[2], args[1], ctx);
    if (isError(pairs)) return pairs;
    const [xs, ys] = pairs;
    if (xs.length < 1) return err(ERRORS.DIV0);
    const { mx, my, sxx, sxy } = pairStats(xs, ys);
    if (sxx === 0) return err(ERRORS.DIV0);
    return finite(my + (sxy / sxx) * (x - mx));
  },
  "PERCENTILE.INC": (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const k = numberOf(args[1], ctx);
    return isError(k) ? k : percentileInc(sorted, k);
  },
  "PERCENTILE.EXC": (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const k = numberOf(args[1], ctx);
    return isError(k) ? k : percentileExc(sorted, k);
  },
  "QUARTILE.INC": (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const q = numberOf(args[1], ctx);
    if (isError(q)) return q;
    const quart = Math.trunc(q);
    return quart < 0 || quart > 4 ? err(ERRORS.NUM) : percentileInc(sorted, quart / 4);
  },
  "QUARTILE.EXC": (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const q = numberOf(args[1], ctx);
    if (isError(q)) return q;
    const quart = Math.trunc(q);
    return quart <= 0 || quart >= 4 ? err(ERRORS.NUM) : percentileExc(sorted, quart / 4);
  },
  "PERCENTRANK.INC": (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const x = numberOf(args[1], ctx);
    if (isError(x)) return x;
    const sig = given(args[2]) ? numberOf(args[2], ctx) : 3;
    return isError(sig) ? sig : percentRank(sorted, x, sig, false);
  },
  "PERCENTRANK.EXC": (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const x = numberOf(args[1], ctx);
    if (isError(x)) return x;
    const sig = given(args[2]) ? numberOf(args[2], ctx) : 3;
    return isError(sig) ? sig : percentRank(sorted, x, sig, true);
  },
  GEOMEAN: withNumbers((values) => (!values.length || values.some((v) => v <= 0) ? err(ERRORS.NUM) : Math.exp(mean(values.map(Math.log))))),
  HARMEAN: withNumbers((values) => (!values.length || values.some((v) => v <= 0) ? err(ERRORS.NUM) : values.length / values.reduce((total, v) => total + 1 / v, 0))),
  AVEDEV: withNumbers((values) => {
    if (!values.length) return err(ERRORS.NUM);
    const m = mean(values);
    return mean(values.map((v) => Math.abs(v - m)));
  }),
  DEVSQ: withNumbers((values) => {
    if (!values.length) return err(ERRORS.NUM);
    const m = mean(values);
    return values.reduce((total, v) => total + (v - m) ** 2, 0);
  }),
  TRIMMEAN: (args, ctx) => {
    const sorted = sortedNumbers(args[0], ctx);
    if (isError(sorted)) return sorted;
    const percent = numberOf(args[1], ctx);
    if (isError(percent)) return percent;
    if (percent < 0 || percent >= 1 || !sorted.length) return err(ERRORS.NUM);
    let cut = Math.floor(sorted.length * percent);
    if (cut % 2) cut -= 1;
    const kept = sorted.slice(cut / 2, sorted.length - cut / 2);
    return kept.length ? mean(kept) : err(ERRORS.NUM);
  },
  SKEW: withNumbers((values) => {
    const n = values.length;
    if (n < 3) return err(ERRORS.DIV0);
    const m = mean(values);
    const s = Math.sqrt(variance(values, true));
    if (s === 0) return err(ERRORS.DIV0);
    return (n / ((n - 1) * (n - 2))) * values.reduce((total, v) => total + ((v - m) / s) ** 3, 0);
  }),
  KURT: withNumbers((values) => {
    const n = values.length;
    if (n < 4) return err(ERRORS.DIV0);
    const m = mean(values);
    const s = Math.sqrt(variance(values, true));
    if (s === 0) return err(ERRORS.DIV0);
    const sum4 = values.reduce((total, v) => total + ((v - m) / s) ** 4, 0);
    return ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * sum4 - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
  }),
  STANDARDIZE: numbers((x, m, s) => (s <= 0 ? err(ERRORS.NUM) : (x - m) / s)),
  "NORM.S.DIST": (args, ctx) => {
    const z = numberOf(args[0], ctx);
    if (isError(z)) return z;
    const cumulative = toBool(one(args[1], ctx));
    if (isError(cumulative)) return cumulative;
    return cumulative ? normalCdf(z) : normalPdf(z);
  },
  NORMSDIST: numbers((z) => normalCdf(z)),
  "NORM.DIST": (args, ctx) => {
    const [x, m, s] = [0, 1, 2].map((i) => numberOf(args[i], ctx));
    for (const value of [x, m, s]) if (isError(value)) return value;
    const cumulative = toBool(one(args[3], ctx));
    if (isError(cumulative)) return cumulative;
    if (s <= 0) return err(ERRORS.NUM);
    return cumulative ? normalCdf((x - m) / s) : normalPdf((x - m) / s) / s;
  },
  "NORM.S.INV": numbers((p) => (p <= 0 || p >= 1 ? err(ERRORS.NUM) : normalInv(p))),
  "NORM.INV": numbers((p, m, s) => (p <= 0 || p >= 1 || s <= 0 ? err(ERRORS.NUM) : m + s * normalInv(p))),

  // ── 찾기·참조 ──
  INDIRECT: (args, ctx) => {
    const text = textOf(args[0], ctx);
    if (isError(text)) return text;
    const a1 = given(args[1]) ? toBool(one(args[1], ctx)) : true;
    if (isError(a1)) return a1;
    const source = text.trim();
    // 다른 파일 참조([책]시트!A1)는 다루지 않는다 (R1C1의 R[1]C[-1]는 괜찮다)
    if (!source || (a1 && /[[\]]/.test(source)) || /^\[|\]\S*!/.test(source)) return err(ERRORS.REF);
    let sheetName = null;
    let body = source;
    const bang = source.lastIndexOf("!");
    if (bang >= 0) {
      const prefix = source.slice(0, bang);
      body = source.slice(bang + 1);
      sheetName = /^'.*'$/.test(prefix) ? prefix.slice(1, -1).replace(/''/g, "'") : prefix;
    }
    const sheet = sheetName === null ? ctx.sheet : ctx.resolveSheet ? ctx.resolveSheet(sheetName) : sheetName;
    if (!sheet) return err(ERRORS.REF);
    const range = a1 ? parseRangeA1(body.replace(/\$/g, "")) : parseR1C1(body, ctx);
    if (range) return new RangeRef(sheet, range.top, range.left, range.bottom, range.right, range.top === 0 && range.bottom >= MAX_ROWS - 1 ? "col" : range.left === 0 && range.right >= MAX_COLS - 1 ? "row" : null);
    // 정의된 이름
    if (a1 && bang < 0 && ctx.name) {
      const ast = ctx.name(body, ctx.sheet);
      if (ast) {
        const value = ctx.evaluate ? ctx.evaluate(ast) : null;
        if (value instanceof RangeRef) return value;
      }
    }
    return err(ERRORS.REF);
  },
  OFFSET: (args, ctx) => {
    const base = args[0];
    if (isError(base)) return base;
    if (!(base instanceof RangeRef)) return err(ERRORS.VALUE);
    const rows = numberOf(args[1], ctx);
    const cols = numberOf(args[2], ctx);
    for (const value of [rows, cols]) if (isError(value)) return value;
    const height = given(args[3]) ? numberOf(args[3], ctx) : base.rows;
    const width = given(args[4]) ? numberOf(args[4], ctx) : base.cols;
    for (const value of [height, width]) if (isError(value)) return value;
    const h = Math.trunc(height);
    const w = Math.trunc(width);
    if (h === 0 || w === 0) return err(ERRORS.REF);
    let top = base.top + Math.trunc(rows);
    let left = base.left + Math.trunc(cols);
    // 높이·너비가 음수면 위·왼쪽으로 넓힌다
    let bottom = top + h - 1;
    let right = left + w - 1;
    if (h < 0) [top, bottom] = [top + h + 1, top];
    if (w < 0) [left, right] = [left + w + 1, left];
    if (top < 0 || left < 0 || bottom >= MAX_ROWS || right >= MAX_COLS) return err(ERRORS.REF);
    return new RangeRef(base.sheet, top, left, bottom, right);
  },
  TRANSPOSE: (args, ctx) => {
    if (isError(args[0])) return args[0];
    const matrix = toMatrix(args[0], ctx);
    return new Matrix(Array.from({ length: matrix.width }, (_, c) => matrix.rows.map((row) => row[c])));
  },
  MMULT: (args, ctx) => {
    const a = toMatrix(args[0], ctx);
    const b = toMatrix(args[1], ctx);
    if (a.width !== b.height) return err(ERRORS.VALUE);
    const rows = [];
    for (let r = 0; r < a.height; r += 1) {
      const line = [];
      for (let c = 0; c < b.width; c += 1) {
        let total = 0;
        for (let k = 0; k < a.width; k += 1) {
          const x = a.rows[r][k];
          const y = b.rows[k][c];
          if (x instanceof FormulaError) return x;
          if (y instanceof FormulaError) return y;
          if (typeof x !== "number" || typeof y !== "number") return err(ERRORS.VALUE);
          total += x * y;
        }
        line.push(total);
      }
      rows.push(line);
    }
    return new Matrix(rows);
  },
  HYPERLINK: (args, ctx) => {
    const link = one(args[0], ctx);
    if (isError(link)) return link;
    if (given(args[1])) {
      const friendly = one(args[1], ctx);
      return friendly === null || friendly === undefined ? 0 : friendly;
    }
    return toText(link);
  },
  FORMULATEXT: (args, ctx) => {
    if (!(args[0] instanceof RangeRef)) return err(ERRORS.NA);
    const formula = ctx.formula?.(args[0].sheet, args[0].top, args[0].left);
    return formula ? `=${formula}` : err(ERRORS.NA);
  },
  ISFORMULA: (args, ctx) => (args[0] instanceof RangeRef ? !!ctx.formula?.(args[0].sheet, args[0].top, args[0].left) : err(ERRORS.VALUE)),

  // ── 정보 ──
  TYPE: (args, ctx) => {
    const value = args[0];
    if (value instanceof Matrix || (value instanceof RangeRef && (value.rows > 1 || value.cols > 1))) return 64;
    const single = value instanceof RangeRef ? one(value, ctx) : value;
    if (single instanceof FormulaError) return 16;
    if (typeof single === "boolean") return 4;
    if (typeof single === "string") return 2;
    return 1;
  },
  "ERROR.TYPE": (args, ctx) => {
    const value = one(args[0], ctx);
    const codes = { "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7, "#GETTING_DATA": 8 };
    return value instanceof FormulaError && codes[value.code] ? codes[value.code] : err(ERRORS.NA);
  },

  // ── 글 (한국어 엑셀: CP949 바이트로 센다) ──
  CODE: lift(([value]) => {
    const text = toText(value);
    if (isError(text)) return text;
    if (!text) return err(ERRORS.VALUE);
    const ch = text[0];
    const code = ch.charCodeAt(0);
    if (code < 0x80) return code;
    return cp949Code(ch) ?? 63;
  }),
  CHAR: numbers((value) => {
    const code = Math.trunc(value);
    if (code < 1) return err(ERRORS.VALUE);
    if (code < 0x80) return String.fromCharCode(code);
    if (code < 0x100) return code === 0x80 ? "\u0080" : " ";
    const ch = cp949Char(code);
    return ch ?? err(ERRORS.VALUE);
  }),
  LENB: lift(([value]) => {
    const text = toText(value);
    return isError(text) ? text : byteLength(text);
  }),
  LEFTB: lift(([value, count = 1]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const n = toNumber(count === MISSING ? 1 : count);
    if (isError(n)) return n;
    return n < 0 ? err(ERRORS.VALUE) : sliceBytes(text, 0, Math.trunc(n));
  }),
  RIGHTB: lift(([value, count = 1]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const n = toNumber(count === MISSING ? 1 : count);
    if (isError(n)) return n;
    if (n < 0) return err(ERRORS.VALUE);
    const total = byteLength(text);
    const take = Math.min(total, Math.trunc(n));
    return sliceBytes(text, total - take, take);
  }),
  MIDB: lift(([value, start, count]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const s = toNumber(start);
    if (isError(s)) return s;
    const n = toNumber(count);
    if (isError(n)) return n;
    if (s < 1 || n < 0) return err(ERRORS.VALUE);
    return sliceBytes(text, Math.trunc(s) - 1, Math.trunc(n));
  }),
  FINDB: lift(([needle, haystack, start = 1]) => {
    const found = FUNCTIONS.FIND([needle, haystack, start === MISSING ? 1 : start], {});
    if (isError(found)) return found;
    return bytePosition(toText(haystack), found - 1) + 1;
  }),
  SEARCHB: lift(([needle, haystack, start = 1]) => {
    const found = FUNCTIONS.SEARCH([needle, haystack, start === MISSING ? 1 : start], {});
    if (isError(found)) return found;
    return bytePosition(toText(haystack), found - 1) + 1;
  }),
  REPLACEB: lift(([value, start, count, newText]) => {
    const text = toText(value);
    if (isError(text)) return text;
    const s = toNumber(start);
    const n = toNumber(count);
    const to = toText(newText);
    for (const item of [s, n, to]) if (isError(item)) return item;
    if (s < 1 || n < 0) return err(ERRORS.VALUE);
    const from = charPositionOfByte(text, Math.trunc(s) - 1);
    const end = charPositionOfByte(text, Math.trunc(s) - 1 + Math.trunc(n));
    return text.slice(0, from) + to + text.slice(end);
  }),
  NUMBERSTRING: (args, ctx) => {
    const value = numberOf(args[0], ctx);
    if (isError(value)) return value;
    const type = numberOf(args[1], ctx);
    if (isError(type)) return type;
    const kind = Math.trunc(type);
    if (value < 0 || kind < 1 || kind > 3) return err(ERRORS.NUM);
    return numberString(round(value, 0), kind);
  },
  DATESTRING: (args, ctx) => {
    const serial = toSerial(args[0], ctx);
    if (isError(serial)) return serial.code === ERRORS.NUM ? err(ERRORS.VALUE) : serial;
    const p = dateParts(Math.floor(serial), ctx);
    const two = (n) => String(n % 100).padStart(2, "0");
    return `${two(p.year)}년${two(p.month)}월${two(p.day)}일`;
  },
  TEXTBEFORE: (args, ctx) => textAround(args, ctx, true),
  TEXTAFTER: (args, ctx) => textAround(args, ctx, false),

  // ── 날짜 ──
  DAYS360: (args, ctx) => {
    const start = toSerial(args[0], ctx);
    if (isError(start)) return start;
    const end = toSerial(args[1], ctx);
    if (isError(end)) return end;
    const european = given(args[2]) ? toBool(one(args[2], ctx)) : false;
    if (isError(european)) return european;
    const a = daysOf(start, ctx);
    const b = daysOf(end, ctx);
    let d1 = a.day;
    let d2 = b.day;
    let m2 = b.month;
    let y2 = b.year;
    if (european) {
      if (d1 === 31) d1 = 30;
      if (d2 === 31) d2 = 30;
    } else {
      const lastFeb = a.month === 2 && a.day === daysInMonth(a.year, 2, ctx);
      if (d1 === 31 || lastFeb) d1 = 30;
      if (d2 === 31) {
        if (d1 < 30) {
          d2 = 1;
          m2 += 1;
          if (m2 > 12) {
            m2 = 1;
            y2 += 1;
          }
        } else d2 = 30;
      }
    }
    return (y2 - a.year) * 360 + (m2 - a.month) * 30 + (d2 - d1);
  },
  ISOWEEKNUM: (args, ctx) => FUNCTIONS.WEEKNUM([args[0], 21], ctx),
  "NETWORKDAYS.INTL": (args, ctx) => {
    const start = toSerial(args[0], ctx);
    if (isError(start)) return start;
    const end = toSerial(args[1], ctx);
    if (isError(end)) return end;
    const mask = weekendMask(args[2], ctx);
    if (isError(mask)) return mask;
    const holidays = holidaySet(args[3], ctx);
    if (isError(holidays)) return holidays;
    const from = Math.floor(Math.min(start, end));
    const to = Math.floor(Math.max(start, end));
    let count = 0;
    for (let day = from; day <= to; day += 1) if (!mask[dateParts(day, ctx).weekday] && !holidays.has(day)) count += 1;
    return start <= end ? count : -count;
  },
  "WORKDAY.INTL": (args, ctx) => {
    const start = toSerial(args[0], ctx);
    if (isError(start)) return start;
    const days = numberOf(args[1], ctx);
    if (isError(days)) return days;
    const mask = weekendMask(args[2], ctx);
    if (isError(mask)) return mask;
    if (mask.every(Boolean)) return err(ERRORS.VALUE);
    const holidays = holidaySet(args[3], ctx);
    if (isError(holidays)) return holidays;
    let day = Math.floor(start);
    let left = Math.trunc(days);
    const step = left < 0 ? -1 : 1;
    while (left !== 0) {
      day += step;
      if (day < 0) return err(ERRORS.NUM);
      if (!mask[dateParts(day, ctx).weekday] && !holidays.has(day)) left -= step;
    }
    return day;
  },

  // ── 재무 ──
  IRR: (args, ctx) => {
    const values = cashFlows(args[0], ctx);
    if (isError(values)) return values;
    if (!values.some((v) => v > 0) || !values.some((v) => v < 0)) return err(ERRORS.NUM);
    const guess = given(args[1]) ? numberOf(args[1], ctx) : 0.1;
    if (isError(guess)) return guess;
    return solveRate((rate) => npvAt(rate, values), guess);
  },
  XNPV: (args, ctx) => {
    const rate = numberOf(args[0], ctx);
    if (isError(rate)) return rate;
    const pairs = pairedNumbers(args[1], args[2], ctx);
    if (isError(pairs)) return pairs;
    const [values, dates] = pairs;
    if (!values.length) return err(ERRORS.NUM);
    return finite(values.reduce((total, v, i) => total + v / (1 + rate) ** ((Math.floor(dates[i]) - Math.floor(dates[0])) / 365), 0));
  },
  XIRR: (args, ctx) => {
    const pairs = pairedNumbers(args[0], args[1], ctx);
    if (isError(pairs)) return pairs;
    const [values, dates] = pairs;
    if (!values.some((v) => v > 0) || !values.some((v) => v < 0)) return err(ERRORS.NUM);
    const guess = given(args[2]) ? numberOf(args[2], ctx) : 0.1;
    if (isError(guess)) return guess;
    const d0 = Math.floor(dates[0]);
    return solveRate((rate) => values.reduce((total, v, i) => total + v / (1 + rate) ** ((Math.floor(dates[i]) - d0) / 365), 0), guess);
  },
  MIRR: (args, ctx) => {
    const values = cashFlows(args[0], ctx);
    if (isError(values)) return values;
    const finance = numberOf(args[1], ctx);
    const reinvest = numberOf(args[2], ctx);
    for (const value of [finance, reinvest]) if (isError(value)) return value;
    const n = values.length;
    const positive = values.reduce((total, v, i) => total + (v > 0 ? v * (1 + reinvest) ** (n - 1 - i) : 0), 0);
    const negative = values.reduce((total, v, i) => total + (v < 0 ? v / (1 + finance) ** i : 0), 0);
    if (!positive || !negative) return err(ERRORS.DIV0);
    return finite((-positive / negative) ** (1 / (n - 1)) - 1);
  },
  SLN: numbers((cost, salvage, life) => (life === 0 ? err(ERRORS.DIV0) : (cost - salvage) / life)),
  SYD: numbers((cost, salvage, life, per) => (life <= 0 || per <= 0 || per > life ? err(ERRORS.NUM) : ((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1)))),
  EFFECT: numbers((nominal, periods) => {
    const n = Math.trunc(periods);
    return nominal <= 0 || n < 1 ? err(ERRORS.NUM) : (1 + nominal / n) ** n - 1;
  }),
  NOMINAL: numbers((effect, periods) => {
    const n = Math.trunc(periods);
    return effect <= 0 || n < 1 ? err(ERRORS.NUM) : n * ((1 + effect) ** (1 / n) - 1);
  }),
  CUMIPMT: numbers((rate, nper, pv, start, end, type) => cumulative(rate, nper, pv, start, end, type, true)),
  CUMPRINC: numbers((rate, nper, pv, start, end, type) => cumulative(rate, nper, pv, start, end, type, false)),
});

Object.assign(FUNCTIONS, {
  PERCENTILE: FUNCTIONS["PERCENTILE.INC"],
  QUARTILE: FUNCTIONS["QUARTILE.INC"],
  PERCENTRANK: FUNCTIONS["PERCENTRANK.INC"],
  PEARSON: FUNCTIONS.CORREL,
  "COVARIANCE.P": FUNCTIONS.COVAR,
  "FORECAST.LINEAR": FUNCTIONS.FORECAST,
  NORMDIST: FUNCTIONS["NORM.DIST"],
  NORMSINV: FUNCTIONS["NORM.S.INV"],
  NORMINV: FUNCTIONS["NORM.INV"],
});

/** CUMIPMT·CUMPRINC: start~end 기간의 이자(또는 원금) 합 */
function cumulative(rate, nper, pv, start, end, type, interest) {
  const s = Math.trunc(start);
  const e = Math.trunc(end);
  if (rate <= 0 || nper <= 0 || pv <= 0 || s < 1 || e < 1 || s > e || (type !== 0 && type !== 1)) return err(ERRORS.NUM);
  const payment = pmt(rate, nper, pv, 0, type);
  let total = 0;
  for (let per = s; per <= e; per += 1) {
    const i = ipmt(rate, per, nper, pv, 0, type);
    total += interest ? i : payment - i;
  }
  return total;
}

/** TEXTBEFORE·TEXTAFTER (구분자는 글 하나 또는 배열, instance 음수면 뒤에서) */
function textAround(args, ctx, before) {
  const text = textOf(args[0], ctx);
  if (isError(text)) return text;
  const delimiters = [];
  let error = null;
  eachValue([args[1]], ctx, (value) => {
    const d = toText(value);
    if (isError(d)) {
      error = d;
      return false;
    }
    delimiters.push(d);
    return true;
  });
  if (error) return error;
  const instance = given(args[2]) ? Math.trunc(numberOf(args[2], ctx)) : 1;
  const ignoreCase = given(args[3]) ? numberOf(args[3], ctx) === 1 : false;
  const matchEnd = given(args[4]) ? numberOf(args[4], ctx) === 1 : false;
  if (!Number.isFinite(instance) || instance === 0 || Math.abs(instance) > text.length + 1) return err(ERRORS.VALUE);
  if (delimiters.some((d) => d === "")) return before ? (instance > 0 ? "" : text) : instance > 0 ? text : "";
  const haystack = ignoreCase ? text.toLowerCase() : text;
  const found = [];
  for (let i = 0; i < haystack.length; ) {
    const hit = delimiters.map((d) => (ignoreCase ? d.toLowerCase() : d)).find((d) => haystack.startsWith(d, i));
    if (hit !== undefined) {
      found.push([i, i + hit.length]);
      i += hit.length;
    } else i += 1;
  }
  if (matchEnd) {
    if (instance > 0) found.push([text.length, text.length]);
    else found.unshift([0, 0]);
  }
  const pick = instance > 0 ? found[instance - 1] : found[found.length + instance];
  if (!pick) return given(args[5]) ? one(args[5], ctx) : err(ERRORS.NA);
  return before ? text.slice(0, pick[0]) : text.slice(pick[1]);
}

/** 집계 번호(AGGREGATE·SUBTOTAL 공용)에 따른 함수 */
const AGGREGATES = { 1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV.S", 8: "STDEV.P", 9: "SUM", 10: "VAR.S", 11: "VAR.P", 12: "MEDIAN", 13: "MODE.SNGL", 14: "LARGE", 15: "SMALL", 16: "PERCENTILE.INC", 17: "QUARTILE.INC", 18: "PERCENTILE.EXC", 19: "QUARTILE.EXC" };

FUNCTIONS.AGGREGATE = (args, ctx) => {
  const code = Math.trunc(numberOf(args[0], ctx));
  const option = given(args[1]) ? Math.trunc(numberOf(args[1], ctx)) : 0;
  if (!Number.isFinite(code) || !AGGREGATES[code] || !Number.isFinite(option) || option < 0 || option > 7) return err(ERRORS.VALUE);
  const skipNested = option <= 3;
  const skipHidden = option === 1 || option === 3 || option === 5 || option === 7;
  const skipErrors = option === 2 || option === 3 || option === 6 || option === 7;
  const withK = code >= 14;
  const refs = (withK ? args.slice(2, 3) : args.slice(2)).map((arg) => {
    if (!(arg instanceof RangeRef) && !(arg instanceof Matrix)) return arg;
    const matrix = toMatrix(arg, ctx);
    if (!(arg instanceof RangeRef)) return skipErrors ? new Matrix(matrix.rows.map((row) => row.map((value) => (value instanceof FormulaError ? null : value)))) : matrix;
    matrix.rows = matrix.rows.map((row, r) => {
      const hidden = ctx.rowHidden ? ctx.rowHidden(arg.sheet, arg.top + r) : null;
      if (skipHidden && hidden) return row.map(() => null);
      return row.map((value, c) => {
        if (skipErrors && value instanceof FormulaError) return null;
        if (skipNested && /(SUBTOTAL|AGGREGATE)\s*\(/i.test(ctx.formula?.(arg.sheet, arg.top + r, arg.left + c) || "")) return null;
        return value;
      });
    });
    return matrix;
  });
  if (withK) return FUNCTIONS[AGGREGATES[code]]([refs[0], args[3]], ctx);
  return FUNCTIONS[AGGREGATES[code]](refs, ctx);
};

/** 계산하지 않은 인수(thunk)를 받는 함수 */
export const LAZY_FUNCTIONS = new Set(["IF", "IFS", "IFERROR", "IFNA", "SWITCH", "CHOOSE"]);
export const SUPPORTED_FUNCTIONS = new Set(Object.keys(FUNCTIONS));

function mapText(value, fn) {
  const text = toText(value);
  return isError(text) ? text : fn(text);
}

function mapIs(value, ctx, test) {
  if (isArrayValue(value)) return lift(([item]) => test(item === MISSING ? null : item))([value], ctx);
  const single = value instanceof RangeRef ? one(value, ctx) : value === MISSING ? null : value;
  return test(single);
}

function logical(args, ctx, decide) {
  const flags = [];
  let error = null;
  eachValue(args, ctx, (value, fromRange) => {
    if (value instanceof FormulaError) {
      error = value;
      return false;
    }
    if (typeof value === "boolean") flags.push(value);
    else if (typeof value === "number") flags.push(value !== 0);
    else if (!fromRange && typeof value === "string") {
      const flag = toBool(value);
      if (isError(flag)) {
        error = flag;
        return false;
      }
      flags.push(flag);
    } else if (!fromRange && value === MISSING) flags.push(false);
    return true;
  });
  if (error) return error;
  return flags.length ? decide(flags) : err(ERRORS.VALUE);
}

function datePart(args, ctx, pick) {
  return lift(([value]) => {
    const serial = toSerial(value, ctx);
    if (isError(serial)) return serial;
    return pick(dateParts(Math.floor(serial), ctx));
  })(args.slice(0, 1), ctx);
}

function timePart(args, ctx, pick) {
  return lift(([value]) => {
    const serial = toSerial(value, ctx);
    if (isError(serial)) return serial;
    const seconds = Math.round((serial - Math.floor(serial)) * 86400) % 86400;
    return pick(seconds);
  })(args.slice(0, 1), ctx);
}

/** VLOOKUP·HLOOKUP */
function tableLookup(args, ctx, horizontal) {
  const target = one(args[0], ctx);
  if (isError(target)) return target;
  const table = args[1];
  if (isError(table)) return table;
  const index = numberOf(args[2], ctx);
  if (isError(index)) return index;
  const approx = given(args[3]) ? toBool(one(args[3], ctx)) : true;
  if (isError(approx)) return approx;
  const n = Math.trunc(index);
  const d = dims(table);
  if (n < 1) return err(ERRORS.VALUE);
  if (n > (horizontal ? d.rows : d.cols)) return err(ERRORS.REF);
  if (table instanceof RangeRef) {
    // 범위면 찾는 줄(첫 열·첫 행)만 읽고, 찾은 칸 하나만 읽는다
    const line = horizontal ? new RangeRef(table.sheet, table.top, table.left, table.top, table.right, table.whole) : new RangeRef(table.sheet, table.top, table.left, table.bottom, table.left, table.whole);
    const entry = lineValues(line, ctx);
    const found = approx ? approxIndex(entry.values, target) : exactIndex(entry, target);
    if (found < 0) return err(ERRORS.NA);
    return (horizontal ? ctx.cell(table.sheet, table.top + n - 1, table.left + found) : ctx.cell(table.sheet, table.top + found, table.left + n - 1)) ?? null;
  }
  const matrix = toMatrix(table, ctx);
  const keys = horizontal ? matrix.rows[0] || [] : matrix.rows.map((row) => row[0]);
  const found = approx ? approxIndex(keys, target) : exactIndex({ values: keys, index: null }, target);
  if (found < 0) return err(ERRORS.NA);
  if (horizontal) return matrix.rows[n - 1]?.[found] ?? null;
  return matrix.rows[found][n - 1] ?? null;
}

/** XLOOKUP·XMATCH 찾기: mode 0 정확, -1 정확 또는 작은 것, 1 정확 또는 큰 것, 2 와일드카드. search 1 앞에서, -1 뒤에서 */
function xIndex(entry, target, mode, search) {
  const values = entry.values;
  const order = values.map((_value, i) => i);
  if (search < 0) order.reverse();
  if (search >= 0 && mode !== 2) {
    const found = exactIndex(entry, target, false);
    if (found >= 0) return found;
  } else {
    const exact = lookupMatcher(target, mode === 2);
    for (const i of order) if (exact(values[i])) return i;
  }
  if (mode !== 1 && mode !== -1) return -1;
  let best = -1;
  for (const i of order) {
    const value = values[i];
    if (blank(value) || typeRank(value) !== typeRank(target)) continue;
    const c = compareValues(value, target);
    if (mode === -1 && c < 0 && (best < 0 || compareValues(value, values[best]) > 0)) best = i;
    if (mode === 1 && c > 0 && (best < 0 || compareValues(value, values[best]) < 0)) best = i;
  }
  return best;
}
