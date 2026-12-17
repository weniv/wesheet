// 셀 표시 형식 (numFmt). 값과 형식 코드 → 칸에 보일 글과 색.
//
// 형식 코드는 ;로 나눈 구역(양수;음수;0;글자)과 조건 [>100], 색 [Red], 통화·로캘 [$₩-412], 경과 시간 [h]를 읽는다.
// 숫자는 0 # ? 자리표, 천 단위 쉼표, 뒤 쉼표(1000으로 나누기), %, 지수(0.00E+00), 분수(# ?/?)를 따르고,
// 날짜·시간은 엑셀 날짜 일련번호(dates.js)를 y m d h s, AM/PM·오전/오후, aaa(한국어 요일)로 쓴다.
// 반올림은 2진 소수 오차 없이 15자리 10진수로 한다 (1.005 → 1.01).
import { serialToParts } from "./dates.js";

/** 기본 형식 번호 → 코드. 5~8, 14, 22, 27~36, 41~44, 50~58은 한국 엑셀(ko-KR) 기본값을 따른다 */
export const BUILTIN_FORMATS = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: '"₩"#,##0;\\-"₩"#,##0',
  6: '"₩"#,##0;[Red]\\-"₩"#,##0',
  7: '"₩"#,##0.00;\\-"₩"#,##0.00',
  8: '"₩"#,##0.00;[Red]\\-"₩"#,##0.00',
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "yyyy-mm-dd",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "yyyy-mm-dd h:mm",
  27: 'yyyy"년" mm"월" dd"일"',
  28: "mm-dd",
  29: "mm-dd",
  30: "mm-dd-yy",
  31: 'yyyy"년" mm"월" dd"일"',
  32: 'h"시" mm"분"',
  33: 'h"시" mm"분" ss"초"',
  34: "yyyy-mm-dd",
  35: "yyyy-mm-dd",
  36: 'yyyy"년" mm"월" dd"일"',
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  41: '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-',
  42: '_-"₩"* #,##0_-;\\-"₩"* #,##0_-;_-"₩"* "-"_-;_-@_-',
  43: '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-',
  44: '_-"₩"* #,##0.00_-;\\-"₩"* #,##0.00_-;_-"₩"* "-"??_-;_-@_-',
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mm:ss.0",
  48: "##0.0E+0",
  49: "@",
  50: 'yyyy"년" mm"월" dd"일"',
  51: "mm-dd",
  52: "yyyy-mm-dd",
  53: "yyyy-mm-dd",
  54: "mm-dd",
  55: "yyyy-mm-dd",
  56: "yyyy-mm-dd",
  57: 'yyyy"년" mm"월" dd"일"',
  58: "mm-dd",
};

/** 형식 번호 → 코드 (파일의 사용자 형식이 먼저, 없으면 기본 형식, 그것도 없으면 General) */
export const formatCodeFor = (numFmtId, customFormats) => {
  const id = Number(numFmtId);
  const custom = customFormats?.get?.(id) ?? customFormats?.get?.(String(numFmtId));
  if (typeof custom === "string") return custom;
  return BUILTIN_FORMATS[id] ?? "General";
};

// ── 색 ──────────────────────────────────────────────────────────────

const NAMED_COLORS = {
  black: "#000000",
  white: "#FFFFFF",
  red: "#FF0000",
  green: "#00FF00",
  blue: "#0000FF",
  yellow: "#FFFF00",
  magenta: "#FF00FF",
  cyan: "#00FFFF",
  검정: "#000000",
  검정색: "#000000",
  흰색: "#FFFFFF",
  빨강: "#FF0000",
  녹색: "#00FF00",
  파랑: "#0000FF",
  노랑: "#FFFF00",
  자홍: "#FF00FF",
  녹청: "#00FFFF",
};

/** [Color1]~[Color56] (기본 색표 8~63번) */
const PALETTE = [
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080",
  "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF",
  "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC",
  "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];

const colorOf = (name) => {
  const lower = name.toLowerCase();
  if (NAMED_COLORS[lower]) return NAMED_COLORS[lower];
  const indexed = /^(?:color|색)\s*(\d+)$/i.exec(name);
  if (indexed) {
    const hex = PALETTE[Number(indexed[1]) - 1];
    return hex ? `#${hex}` : null;
  }
  return undefined;
};

// ── 형식 코드 읽기 ────────────────────────────────────────────────────

/** ;로 구역을 나눈다 (따옴표·[]·\x 안의 ;는 그대로) */
const splitSections = (code) => {
  const sections = [];
  let current = "";
  for (let i = 0; i < code.length; i += 1) {
    const ch = code[i];
    if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      const stop = end < 0 ? code.length : end;
      current += code.slice(i, stop + 1);
      i = stop;
    } else if (ch === "\\" || ch === "_" || ch === "*") {
      current += code.slice(i, i + 2);
      i += 1;
    } else if (ch === "[") {
      const end = code.indexOf("]", i);
      const stop = end < 0 ? code.length : end;
      current += code.slice(i, stop + 1);
      i = stop;
    } else if (ch === ";") {
      sections.push(current);
      current = "";
    } else current += ch;
  }
  sections.push(current);
  return sections;
};

const CONDITION = /^(<=|>=|<>|<|>|=)\s*(-?\d*\.?\d+(?:e[+-]?\d+)?)$/i;

/**
 * 구역 하나 → { tokens, color, cond, korean, isDate, hasAt, hasGeneral }
 * 토큰: { t: "lit", v } 글 그대로 / "0" "#" "?" 자리표 / "." "," "%" "/" "@" / { t: "E", sign } 지수
 *       { t: "date", v: "y"|"m"|"d"|"h"|"s"|"a", len } / { t: "elapsed", unit, len } [h] / { t: "ampm", v } / { t: "general" }
 */
const tokenize = (section) => {
  const tokens = [];
  let color = null;
  let cond = null;
  let korean = false;
  let dbnum = 0;
  let system = null;
  const lit = (text) => {
    if (!text) return;
    const last = tokens[tokens.length - 1];
    if (last?.t === "lit") last.v += text;
    else tokens.push({ t: "lit", v: text });
  };
  let i = 0;
  while (i < section.length) {
    const ch = section[i];
    const rest = section.slice(i);
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      lit(section.slice(i + 1, stop));
      i = stop + 1;
    } else if (ch === "\\") {
      lit(section[i + 1] ?? "");
      i += 2;
    } else if (ch === "_") {
      // 다음 글자 너비만큼 띄운다
      lit(" ");
      i += 2;
    } else if (ch === "*") {
      // 칸을 채우는 글자(회계 형식의 "₩* #,##0"): 자리만 적어 두고 화면이 칸 너비에 맞춰 띄운다 (fillAt)
      if (!tokens.some((token) => token.t === "fill")) tokens.push({ t: "fill", v: section[i + 1] ?? " " });
      i += 2;
    } else if (ch === "[") {
      const end = section.indexOf("]", i);
      const inner = section.slice(i + 1, end < 0 ? section.length : end);
      i = end < 0 ? section.length : end + 1;
      const condition = CONDITION.exec(inner.trim());
      const named = colorOf(inner.trim());
      if (/^(h+|m+|s+)$/i.test(inner)) tokens.push({ t: "elapsed", unit: inner[0].toLowerCase(), len: inner.length });
      else if (condition) cond = { op: condition[1], n: Number(condition[2]) };
      else if (inner.startsWith("$")) {
        // [$₩-412]: 통화 기호만 살리고, 로캘 412(한국어)면 오전/오후·한국어 달 이름을 쓴다
        const dash = inner.lastIndexOf("-");
        const symbol = dash > 0 ? inner.slice(1, dash) : inner.slice(1);
        const locale = dash > 0 ? inner.slice(dash + 1) : "";
        lit(symbol);
        if (/^(?:[0-9a-f]*412|ko(?:-kr)?)$/i.test(locale)) korean = true;
        // [$-F800]·[$-F400]: 윈도우 "긴 날짜"·"시간" 형식 (한국어 윈도우 기본값으로 쓴다)
        if (/^f800$/i.test(locale)) system = "longDate";
        else if (/^f400$/i.test(locale)) system = "time";
      } else if (/^dbnum[1-4]$/i.test(inner.trim())) dbnum = Number(inner.trim().slice(-1));
      else if (named !== undefined) color = named;
      // [NatNum1] 등은 무시한다
    } else if (/^general/i.test(rest)) {
      tokens.push({ t: "general" });
      i += 7;
    } else if (/^am\/pm/i.test(rest)) {
      tokens.push({ t: "ampm", v: rest.slice(0, 5) });
      i += 5;
    } else if (/^a\/p/i.test(rest)) {
      tokens.push({ t: "ampm", v: rest.slice(0, 3) });
      i += 3;
    } else if (rest.startsWith("오전/오후")) {
      tokens.push({ t: "ampm", v: "오전/오후" });
      i += 5;
    } else if ((ch === "E" || ch === "e") && (section[i + 1] === "+" || section[i + 1] === "-")) {
      tokens.push({ t: "E", sign: section[i + 1] });
      i += 2;
    } else if (/[ymdhs]/i.test(ch) || (/^aaa/i.test(rest))) {
      let j = i;
      while (j < section.length && section[j].toLowerCase() === ch.toLowerCase()) j += 1;
      tokens.push({ t: "date", v: ch.toLowerCase(), len: j - i });
      i = j;
    } else if ("0#?.,%/@".includes(ch)) {
      tokens.push({ t: ch });
      i += 1;
    } else {
      lit(ch);
      i += 1;
    }
  }
  if (system) {
    // 한국어 윈도우 기본: 긴 날짜 "yyyy년 m월 d일 dddd", 시간 "AM/PM h:mm:ss" (오전/오후)
    const replacement = tokenize(system === "longDate" ? 'yyyy"년" m"월" d"일" aaaa' : "오전/오후 h:mm:ss");
    tokens.splice(0, tokens.length, ...replacement.tokens);
  }
  const isDate = tokens.some((t) => t.t === "date" || t.t === "elapsed" || t.t === "ampm");
  return {
    tokens,
    color,
    cond,
    dbnum,
    korean,
    isDate,
    hasAt: tokens.some((t) => t.t === "@"),
    hasGeneral: tokens.some((t) => t.t === "general"),
    hasPlaceholder: tokens.some((t) => PLACEHOLDERS.has(t.t)),
  };
};

const PLACEHOLDERS = new Set(["0", "#", "?"]);
const isPh = (token) => !!token && PLACEHOLDERS.has(token.t);

const cache = new Map();
const parseCode = (code) => {
  const key = code || "General";
  let parsed = cache.get(key);
  if (!parsed) {
    parsed = splitSections(key).map(tokenize);
    if (cache.size > 500) cache.clear();
    cache.set(key, parsed);
  }
  return parsed;
};

// ── 수 반올림 ─────────────────────────────────────────────────────────

/**
 * 양수 x를 소수 places자리로 반올림한 10진 글 { int, frac }. 15자리 유효숫자로 읽어 2진 소수 오차를 없앤다 (1.005 → "1", "01").
 */
const decimalParts = (x, places) => {
  if (!Number.isFinite(x) || x === 0) return { int: "0", frac: "0".repeat(places) };
  const [mantissa, expText] = x.toExponential(14).split("e");
  let digits = mantissa.replace(".", "").replace(/0+$/, "") || "0";
  let point = Number(expText) + 1;
  if (point <= 0) {
    digits = "0".repeat(1 - point) + digits;
    point = 1;
  }
  if (digits.length < point) digits += "0".repeat(point - digits.length);
  let int = digits.slice(0, point);
  let frac = digits.slice(point);
  if (frac.length > places) {
    const up = frac[places] >= "5";
    frac = frac.slice(0, places);
    if (up) {
      const all = (int + frac).split("").map(Number);
      let k = all.length - 1;
      while (k >= 0) {
        if (all[k] === 9) {
          all[k] = 0;
          k -= 1;
        } else {
          all[k] += 1;
          break;
        }
      }
      let joined = all.join("");
      if (k < 0) joined = `1${joined}`;
      int = joined.slice(0, joined.length - places);
      frac = joined.slice(joined.length - places);
    }
  }
  return { int: int.replace(/^0+(?=\d)/, "") || "0", frac: frac.padEnd(places, "0") };
};

const trimZeros = (text) => (text.includes(".") && !/e/i.test(text) ? text.replace(/\.?0+$/, "") : text);

const exponential = (a, digits = 5) => {
  const [m, x] = a.toExponential(digits).split("e");
  const exp = Number(x);
  return `${trimZeros(m)}E${exp < 0 ? "-" : "+"}${String(Math.abs(exp)).padStart(2, "0")}`;
};

/** General: 칸 기본 너비(11글자 안팎)에 들어가게 보인다. 아주 크거나 작으면 1.23457E+11 꼴 */
const general = (v) => {
  if (v === 0) return "0";
  if (!Number.isFinite(v)) return "#NUM!";
  const a = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  let e = Math.floor(Math.log10(a));
  if (10 ** (e + 1) <= a) e += 1;
  else if (10 ** e > a) e -= 1;
  let text = null;
  if (e >= -4 && e <= -1) text = trimZeros(a.toPrecision(10 + e));
  else if (e >= 0 && e <= 10) {
    text = trimZeros(a.toPrecision(11));
    if (text.length > 11) text = trimZeros(a.toPrecision(10));
  }
  if (text === null || /e/i.test(text)) text = exponential(a);
  return sign + text;
};

// ── 숫자 구역 ─────────────────────────────────────────────────────────

const FILL_MARK = "\u0000";

const tokenChar = (token) => {
  if (token.t === "lit") return token.v;
  if (token.t === "fill") return FILL_MARK;
  if (token.t === "E") return `E${token.sign}`;
  if (token.t === "general" || token.t === "ampm" || token.t === "date" || token.t === "elapsed") return "";
  return token.t;
};

const pad = (ph) => (ph === "0" ? "0" : ph === "?" ? " " : "");

/**
 * 정수 자리 그리기. digits는 보일 정수 숫자("0"이면 ""), 자리표는 오른쪽부터 채우고 남는 숫자는 맨 왼쪽 자리표가 모두 받는다.
 * grouping이면 숫자에 천 단위 쉼표를 넣는다 (그때 자리표 사이의 글은 무시한다).
 */
const renderInteger = (tokens, digits, { grouping = false, skip = new Set(), forcePoint = false } = {}) => {
  const phs = [];
  tokens.forEach((token, k) => {
    if (isPh(token)) phs.push(k);
  });
  if (!phs.length) {
    const text = tokens.map((token, k) => (skip.has(k) ? "" : tokenChar(token))).join("");
    // ".00"처럼 정수 자리표가 없어도 정수가 있으면 소수점 앞에 보인다
    return forcePoint ? text + digits : text;
  }
  const pieces = new Map();
  let rest = digits;
  for (let n = phs.length - 1; n >= 0; n -= 1) {
    const k = phs[n];
    const ph = tokens[k].t;
    if (n === 0) pieces.set(k, rest || pad(ph));
    else if (rest) {
      pieces.set(k, rest.slice(-1));
      rest = rest.slice(0, -1);
    } else pieces.set(k, pad(ph));
  }
  if (grouping) {
    const first = phs[0];
    const last = phs[phs.length - 1];
    const block = phs
      .map((k) => pieces.get(k))
      .join("")
      .replace(/\d+/, (run) => run.replace(/\B(?=(\d{3})+(?!\d))/g, ","));
    const before = tokens.slice(0, first).map((token, k) => (skip.has(k) ? "" : tokenChar(token))).join("");
    const after = tokens
      .slice(last + 1)
      .map((token, k) => (skip.has(k + last + 1) ? "" : tokenChar(token)))
      .join("");
    return before + block + after;
  }
  return tokens.map((token, k) => (pieces.has(k) ? pieces.get(k) : skip.has(k) ? "" : tokenChar(token))).join("");
};

/** 소수 자리 그리기. 뒤쪽 0은 #이면 지우고 ?이면 띄운다 */
const renderFraction = (tokens, digits, skip = new Set()) => {
  const phs = [];
  tokens.forEach((token, k) => {
    if (isPh(token)) phs.push(k);
  });
  const chars = digits.split("");
  for (let n = phs.length - 1; n >= 0; n -= 1) {
    const ph = tokens[phs[n]].t;
    if (chars[n] !== "0" || ph === "0") break;
    chars[n] = ph === "?" ? " " : "";
  }
  const pieces = new Map(phs.map((k, n) => [k, chars[n] ?? ""]));
  return tokens.map((token, k) => (pieces.has(k) ? pieces.get(k) : skip.has(k) ? "" : tokenChar(token))).join("");
};

/** 쉼표의 쓰임: 자리표 사이면 천 단위, 마지막 자리표 바로 뒤면 1000으로 나누기 */
const commaRoles = (tokens) => {
  const skip = new Set();
  let grouping = false;
  let scale = 0;
  const phs = tokens.map((token, k) => (isPh(token) ? k : -1)).filter((k) => k >= 0);
  if (!phs.length) return { skip, grouping, scale };
  const first = phs[0];
  const last = phs[phs.length - 1];
  tokens.forEach((token, k) => {
    if (token.t === "," && k > first && k < last) {
      grouping = true;
      skip.add(k);
    }
  });
  for (let k = last + 1; tokens[k]?.t === ","; k += 1) {
    scale += 1;
    skip.add(k);
  }
  return { skip, grouping, scale };
};

/** 고정 소수(0.00), 천 단위(#,##0), 퍼센트, 자리 사이 글(000-0000) */
const formatPlain = (tokens, a) => {
  const point = tokens.findIndex((token) => token.t === ".");
  const intTokens = point < 0 ? tokens : tokens.slice(0, point);
  const fracTokens = point < 0 ? [] : tokens.slice(point + 1);
  const intRoles = commaRoles(intTokens);
  const fracRoles = commaRoles(fracTokens);
  const places = fracTokens.filter(isPh).length;
  const value = a / 1000 ** (intRoles.scale + fracRoles.scale);
  const { int, frac } = decimalParts(value, places);
  const digits = int === "0" ? "" : int;
  let text = renderInteger(intTokens, digits, { grouping: intRoles.grouping, skip: intRoles.skip, forcePoint: point >= 0 });
  if (point >= 0) text += `.${renderFraction(fracTokens, frac, fracRoles.skip)}`;
  return text;
};

/** 지수 (0.00E+00, ##0.0E+0은 지수를 3의 배수로) */
const formatScientific = (tokens, a) => {
  const at = tokens.findIndex((token) => token.t === "E");
  const mantissaTokens = tokens.slice(0, at);
  const expTokens = tokens.slice(at + 1);
  const point = mantissaTokens.findIndex((token) => token.t === ".");
  const intTokens = point < 0 ? mantissaTokens : mantissaTokens.slice(0, point);
  const fracTokens = point < 0 ? [] : mantissaTokens.slice(point + 1);
  const intCount = Math.max(1, intTokens.filter(isPh).length);
  const places = fracTokens.filter(isPh).length;
  const step = intCount > 1 && intTokens.some((token) => token.t === "#") ? intCount : 1;
  let exp = 0;
  let parts = { int: "0", frac: "0".repeat(places) };
  if (a !== 0) {
    let e10 = Math.floor(Math.log10(a));
    if (10 ** (e10 + 1) <= a) e10 += 1;
    else if (10 ** e10 > a) e10 -= 1;
    exp = step > 1 ? Math.floor(e10 / step) * step : e10 - intCount + 1;
    parts = decimalParts(a / 10 ** exp, places);
    // 반올림으로 자리가 넘치면 (9.99 → 10.0) 지수를 올린다
    if (parts.int.length > (step > 1 ? step : intCount)) {
      exp += step;
      parts = decimalParts(a / 10 ** exp, places);
    }
  }
  let text = renderInteger(intTokens, parts.int === "0" ? "" : parts.int, { forcePoint: point >= 0 });
  if (point >= 0) text += `.${renderFraction(fracTokens, parts.frac)}`;
  const sign = tokens[at].sign;
  const expDigits = expTokens.filter(isPh);
  const expText = String(Math.abs(exp)).padStart(expDigits.filter((token) => token.t === "0").length, "0");
  const firstPh = expTokens.findIndex(isPh);
  const lastPh = expTokens.length - 1 - [...expTokens].reverse().findIndex(isPh);
  const before = firstPh < 0 ? "" : expTokens.slice(0, firstPh).map(tokenChar).join("");
  const after = firstPh < 0 ? expTokens.map(tokenChar).join("") : expTokens.slice(lastPh + 1).map(tokenChar).join("");
  return `${text}E${exp < 0 ? "-" : sign === "+" ? "+" : ""}${before}${expText}${after}`;
};

/** 분수 (# ?/?, # ??/??, ?/8) */
const formatFractionNumber = (tokens, a) => {
  const slash = tokens.findIndex((token) => token.t === "/");
  const before = tokens.slice(0, slash);
  const after = tokens.slice(slash + 1);
  let numStart = before.length;
  while (numStart > 0 && isPh(before[numStart - 1])) numStart -= 1;
  const numTokens = before.slice(numStart);
  const intTokens = before.slice(0, numStart);
  const hasInt = intTokens.some(isPh);
  let denCount = 0;
  while (isPh(after[denCount])) denCount += 1;
  const fixedMatch = denCount === 0 && after[0]?.t === "lit" ? /^\d+/.exec(after[0].v) : null;
  const fixed = fixedMatch ? Number(fixedMatch[0]) : 0;
  let ip = hasInt ? Math.floor(a) : 0;
  const f = a - ip;
  let num;
  let den;
  if (fixed) {
    den = fixed;
    num = Math.round(f * den);
  } else {
    const maxDen = Math.max(1, 10 ** Math.max(1, denCount) - 1);
    let bestErr = Infinity;
    den = 1;
    num = Math.round(f);
    for (let d = 1; d <= maxDen; d += 1) {
      const n = Math.round(f * d);
      const err = Math.abs(f - n / d);
      if (err < bestErr - 1e-12) {
        bestErr = err;
        den = d;
        num = n;
        if (err === 0) break;
      }
    }
  }
  if (hasInt && num === den && den !== 0) {
    ip += 1;
    num = 0;
  }
  const numText = String(num).padStart(numTokens.filter((token) => token.t !== "#").length, numTokens.some((token) => token.t === "0") ? "0" : " ");
  let denText = fixed ? String(den) : String(den).padEnd(denCount, " ");
  let afterTokens = after.slice(denCount);
  if (fixed) afterTokens = [{ t: "lit", v: after[0].v.slice(fixedMatch[0].length) }, ...after.slice(1)];
  const tail = afterTokens.map(tokenChar).join("");
  if (hasInt) {
    if (num === 0) {
      const intText = renderInteger(intTokens, ip === 0 ? "" : String(ip));
      const shown = ip === 0 && !/\d/.test(intText) ? intText.replace(/\s*$/, "") + "0" : intText;
      return `${shown}${" ".repeat(numText.length + 1 + denText.length)}${tail}`;
    }
    const intText = renderInteger(intTokens, ip === 0 ? "" : String(ip));
    return `${ip === 0 ? intText.trimStart() : intText}${numText}/${denText}${tail}`;
  }
  return `${renderInteger(intTokens, "")}${numText}/${denText}${tail}`;
};

/** 숫자 구역 하나로 a(0 이상)를 쓴다 */
const formatNumberSection = (section, a) => {
  const { tokens } = section;
  if (section.hasGeneral) return tokens.map((token) => (token.t === "general" ? general(a) : tokenChar(token))).join("");
  if (!section.hasPlaceholder) return tokens.map(tokenChar).join("");
  const percent = tokens.filter((token) => token.t === "%").length;
  const value = a * 100 ** percent;
  if (tokens.some((token) => token.t === "E")) return formatScientific(tokens, value);
  const slash = tokens.findIndex((token) => token.t === "/");
  if (slash > 0 && tokens.slice(0, slash).some(isPh) && (isPh(tokens[slash + 1]) || /^\d/.test(tokens[slash + 1]?.v ?? ""))) {
    return formatFractionNumber(tokens, value);
  }
  return formatPlain(tokens, value);
};

// ── 날짜·시간 구역 ────────────────────────────────────────────────────

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const KO_DAYS = ["일", "월", "화", "수", "목", "금", "토"];

const two = (n) => String(n).padStart(2, "0");

const formatDateSection = (section, serial, date1904, slash = "/") => {
  if (serial < 0) return "#".repeat(10);
  // 초 아래 자리(ss.00)를 먼저 묶는다
  const items = [];
  let subDigits = 0;
  const { tokens } = section;
  for (let k = 0; k < tokens.length; k += 1) {
    const token = tokens[k];
    const seenSecond = items.some((item) => (item.t === "date" && item.v === "s") || (item.t === "elapsed" && item.unit === "s"));
    if (token.t === "." && tokens[k + 1]?.t === "0" && seenSecond) {
      let n = 0;
      while (tokens[k + 1 + n]?.t === "0") n += 1;
      items.push({ t: "sub", n });
      subDigits = Math.max(subDigits, Math.min(3, n));
      k += n;
      continue;
    }
    items.push(token);
  }
  // m은 시 뒤나 초 앞이면 분, 아니면 월
  const timeish = items.map((item) => (item.t === "date" ? item.v : item.t === "elapsed" ? item.unit : null));
  items.forEach((item, k) => {
    if (item.t !== "date" || item.v !== "m") return;
    let prev = null;
    for (let j = k - 1; j >= 0; j -= 1) if (timeish[j]) { prev = timeish[j]; break; }
    let next = null;
    for (let j = k + 1; j < items.length; j += 1) if (timeish[j]) { next = timeish[j]; break; }
    item.minute = prev === "h" || next === "s";
  });
  const hasTime = items.some((item) => item.t === "elapsed" || item.t === "ampm" || (item.t === "date" && (item.v === "h" || item.v === "s" || item.minute)));
  const unit = 86400 * 10 ** subDigits;
  const units = Math.round(serial * unit);
  const p = serialToParts(hasTime ? units / unit : serial, date1904);
  const totalSeconds = units / 10 ** subDigits;
  const ampm = items.some((item) => item.t === "ampm");
  const hour = ampm ? p.hour % 12 || 12 : p.hour;
  const korean = section.korean;
  return items
    .map((item) => {
      if (item.t === "sub") return `.${String(p.ms).padStart(3, "0").slice(0, item.n).padEnd(item.n, "0")}`;
      if (item.t === "elapsed") {
        const n = item.unit === "h" ? Math.floor(totalSeconds / 3600) : item.unit === "m" ? Math.floor(totalSeconds / 60) : Math.floor(totalSeconds);
        return String(n).padStart(item.len, "0");
      }
      if (item.t === "ampm") {
        const pm = p.hour >= 12;
        if (item.v === "오전/오후" || korean) return pm ? "오후" : "오전";
        if (item.v.length === 3) return item.v[0] === "a" ? (pm ? "p" : "a") : pm ? "P" : "A";
        return item.v[0] === "a" ? (pm ? "pm" : "am") : pm ? "PM" : "AM";
      }
      // 따옴표· 없는 / 는 날짜 구분 기호: 칸에서는 한국어 윈도우 기본값(-)으로 보인다 (엑셀과 같다. TEXT 함수는 / 그대로)
      if (item.t === "/") return slash;
      if (item.t !== "date") return tokenChar(item);
      const { v, len } = item;
      if (v === "y") return len <= 2 ? two(p.year % 100) : String(p.year);
      if (v === "m" && item.minute) return len === 1 ? String(p.minute) : two(p.minute);
      if (v === "m") {
        if (len === 1) return String(p.month);
        if (len === 2) return two(p.month);
        if (korean) return `${p.month}월`;
        if (len === 3) return MONTHS[p.month - 1].slice(0, 3);
        if (len === 4) return MONTHS[p.month - 1];
        return MONTHS[p.month - 1][0];
      }
      if (v === "d") {
        if (len === 1) return String(p.day);
        if (len === 2) return two(p.day);
        if (korean) return len === 3 ? KO_DAYS[p.weekday] : `${KO_DAYS[p.weekday]}요일`;
        return len === 3 ? DAYS[p.weekday].slice(0, 3) : DAYS[p.weekday];
      }
      if (v === "h") return len === 1 ? String(hour) : two(hour);
      if (v === "s") return len === 1 ? String(p.second) : two(p.second);
      if (v === "a") return len === 3 ? KO_DAYS[p.weekday] : `${KO_DAYS[p.weekday]}요일`;
      return "";
    })
    .join("");
};

// ── [DBNum1]~[DBNum4]: 한자·전각·한글 숫자 (한국어 엑셀 [$-412], 엑셀로 맞춰 봄) ──
// 엑셀은 CP949의 호환 한자(六 U+F9D1, 零 U+F9B2, 參 U+F96B, 拾 U+F973)를 쓴다
const DBNUM = {
  1: { digits: ["０", "一", "二", "三", "四", "五", "六", "七", "八", "九"], small: ["", "十", "百", "千"], big: ["", "万", "億", "兆"] },
  2: { digits: ["零", "壹", "貳", "參", "四", "伍", "六", "七", "八", "九"], small: ["", "拾", "百", "阡"], big: ["", "萬", "億", "兆"] },
  3: { digits: ["０", "１", "２", "３", "４", "５", "６", "７", "８", "９"], small: ["", "十", "百", "千"], big: ["", "万", "億", "兆"] },
  4: { digits: ["영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"], small: ["", "십", "백", "천"], big: ["", "만", "억", "조"] },
};

/** 글 안의 숫자를 한 자씩 바꾼다 (자리표가 있는 형식·날짜) */
const dbnumDigits = (text, kind) => text.replace(/[0-9]/g, (d) => DBNUM[kind].digits[Number(d)]);

/** 정수 숫자 글 → 읽기 (4950000 → 사백구십오만). 조 위가 4자리를 넘으면 한 자씩 */
const readInteger = (digits, table) => {
  if (/^0*$/.test(digits)) return table.digits[0];
  const group = (text) => {
    let out = "";
    const padded = text.padStart(4, "0");
    for (let i = 0; i < 4; i += 1) {
      const d = Number(padded[i]);
      if (d) out += table.digits[d] + table.small[3 - i];
    }
    return out;
  };
  const low = digits.slice(-12).padStart(12, "0");
  const high = digits.length > 12 ? digits.slice(0, -12).replace(/^0+/, "") : "";
  let out = "";
  if (high) out += (high.length > 4 ? [...high].map((d) => table.digits[Number(d)]).join("") : group(high)) + table.big[3];
  for (let g = 0; g < 3; g += 1) {
    const part = low.slice(g * 4, g * 4 + 4);
    if (Number(part)) out += group(part) + table.big[2 - g];
  }
  return out;
};

/** General 자리의 [DBNum] 읽기: 정수는 단위를 붙여 읽고(사백구십오만), 소수는 한 자씩(일십이.오) */
const dbnumReading = (v, kind) => {
  const a = Math.abs(v);
  // 15자리까지의 정수는 General의 지수 표기(1E+12) 대신 모두 읽는다 (엑셀: 1000000000000 → 일조)
  const text = Number.isInteger(a) && a < 1e15 ? a.toFixed(0) : general(a);
  if (/E/.test(text)) return (v < 0 ? "-" : "") + dbnumDigits(text, kind);
  const [int, frac] = text.split(".");
  const read = readInteger(int, DBNUM[kind]);
  return (v < 0 ? "-" : "") + read + (frac ? `.${dbnumDigits(frac, kind)}` : "");
};

// ── 구역 고르기·밖으로 내보내는 것 ──────────────────────────────────────

const testCondition = ({ op, n }, v) =>
  op === "<" ? v < n : op === ">" ? v > n : op === "<=" ? v <= n : op === ">=" ? v >= n : op === "<>" ? v !== n : v === n;

/** 숫자 v에 쓸 구역과, 앞에 - 를 붙일지 */
const pickSection = (sections, v) => {
  const numeric = sections.slice(0, 3);
  if (numeric.slice(0, 2).some((section) => section.cond)) {
    for (const section of numeric.slice(0, 2)) if (section.cond && testCondition(section.cond, v)) return { section, signed: v < 0 };
    const rest = numeric.find((section) => !section.cond) || numeric[numeric.length - 1];
    return { section: rest, signed: v < 0 };
  }
  if (numeric.length === 1) return { section: numeric[0], signed: v < 0 };
  if (v > 0) return { section: numeric[0], signed: false };
  if (v < 0) return { section: numeric[1], signed: false };
  return { section: numeric[2] ?? numeric[0], signed: false };
};

const isError = (value) => !!value && typeof value === "object" && "code" in value;

/**
 * 값 → 칸에 보일 { text, color, fillAt? }. fillAt: 형식의 * 자리 (화면은 그 앞 글을 왼쪽, 뒤 글을 오른쪽에 붙여 칸을 채운다.
 * 엑셀 회계 형식처럼 ₩ 은 왼쪽 끝, 금액은 오른쪽 끝). formula면 TEXT 함수처럼 날짜 / 를 그대로 둔다.
 * @param {number|string|boolean|null|{code: string}} value
 * @param {string} code 형식 코드 (없으면 General)
 */
export const formatValue = (value, code, options = {}) => {
  const result = formatValueRaw(value, code, options);
  const at = result.text.indexOf(FILL_MARK);
  if (at < 0) return result;
  const text = result.text.split(FILL_MARK).join("");
  return options.formula ? { ...result, text } : { ...result, text, fillAt: at };
};

const formatValueRaw = (value, code, { date1904 = false, formula = false } = {}) => {
  if (value === null || value === undefined) return { text: "", color: null };
  if (isError(value)) return { text: String(value.code), color: null };
  if (typeof value === "boolean") return { text: value ? "TRUE" : "FALSE", color: null };
  const sections = parseCode(code);
  if (typeof value === "string") {
    const textSection = sections.length >= 4 ? sections[3] : sections.find((section) => section.hasAt);
    if (!textSection) return { text: value, color: null };
    const text = textSection.tokens.map((token) => (token.t === "@" || token.t === "general" ? value : tokenChar(token))).join("");
    return { text, color: textSection.color };
  }
  const v = Number(value);
  if (!Number.isFinite(v)) return { text: "#NUM!", color: null };
  if (sections.length === 1 && sections[0].hasGeneral && sections[0].tokens.length === 1 && !sections[0].dbnum) return { text: general(v), color: sections[0].color };
  const { section, signed } = pickSection(sections, v);
  if (!section.tokens.length) return { text: "", color: section.color };
  if (section.isDate) {
    const text = formatDateSection(section, v, date1904, formula ? "/" : "-");
    return { text: section.dbnum ? dbnumDigits(text, section.dbnum) : text, color: section.color };
  }
  if (section.dbnum && section.hasGeneral) {
    const text = section.tokens.map((token) => (token.t === "general" ? dbnumReading(v, section.dbnum) : tokenChar(token))).join("");
    return { text, color: section.color };
  }
  // 글자 구역(@)만 있으면 숫자는 General로 보인다
  if (section.hasAt && !section.hasPlaceholder) return { text: general(v), color: section.color };
  const body = formatNumberSection(section, Math.abs(v));
  const minus = signed && v < 0 && /[1-9]/.test(body) ? "-" : "";
  return { text: minus + (section.dbnum ? dbnumDigits(body, section.dbnum) : body), color: section.color };
};

/** 형식 코드의 갈래 (첫 구역 기준) */
export const formatKind = (code) => {
  const [section] = parseCode(code);
  if (!section || section.hasGeneral) return "general";
  if (section.isDate) {
    const tokens = section.tokens;
    const hasTime = tokens.some((t) => t.t === "elapsed" || t.t === "ampm" || (t.t === "date" && (t.v === "h" || t.v === "s")));
    const hasDate = tokens.some((t) => t.t === "date" && (t.v === "y" || t.v === "d" || t.v === "a"))
      || (!hasTime && tokens.some((t) => t.t === "date" && t.v === "m"));
    return hasDate && hasTime ? "datetime" : hasTime ? "time" : "date";
  }
  if (section.hasAt && !section.hasPlaceholder) return "text";
  if (section.tokens.some((t) => t.t === "E")) return "scientific";
  const slash = section.tokens.findIndex((t) => t.t === "/");
  if (slash > 0 && section.tokens.slice(0, slash).some(isPh)) return "fraction";
  if (section.tokens.some((t) => t.t === "%")) return "percent";
  if (section.tokens.some((t) => t.t === "lit" && /[₩$€¥£]/.test(t.v))) return "currency";
  return "number";
};

export const isDateFormat = (code) => ["date", "time", "datetime"].includes(formatKind(code));
export const isPercentFormat = (code) => formatKind(code) === "percent";
export const isTextFormat = (code) => formatKind(code) === "text";

/** 15자리로 줄인 수 글 (1e+21 → 1E+21) */
const plainNumber = (v) => String(Number(v.toPrecision(15))).replace(/e([+-])/, "E$1");

/**
 * 편집 칸(수식 입력줄)에 보일 글. 날짜는 2026-10-09 (시각이 있으면 2026-10-09 14:30:00), 퍼센트는 15%, 그 밖의 수는 15자리.
 */
export const editText = (value, code, { date1904 = false } = {}) => {
  if (value === null || value === undefined) return "";
  if (isError(value)) return String(value.code);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string") return value;
  const v = Number(value);
  if (!Number.isFinite(v)) return "#NUM!";
  const kind = formatKind(code);
  if ((kind === "date" || kind === "time" || kind === "datetime") && v >= 0) {
    const seconds = Math.round(v * 86400);
    const p = serialToParts(seconds / 86400, date1904);
    const time = `${two(p.hour)}:${two(p.minute)}:${two(p.second)}`;
    if (kind === "time" && v < 1) return time;
    const date = `${p.year}-${two(p.month)}-${two(p.day)}`;
    return seconds % 86400 === 0 ? date : `${date} ${time}`;
  }
  if (kind === "percent") return `${plainNumber(v * 100)}%`;
  return plainNumber(v);
};
