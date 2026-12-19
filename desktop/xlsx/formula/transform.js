// 수식 글 고치기: 복사·채우기(상대 참조 옮기기), 행·열 넣고 지우기, 시트 이름 바꾸기, 안전 검사.
// 참조 토큰만 바꾸고 나머지 글(띄어쓰기·함수 이름 표기·따옴표)은 그대로 둔다.
import { MAX_COLS, MAX_ROWS, quoteSheetName } from "./refs.js";
import { normalizeFunctionName, parseFormula, refBodyText, tokenize, walkAst } from "./parser.js";

/** 바깥(인터넷·다른 프로그램)과 통하는 함수. AI가 넣는 수식에는 쓰지 못하게 한다 */
export const BLOCKED_FUNCTIONS = new Set([
  "WEBSERVICE",
  "FILTERXML",
  "HYPERLINK",
  "IMPORTXML",
  "IMPORTDATA",
  "IMPORTHTML",
  "IMPORTFEED",
  "IMPORTRANGE",
  "IMAGE",
  "RTD",
  "CALL",
  "REGISTER.ID",
  "REGISTER",
  "EXEC",
  "EXECUTE",
  "SQL.REQUEST",
]);

const MAX_FORMULA_LENGTH = 8192;
const sameSheet = (a, b) => a.toLowerCase() === b.toLowerCase();
const leadingEquals = (text) => /^\s*=/.exec(text)?.[0] ?? "";

/**
 * 토큰마다 바꿀 글을 정해 다시 잇는다. change(token) → 새 글 또는 undefined(그대로)
 */
const rewrite = (text, change) => {
  const prefix = leadingEquals(text);
  const body = text.slice(prefix.length);
  let tokens;
  try {
    tokens = tokenize(body);
  } catch {
    // 읽지 못하는 수식(이 앱이 모르는 꼴)은 그대로 둔다: 행 넣기·시트 이름 바꾸기가 통째로 실패하지 않게
    return text;
  }
  let out = "";
  let cursor = 0;
  for (const token of tokens) {
    const replaced = change(token);
    if (replaced === undefined) continue;
    out += body.slice(cursor, token.start) + replaced;
    cursor = token.end;
  }
  return prefix + out + body.slice(cursor);
};

const refError = (token) => `${token.prefix || ""}#REF!`;

/**
 * 상대 참조만 dRow·dCol만큼 옮긴다 (복사·채우기·공유 수식 펼치기). 시트 밖으로 나가면 그 참조는 #REF!
 */
export const translateFormula = (text, dRow, dCol) => {
  if (!dRow && !dCol) return text;
  return rewrite(text, (token) => {
    if (token.type !== "ref") return undefined;
    const moved = { kind: token.kind, a: { ...token.a }, b: { ...token.b } };
    for (const part of [moved.a, moved.b]) {
      if (token.kind !== "cols" && !part.rowAbs) part.row += dRow;
      if (token.kind !== "rows" && !part.colAbs) part.col += dCol;
      if (token.kind !== "cols" && (part.row < 0 || part.row >= MAX_ROWS)) return refError(token);
      if (token.kind !== "rows" && (part.col < 0 || part.col >= MAX_COLS)) return refError(token);
    }
    return token.prefix + refBodyText(moved);
  });
};

/**
 * 행열 바꿔 붙여넣기: (srcRow, srcCol)에 있던 수식을 (dstRow, dstCol)로 옮긴다. 이 컴퓨터의 엑셀(COM)로 확인한 규칙이다.
 * - 복사한 범위(area, 같은 시트) 안을 가리키는 끝점: $와 상관없이 범위를 바꿔 놓은 새 자리를 가리키고, $ 표시도 행↔열을 바꾼다
 *   (=SUM($B$2:B2) 누적 합계가 바꿔 붙인 뒤에도 누적 합계가 된다).
 * - 범위 밖을 가리키는 끝점: $가 하나라도 있으면 그대로, 둘 다 상대면 칸이 옮겨 간 만큼 (행 거리, 열 거리)를 바꿔 옮긴다.
 * - 전체 열·행 참조(A:A, 1:1)는 상대면 행·열을 바꿔(열 거리 → 행) 옮긴다. 시트 밖으로 나가면 #REF!.
 * @param {{ area?: { top, left, bottom, right } | null, sheet?: string | null }} options area: 복사한 범위(원래 자리), sheet: 그 시트 이름
 */
export const transposeFormula = (text, srcRow, srcCol, dstRow, dstCol, { area = null, sheet = null } = {}) =>
  rewrite(text, (token) => {
    if (token.type !== "ref") return undefined;
    const sameSource = !token.sheet || (sheet !== null && sameSheet(token.sheet, sheet));
    if (token.kind === "cols" || token.kind === "rows") {
      const isCols = token.kind === "cols";
      const abs = isCols ? token.a.colAbs || token.b.colAbs : token.a.rowAbs || token.b.rowAbs;
      if (abs) return undefined;
      const flip = (part) => (isCols ? { row: dstRow + (part.col - srcCol), rowAbs: false } : { col: dstCol + (part.row - srcRow), colAbs: false });
      const moved = { kind: isCols ? "rows" : "cols", a: flip(token.a), b: flip(token.b) };
      for (const part of [moved.a, moved.b]) {
        if (isCols && (part.row < 0 || part.row >= MAX_ROWS)) return refError(token);
        if (!isCols && (part.col < 0 || part.col >= MAX_COLS)) return refError(token);
      }
      return token.prefix + refBodyText(moved);
    }
    const parts = [token.a, token.b].map((part) => {
      const inside = area && sameSource && part.row >= area.top && part.row <= area.bottom && part.col >= area.left && part.col <= area.right;
      if (inside) return { row: dstRow - (srcCol - area.left) + (part.col - area.left), col: dstCol - (srcRow - area.top) + (part.row - area.top), rowAbs: part.colAbs, colAbs: part.rowAbs };
      if (part.rowAbs || part.colAbs) return { ...part };
      return { row: dstRow + (part.col - srcCol), col: dstCol + (part.row - srcRow), rowAbs: false, colAbs: false };
    });
    for (const part of parts) if (part.row < 0 || part.row >= MAX_ROWS || part.col < 0 || part.col >= MAX_COLS) return refError(token);
    let [a, b] = parts;
    if (token.kind === "area") {
      // 끝점을 따로 옮겼으니 왼쪽 위·오른쪽 아래 차례로 다시 맞춘다
      if (a.row > b.row) [a, b] = [{ ...a, row: b.row, rowAbs: b.rowAbs }, { ...b, row: a.row, rowAbs: a.rowAbs }];
      if (a.col > b.col) [a, b] = [{ ...a, col: b.col, colAbs: b.colAbs }, { ...b, col: a.col, colAbs: a.colAbs }];
      return token.prefix + refBodyText({ kind: "area", a, b });
    }
    return token.prefix + refBodyText({ kind: "cell", a, b: a });
  });

/**
 * 행(또는 열) 넣기·지우기에 맞춰 참조를 고친다 (엑셀과 같다).
 * @param {{ formulaSheet: string, sheet: string, axis: "row"|"col", at: number, count: number }} change
 *   at: 0부터 센 자리, count > 0이면 넣기, < 0이면 지우기 (at부터 -count개)
 */
export const shiftFormula = (text, { formulaSheet, sheet, axis, at, count, keepRelative = false }) => {
  if (!count) return text;
  const isRow = axis === "row";
  const max = isRow ? MAX_ROWS : MAX_COLS;
  const key = isRow ? "row" : "col";
  return rewrite(text, (token) => {
    if (token.type !== "ref") return undefined;
    const target = token.sheet ?? formulaSheet;
    if (!target || !sameSheet(target, sheet)) return undefined;
    // 행을 넣을 때 A:A(전체 열)는, 열을 넣을 때 1:1(전체 행)은 그대로다
    if ((isRow && token.kind === "cols") || (!isRow && token.kind === "rows")) return undefined;
    const a = { ...token.a };
    const b = { ...token.b };
    if (keepRelative) {
      // 규칙 범위의 왼쪽 위 칸이 지워졌다: 상대 참조는 새 왼쪽 위 칸 기준이라 글자 그대로 두고, $가 붙은 끝점만 옮긴다
      const absKey = isRow ? "rowAbs" : "colAbs";
      const lowPart = a[key] <= b[key] ? a : b;
      const oldA = a[key];
      const oldB = b[key];
      let touched = false;
      for (const part of [a, b]) {
        if (!part[absKey]) continue;
        const index = part[key];
        let next = index;
        if (count > 0) {
          if (index >= at) next = index + count;
          if (next >= max) return refError(token);
        } else {
          const n = -count;
          if (index > at + n - 1) next = index - n;
          else if (index >= at) {
            if (token.kind === "cell") return refError(token);
            next = part === lowPart ? at : at - 1;
          }
        }
        if (next !== index) { part[key] = next; touched = true; }
      }
      if (!touched) return undefined;
      // 두 끝점이 모두 $이고 범위 전체가 지워졌으면 #REF!
      if (count < 0 && a[absKey] && b[absKey]) {
        const lo = Math.min(oldA, oldB);
        const hi = Math.max(oldA, oldB);
        if (lo >= at && hi <= at - count - 1) return refError(token);
      }
      return token.prefix + refBodyText({ kind: token.kind, a, b: token.kind === "cell" ? a : b });
    }
    const low = Math.min(a[key], b[key]);
    const high = Math.max(a[key], b[key]);
    let newLow = low;
    let newHigh = high;
    if (count > 0) {
      if (low >= at) newLow = low + count;
      if (high >= at) newHigh = high + count;
      if (newHigh >= max) return refError(token);
    } else {
      const n = -count;
      const end = at + n - 1;
      const mapIndex = (index, isLow) => {
        if (index < at) return index;
        if (index > end) return index - n;
        return isLow ? at : at - 1;
      };
      newLow = mapIndex(low, true);
      newHigh = mapIndex(high, false);
      if (newLow > newHigh) return refError(token);
      // 칸 하나짜리 참조가 지워졌다
      if (token.kind === "cell" && low >= at && low <= end) return refError(token);
    }
    if (newLow === low && newHigh === high) return undefined;
    const swap = a[key] > b[key];
    (swap ? b : a)[key] = newLow;
    (swap ? a : b)[key] = newHigh;
    return token.prefix + refBodyText({ kind: token.kind, a, b: token.kind === "cell" ? a : b });
  });
};

/** 시트 이름이 바뀌면 그 시트를 가리키는 참조의 이름을 바꾼다 */
export const renameSheetInFormula = (text, oldName, newName) =>
  rewrite(text, (token) => {
    if ((token.type !== "ref" && token.type !== "name" && token.type !== "error") || !token.sheet || !sameSheet(token.sheet, oldName)) return undefined;
    return `${quoteSheetName(newName)}!${token.text.slice(token.prefix.length)}`;
  });

/** 시트를 지우면 그 시트를 가리키는 참조는 #REF! */
export const removeSheetFromFormula = (text, name) =>
  rewrite(text, (token) => {
    if (token.type !== "ref" || !token.sheet || !sameSheet(token.sheet, name)) return undefined;
    return "#REF!";
  });

/**
 * AI가 넣는 수식 검사: 바깥과 통하는 함수, 다른 파일 참조, DDE, 너무 긴 수식을 막는다.
 * @returns {{ ok: boolean, reasons: string[] }}
 */
export const checkFormulaSafety = (input) => {
  const text = String(input ?? "");
  const reasons = [];
  if (text.length > MAX_FORMULA_LENGTH) reasons.push(`수식이 너무 길어요 (${text.length}자, ${MAX_FORMULA_LENGTH}자까지).`);
  let tokens = [];
  try {
    tokens = tokenize(text.replace(/^\s*=/, ""));
  } catch (error) {
    reasons.push(`수식을 읽지 못했어요: ${error.message}`);
    return { ok: false, reasons };
  }
  try {
    parseFormula(text);
  } catch (error) {
    reasons.push(`수식을 읽지 못했어요: ${error.message}`);
  }
  const seen = new Set();
  for (const token of tokens) {
    if (token.type === "func") {
      const name = normalizeFunctionName(token.name);
      if (BLOCKED_FUNCTIONS.has(name) && !seen.has(name)) {
        seen.add(name);
        reasons.push(`${name} 함수는 인터넷이나 다른 프로그램과 통할 수 있어 넣을 수 없어요.`);
      }
    } else if (token.type === "external") {
      reasons.push(token.dde ? `다른 프로그램을 부르는 DDE 참조(${token.text})는 넣을 수 없어요.` : `다른 파일(외부 통합 문서)을 가리키는 참조(${token.text})는 넣을 수 없어요.`);
    } else if (token.text.includes("|") && token.type !== "string") {
      reasons.push("'|'가 든 참조(DDE)는 넣을 수 없어요.");
    }
  }
  return { ok: reasons.length === 0, reasons };
};

/** 수식이 읽는 범위들 → [{ sheet, top, left, bottom, right }] (시트 이름 없는 참조는 currentSheet) */
export const formulaDependencies = (ast, currentSheet) => {
  const found = [];
  walkAst(ast, (node) => {
    if (node.type === "ref") found.push({ sheet: node.sheet ?? currentSheet, top: node.row, left: node.col, bottom: node.row, right: node.col });
    else if (node.type === "range") found.push({ sheet: node.sheet ?? currentSheet, top: node.top, left: node.left, bottom: node.bottom, right: node.right });
  });
  return found;
};

/** 계산기가 다루지 못하는 부분 (모르는 함수, 표 참조, 외부 참조 등). 모델은 이런 수식의 파일 속 값을 그대로 둔다 */
export const unsupportedParts = (ast, supported) => {
  const parts = new Set();
  walkAst(ast, (node) => {
    if (node.type === "func" && !supported.has(node.name)) parts.add(`함수 ${node.name}`);
    else if (node.type === "structured") parts.add("표 참조");
    else if (node.type === "external") parts.add("외부 참조");
    else if (node.type === "unsupported") parts.add(node.reason || "지원하지 않는 참조");
  });
  return [...parts];
};

export { parseFormula };

/**
 * 엑셀 2010 뒤에 생긴 함수는 파일 안에서 _xlfn. 접두사를 붙여 적어야 엑셀이 알아본다 (없으면 #NAME?).
 * 화면·AI에는 접두사 없이 보여 주고, 파일에 쓸 때만 붙인다.
 */
export const FUTURE_FUNCTIONS = new Set([
  "AGGREGATE", "ARABIC", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR",
  "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T",
  "COT", "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "ERF.PRECISE", "ERFC.PRECISE", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT",
  "F.TEST", "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "HYPGEOM.DIST",
  "IFNA", "IFS", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOWEEKNUM", "LET", "LAMBDA", "LOGNORM.DIST", "LOGNORM.INV",
  "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION",
  "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG",
  "RANK.EQ", "RRI", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS", "SKEW.P", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST",
  "TEXTJOIN", "UNICHAR", "UNICODE", "UNIQUE", "VAR.P", "VAR.S", "WEBSERVICE", "WEIBULL.DIST", "WORKDAY.INTL", "XLOOKUP", "XMATCH", "XOR", "Z.TEST", "TEXTBEFORE", "TEXTAFTER",
  "TEXTSPLIT", "VSTACK", "HSTACK", "TOCOL", "TOROW", "CHOOSECOLS", "CHOOSEROWS", "TAKE", "DROP", "EXPAND", "WRAPROWS", "WRAPCOLS", "XOR",
  "ANCHORARRAY", "SINGLE", "ARRAYTOTEXT", "VALUETOTEXT", "BYCOL", "BYROW", "ISOMITTED", "MAKEARRAY", "MAP", "REDUCE", "SCAN", "STOCKHISTORY", "FORECAST.ETS",
  "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "GROUPBY", "PIVOTBY", "PERCENTOF", "REGEXTEST", "REGEXEXTRACT",
  "REGEXREPLACE", "TRIMRANGE", "IMAGE", "COT", "ACOT", "ACOTH", "COVARIANCE.P", "COVARIANCE.S", "NORM.S.DIST", "NORM.S.INV", "STDEV.P", "STDEV.S",
]);
/** _xlfn._xlws. 를 붙이는 함수 (워크시트 전용 동적 배열 함수) */
const WORKSHEET_FUTURE = new Set(["FILTER", "SORT", "SORTBY"]);

/** 함수 이름 토큰만 바꾼다 */
const rewriteFunctions = (text, rename) => {
  let tokens;
  try {
    tokens = tokenize(text);
  } catch {
    return text;
  }
  let out = "";
  let last = 0;
  for (const token of tokens) {
    if (token.type !== "func") continue;
    const next = rename(token.text);
    if (next === token.text) continue;
    out += text.slice(last, token.start) + next;
    last = token.end;
  }
  return last ? out + text.slice(last) : text;
};

/** 파일에 쓸 수식 글: 새 함수에 _xlfn. 접두사를 붙인다 */
export const toFileFormula = (text) =>
  rewriteFunctions(text, (name) => {
    const upper = name.toUpperCase();
    if (upper.startsWith("_XLFN.") || upper.startsWith("_XLWS.")) return name;
    // 파일에서 접두사를 달고 읽은 함수는 (이 목록에 없어도) 같은 접두사로 다시 쓴다: 엑셀이 #NAME?으로 읽지 않게
    const seen = SEEN_PREFIXES.get(upper);
    if (seen) return `${seen}${name}`;
    if (WORKSHEET_FUTURE.has(upper)) return `_xlfn._xlws.${name}`;
    return FUTURE_FUNCTIONS.has(upper) ? `_xlfn.${name}` : name;
  });

/** 파일에서 본 함수 이름(대문자) → 접두사 ("_xlfn." 또는 "_xlfn._xlws.") */
const SEEN_PREFIXES = new Map();

/** 파일에서 읽은 수식 글: 접두사를 뗀다 (화면·AI에 보일 글) */
export const fromFileFormula = (text) =>
  /_xl(fn|ws)\./i.test(text)
    ? rewriteFunctions(text, (name) => {
        const prefix = /^(_xlfn\.|_xlws\.)+/i.exec(name)?.[0];
        if (!prefix) return name;
        const base = name.slice(prefix.length);
        if (!SEEN_PREFIXES.has(base.toUpperCase())) SEEN_PREFIXES.set(base.toUpperCase(), prefix);
        return base;
      })
    : text;
