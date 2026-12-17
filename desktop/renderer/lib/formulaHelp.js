// 수식을 칠 때 함수 이름 자동 완성과 인수 도움말. 화면(Grid)과 시험이 함께 쓰는 순수 함수.
// 함수 목록은 계산기(xlsx/formula/functions.js)가 아는 것 그대로다. 인수 설명은 자주 쓰는 함수만 적어 두고, 나머지는 이름만 보인다.
import { SUPPORTED_FUNCTIONS } from "../../xlsx/formula/functions.js";

const NAMES = [...SUPPORTED_FUNCTIONS].sort();

/** 함수 이름 → 인수 이름 (대괄호는 생략 가능, …는 더 넣을 수 있음) */
export const SIGNATURES = {
  SUM: ["수1", "[수2]", "…"],
  AVERAGE: ["수1", "[수2]", "…"],
  COUNT: ["값1", "[값2]", "…"],
  COUNTA: ["값1", "[값2]", "…"],
  COUNTBLANK: ["범위"],
  MAX: ["수1", "[수2]", "…"],
  MIN: ["수1", "[수2]", "…"],
  MEDIAN: ["수1", "[수2]", "…"],
  PRODUCT: ["수1", "[수2]", "…"],
  ROUND: ["수", "자릿수"],
  ROUNDUP: ["수", "자릿수"],
  ROUNDDOWN: ["수", "자릿수"],
  INT: ["수"],
  ABS: ["수"],
  MOD: ["수", "나눌 수"],
  SUMIF: ["범위", "조건", "[합할 범위]"],
  SUMIFS: ["합할 범위", "조건 범위1", "조건1", "[조건 범위2]", "[조건2]", "…"],
  COUNTIF: ["범위", "조건"],
  COUNTIFS: ["조건 범위1", "조건1", "[조건 범위2]", "[조건2]", "…"],
  AVERAGEIF: ["범위", "조건", "[평균 낼 범위]"],
  AVERAGEIFS: ["평균 낼 범위", "조건 범위1", "조건1", "…"],
  MAXIFS: ["최댓값 범위", "조건 범위1", "조건1", "…"],
  MINIFS: ["최솟값 범위", "조건 범위1", "조건1", "…"],
  SUMPRODUCT: ["배열1", "[배열2]", "…"],
  SUBTOTAL: ["함수 번호", "범위1", "[범위2]", "…"],
  IF: ["조건", "참일 때", "[거짓일 때]"],
  IFS: ["조건1", "참일 때1", "[조건2]", "[참일 때2]", "…"],
  IFERROR: ["값", "오류일 때"],
  IFNA: ["값", "#N/A일 때"],
  AND: ["조건1", "[조건2]", "…"],
  OR: ["조건1", "[조건2]", "…"],
  NOT: ["조건"],
  SWITCH: ["식", "값1", "결과1", "[값2]", "[결과2]", "…", "[기본값]"],
  CHOOSE: ["번호", "값1", "[값2]", "…"],
  VLOOKUP: ["찾을 값", "표 범위", "열 번호", "[근삿값 찾기]"],
  HLOOKUP: ["찾을 값", "표 범위", "행 번호", "[근삿값 찾기]"],
  XLOOKUP: ["찾을 값", "찾을 범위", "돌려줄 범위", "[없을 때]", "[맞추는 방법]", "[찾는 방향]"],
  LOOKUP: ["찾을 값", "찾을 범위", "[돌려줄 범위]"],
  INDEX: ["범위", "행 번호", "[열 번호]"],
  MATCH: ["찾을 값", "찾을 범위", "[맞추는 방법]"],
  XMATCH: ["찾을 값", "찾을 범위", "[맞추는 방법]", "[찾는 방향]"],
  OFFSET: ["기준", "옮길 행", "옮길 열", "[높이]", "[너비]"],
  INDIRECT: ["참조 글", "[A1 꼴]"],
  ROW: ["[참조]"],
  COLUMN: ["[참조]"],
  ROWS: ["범위"],
  COLUMNS: ["범위"],
  RANK: ["수", "범위", "[순서]"],
  "RANK.EQ": ["수", "범위", "[순서]"],
  LARGE: ["범위", "k번째"],
  SMALL: ["범위", "k번째"],
  TEXT: ["값", "표시 형식"],
  LEFT: ["글", "[글자 수]"],
  RIGHT: ["글", "[글자 수]"],
  MID: ["글", "시작 위치", "글자 수"],
  LEN: ["글"],
  TRIM: ["글"],
  UPPER: ["글"],
  LOWER: ["글"],
  FIND: ["찾을 글", "글", "[시작 위치]"],
  SEARCH: ["찾을 글", "글", "[시작 위치]"],
  SUBSTITUTE: ["글", "바꿀 글", "새 글", "[몇 번째]"],
  REPLACE: ["글", "시작 위치", "글자 수", "새 글"],
  CONCAT: ["글1", "[글2]", "…"],
  CONCATENATE: ["글1", "[글2]", "…"],
  TEXTJOIN: ["구분자", "빈 칸 무시", "글1", "[글2]", "…"],
  VALUE: ["글"],
  NUMBERSTRING: ["수", "형식(1~3)"],
  TODAY: [],
  NOW: [],
  DATE: ["연", "월", "일"],
  TIME: ["시", "분", "초"],
  YEAR: ["날짜"],
  MONTH: ["날짜"],
  DAY: ["날짜"],
  WEEKDAY: ["날짜", "[번호 매기는 방법]"],
  EDATE: ["시작 날짜", "개월 수"],
  EOMONTH: ["시작 날짜", "개월 수"],
  DATEDIF: ["시작 날짜", "끝 날짜", "단위(\"Y\"·\"M\"·\"D\")"],
  NETWORKDAYS: ["시작 날짜", "끝 날짜", "[휴일]"],
  WORKDAY: ["시작 날짜", "일수", "[휴일]"],
  DAYS: ["끝 날짜", "시작 날짜"],
  PMT: ["이율", "기간 수", "현재 가치", "[미래 가치]", "[납입 시점]"],
  ISBLANK: ["값"],
  ISNUMBER: ["값"],
  ISTEXT: ["값"],
  ISERROR: ["값"],
};

/**
 * 커서 자리에서 본 수식 상태.
 * @returns {null | { prefix: string, start: number, fn: string|null, arg: number }}
 *   prefix: 치고 있는 함수 이름 앞부분(없으면 ""), start: 그 시작 자리, fn·arg: 커서를 감싼 함수와 몇 번째 인수(0부터)
 */
export const formulaContext = (text, caret) => {
  if (typeof text !== "string" || !text.startsWith("=")) return null;
  const before = text.slice(0, caret);
  // 따옴표 안이면 아무것도 하지 않는다
  if ((before.match(/"/g) || []).length % 2 === 1) return null;
  const token = /(^=|[=+\-*/^&(,;<>:%\s])([A-Za-z][A-Za-z0-9._]*)$/.exec(before);
  // 시트 이름·참조(A1, $B$2)·이름 뒤의 '!'는 함수 이름이 아니다
  const prefix = token && !/^[A-Za-z]{1,3}\d+$/.test(token[2]) ? token[2] : "";
  const start = token ? caret - token[2].length : caret;
  // 커서를 감싼 가장 안쪽 '(' 와 그 앞 함수 이름, 같은 깊이의 쉼표 수
  const stack = [];
  let quoted = false;
  for (let i = 1; i < before.length; i += 1) {
    const ch = before[i];
    if (ch === '"') quoted = !quoted;
    if (quoted) continue;
    if (ch === "(") {
      const name = /([A-Za-z][A-Za-z0-9._]*)$/.exec(before.slice(0, i));
      stack.push({ fn: name ? name[1].toUpperCase() : null, arg: 0 });
    } else if (ch === ")") stack.pop();
    else if ((ch === "," || ch === ";") && stack.length) stack[stack.length - 1].arg += 1;
  }
  const inner = stack[stack.length - 1] || null;
  return { prefix, start, fn: inner?.fn || null, arg: inner?.arg ?? 0 };
};

/** 앞부분이 맞는 함수 이름 (먼저 앞부분이 같은 것, 최대 limit개) */
export const suggestFunctions = (prefix, limit = 8) => {
  if (!prefix) return [];
  const upper = prefix.toUpperCase();
  const found = NAMES.filter((name) => name.startsWith(upper));
  if (found.length === 1 && found[0] === upper) return [];
  // 친 이름 그대로인 것, 자주 쓰는 함수(인수 설명이 있는 것), 나머지 가나다(ABC) 차례
  const rank = (name) => (name === upper ? 0 : SIGNATURES[name] ? 1 : 2);
  return found.sort((a, b) => rank(a) - rank(b) || a.localeCompare(b)).slice(0, limit);
};

/** 함수 이름을 고르면: 치던 앞부분을 'NAME('으로 바꾼다 (이미 '('가 뒤에 있으면 그대로 둔다) */
export const acceptFunction = (text, caret, start, name) => {
  const after = text.slice(caret);
  const open = after.startsWith("(") ? "" : "(";
  const next = `${text.slice(0, start)}${name}${open}${after}`;
  return { text: next, caret: start + name.length + 1 };
};

/** 인수 도움말 조각: [{ text, current }] (인수 설명이 없는 함수는 이름만) */
export const signatureParts = (fn, arg) => {
  const args = SIGNATURES[fn];
  if (!args) return null;
  let current = arg;
  // "…"가 있으면 넘치는 인수는 마지막 되풀이 칸에 둔다
  const repeat = args.indexOf("…");
  if (repeat > 0 && arg >= repeat) current = repeat - 1;
  return args.map((text, index) => ({ text, current: index === current }));
};

export const isKnownFunction = (name) => SUPPORTED_FUNCTIONS.has(String(name).toUpperCase());

/** 수식 끝에 닫지 않은 괄호가 있으면 닫아 준다 (엑셀처럼 "=SUM(B2:B6"을 넣으면 "=SUM(B2:B6)") */
export const closeParens = (text) => {
  if (typeof text !== "string" || !text.startsWith("=")) return text;
  let depth = 0;
  let quoted = false;
  for (const ch of text) {
    if (ch === '"') quoted = !quoted;
    else if (!quoted && ch === "(") depth += 1;
    else if (!quoted && ch === ")") depth -= 1;
  }
  return !quoted && depth > 0 ? text + ")".repeat(depth) : text;
};
