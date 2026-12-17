// 수식 글(앞의 "=" 뺀 것)을 토큰으로 나누고 AST로 바꾼다.
//
// 토큰은 원래 글의 위치(start, end)를 가지므로 transform.js가 참조만 바꾸고 나머지 글은 그대로 둘 수 있다.
// 연산자 우선순위는 엑셀과 같다: 참조 연산(: 교차) > 음수 부호 > % > ^ > * / > + - > & > 비교. ^는 왼쪽부터 묶는다 (2^3^2 = 64).
import { MAX_COLS, MAX_ROWS, colToName, nameToCol, toA1 } from "./refs.js";

export class FormulaSyntaxError extends Error {}

const ERROR_LITERAL = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!)/i;
const IDENT = /^(?:[A-Za-z_\\]|[^\x00-\x7F])(?:[A-Za-z0-9_.\\]|[^\x00-\x7F])*/;
const IDENT_CHAR = /[A-Za-z0-9_.]|[^\x00-\x7F]/;
const AREA = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7}):(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})/;
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})/;
const COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/;
const ROWS = /^(\$?)([0-9]{1,7}):(\$?)([0-9]{1,7})/;
const NUMBER = /^(?:[0-9]+\.?[0-9]*|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/;
const OPERATORS = ["<=", ">=", "<>", "<", ">", "=", "+", "-", "*", "/", "^", "&", "%", ":", "@"];

/** 수식 안 숫자 글 → 숫자. 엑셀처럼 유효 숫자 15자리 뒤는 버린다 (12345678901234567 → 12345678901234500) */
const excelNumber = (text) => {
  const [mantissa, exponent = "0"] = text.split(/[eE]/);
  const [whole, fraction = ""] = mantissa.split(".");
  const digits = whole + fraction;
  const leading = /^0*/.exec(digits)[0].length;
  if (digits.length - leading <= 15) return Number(text);
  const kept = digits.slice(0, leading + 15).padEnd(digits.length, "0");
  return Number(`${kept.slice(0, whole.length) || "0"}.${kept.slice(whole.length)}e${exponent}`);
};

const validCol = (col) => col >= 0 && col < MAX_COLS;
const validRow = (row) => row >= 0 && row < MAX_ROWS;
/** 참조 뒤에 이름 글자나 '('가 바로 오면 참조가 아니다 (LOG10( 같은 함수, A1B 같은 이름) */
const endsRef = (text, index) => index >= text.length || (!IDENT_CHAR.test(text[index]) && text[index] !== "(" && text[index] !== "!" && text[index] !== "[");

/** 위치 index에서 참조 몸통(A1, A1:B2, A:C, 2:4)을 읽는다 */
const readRefBody = (text, index) => {
  const rest = text.slice(index);
  let match = AREA.exec(rest);
  if (match && endsRef(text, index + match[0].length)) {
    const a = { col: nameToCol(match[2]), row: Number(match[4]) - 1, colAbs: match[1] === "$", rowAbs: match[3] === "$" };
    const b = { col: nameToCol(match[6]), row: Number(match[8]) - 1, colAbs: match[5] === "$", rowAbs: match[7] === "$" };
    if (validCol(a.col) && validCol(b.col) && validRow(a.row) && validRow(b.row)) return { kind: "area", a, b, length: match[0].length };
  }
  match = CELL.exec(rest);
  if (match && endsRef(text, index + match[0].length)) {
    // A1 뒤에 ':'이 오지만 A1:B2 꼴이 아니면 (A1:INDEX(…)) 칸 하나로 읽고 ':'은 연산자로 둔다
    const a = { col: nameToCol(match[2]), row: Number(match[4]) - 1, colAbs: match[1] === "$", rowAbs: match[3] === "$" };
    if (validCol(a.col) && validRow(a.row)) return { kind: "cell", a, b: a, length: match[0].length };
  }
  match = COLS.exec(rest);
  if (match && endsRef(text, index + match[0].length)) {
    const a = { col: nameToCol(match[2]), colAbs: match[1] === "$" };
    const b = { col: nameToCol(match[4]), colAbs: match[3] === "$" };
    if (validCol(a.col) && validCol(b.col)) return { kind: "cols", a, b, length: match[0].length };
  }
  match = ROWS.exec(rest);
  if (match && endsRef(text, index + match[0].length)) {
    const a = { row: Number(match[2]) - 1, rowAbs: match[1] === "$" };
    const b = { row: Number(match[4]) - 1, rowAbs: match[3] === "$" };
    if (validRow(a.row) && validRow(b.row)) return { kind: "rows", a, b, length: match[0].length };
  }
  return null;
};

/** 참조 몸통 글 (kind와 a·b로 다시 만든다) */
export const refBodyText = (ref) => {
  const col = (part) => `${part.colAbs ? "$" : ""}${colToName(part.col)}`;
  const row = (part) => `${part.rowAbs ? "$" : ""}${part.row + 1}`;
  if (ref.kind === "cell") return toA1(ref.a.row, ref.a.col, ref.a);
  if (ref.kind === "area") return `${toA1(ref.a.row, ref.a.col, ref.a)}:${toA1(ref.b.row, ref.b.col, ref.b)}`;
  if (ref.kind === "cols") return `${col(ref.a)}:${col(ref.b)}`;
  return `${row(ref.a)}:${row(ref.b)}`;
};

/** 따옴표로 감싼 시트 이름 '…' 읽기 → { name, end(닫는 ' 다음) } */
const readQuoted = (text, index) => {
  let cursor = index + 1;
  let name = "";
  while (cursor < text.length) {
    if (text[cursor] === "'") {
      if (text[cursor + 1] === "'") {
        name += "'";
        cursor += 2;
        continue;
      }
      return { name, end: cursor + 1 };
    }
    name += text[cursor];
    cursor += 1;
  }
  throw new FormulaSyntaxError("시트 이름 따옴표가 닫히지 않았어요.");
};

/** 대괄호 [ … ] 짝 맞춰 읽기 → 닫는 ] 다음 위치 */
const readBrackets = (text, index) => {
  let depth = 0;
  for (let cursor = index; cursor < text.length; cursor += 1) {
    if (text[cursor] === "'" && depth > 0) {
      cursor += 1; // 표 참조 안의 '는 다음 글자를 그대로 쓴다
      continue;
    }
    if (text[cursor] === "[") depth += 1;
    else if (text[cursor] === "]") {
      depth -= 1;
      if (depth === 0) return cursor + 1;
    }
  }
  throw new FormulaSyntaxError("대괄호가 닫히지 않았어요.");
};

/** 참조 끝 뒤의 외부·DDE 꼬리를 먹는다 (A0, 'A1' 등). 다음 구분자까지 */
const readUntilDelimiter = (text, index) => {
  let cursor = index;
  while (cursor < text.length && !/[\s,;()+\-*/^&=<>{}]/.test(text[cursor])) {
    if (text[cursor] === "'") cursor = readQuoted(text, cursor).end;
    else cursor += 1;
  }
  return cursor;
};

/**
 * 수식 글 → 토큰 배열. 각 토큰: { type, text, start, end, … }
 * type: number string bool error ref name func op paren comma semicolon brace space external structured unsupported
 */
export const tokenize = (input) => {
  const text = String(input);
  const tokens = [];
  let index = 0;
  const push = (type, start, end, extra = {}) => tokens.push({ type, text: text.slice(start, end), start, end, ...extra });

  /** 시트 이름 접두사 뒤의 참조·이름·#REF! */
  const afterPrefix = (start, bodyStart, sheet) => {
    const body = readRefBody(text, bodyStart);
    if (body) {
      push("ref", start, bodyStart + body.length, { prefix: text.slice(start, bodyStart), sheet, kind: body.kind, a: body.a, b: body.b });
      return bodyStart + body.length;
    }
    const error = ERROR_LITERAL.exec(text.slice(bodyStart));
    if (error) {
      push("error", start, bodyStart + error[0].length, { value: `#${error[1].toUpperCase()}`, prefix: text.slice(start, bodyStart), sheet });
      return bodyStart + error[0].length;
    }
    const ident = IDENT.exec(text.slice(bodyStart));
    if (ident) {
      push("name", start, bodyStart + ident[0].length, { name: ident[0], sheet, prefix: text.slice(start, bodyStart) });
      return bodyStart + ident[0].length;
    }
    throw new FormulaSyntaxError(`'${sheet}!' 뒤에 참조가 없어요.`);
  };

  while (index < text.length) {
    const ch = text[index];
    const start = index;
    if (/\s/.test(ch)) {
      while (index < text.length && /\s/.test(text[index])) index += 1;
      push("space", start, index);
      continue;
    }
    if (ch === '"') {
      let cursor = index + 1;
      let value = "";
      for (;;) {
        if (cursor >= text.length) throw new FormulaSyntaxError("글자 따옴표가 닫히지 않았어요.");
        if (text[cursor] === '"') {
          if (text[cursor + 1] === '"') {
            value += '"';
            cursor += 2;
            continue;
          }
          break;
        }
        value += text[cursor];
        cursor += 1;
      }
      index = cursor + 1;
      push("string", start, index, { value });
      continue;
    }
    if (ch === "#") {
      const match = ERROR_LITERAL.exec(text.slice(index));
      if (!match) throw new FormulaSyntaxError(`알 수 없는 오류 값: ${text.slice(index, index + 8)}`);
      index += match[0].length;
      push("error", start, index, { value: `#${match[1].toUpperCase()}` });
      continue;
    }
    if (ch === "'") {
      const { name, end } = readQuoted(text, index);
      if (text[end] !== "!") throw new FormulaSyntaxError("따옴표 시트 이름 뒤에 !가 없어요.");
      if (/[[\]]/.test(name) || /^[A-Za-z]:\\|^\\\\|^https?:/i.test(name)) {
        index = readUntilDelimiter(text, end + 1);
        push("external", start, index);
        continue;
      }
      if (name.includes(":")) {
        index = readUntilDelimiter(text, end + 1);
        push("unsupported", start, index, { reason: "여러 시트 참조" });
        continue;
      }
      index = afterPrefix(start, end + 1, name);
      continue;
    }
    if (ch === "[") {
      const close = readBrackets(text, index);
      const ident = IDENT.exec(text.slice(close));
      if (ident && text[close + ident[0].length] === "!") {
        index = readUntilDelimiter(text, close + ident[0].length + 1);
        push("external", start, index);
        continue;
      }
      index = close;
      push("structured", start, index);
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      const rows = ROWS.exec(text.slice(index));
      if (rows && endsRef(text, index + rows[0].length)) {
        const body = readRefBody(text, index);
        if (body) {
          index += body.length;
          push("ref", start, index, { prefix: "", sheet: null, kind: body.kind, a: body.a, b: body.b });
          continue;
        }
      }
      const number = NUMBER.exec(text.slice(index));
      if (!number) throw new FormulaSyntaxError(`숫자를 읽지 못했어요: ${text.slice(index, index + 8)}`);
      index += number[0].length;
      push("number", start, index, { value: excelNumber(number[0]) });
      continue;
    }
    if (ch === "$" || IDENT.test(text.slice(index, index + 1)) || ch === "\\") {
      // 시트 이름 접두사 (Sheet1!, Sheet1:Sheet3!, cmd|'…'!)
      const ident = IDENT.exec(text.slice(index));
      if (ident && ch !== "$") {
        const after = index + ident[0].length;
        if (text[after] === "!") {
          index = afterPrefix(start, after + 1, ident[0]);
          continue;
        }
        if (text[after] === "|") {
          index = readUntilDelimiter(text, after + 1);
          push("external", start, index, { dde: true });
          continue;
        }
        if (text[after] === ":") {
          const second = IDENT.exec(text.slice(after + 1));
          if (second && text[after + 1 + second[0].length] === "!") {
            index = readUntilDelimiter(text, after + 2 + second[0].length);
            push("unsupported", start, index, { reason: "여러 시트 참조" });
            continue;
          }
        }
      }
      const body = readRefBody(text, index);
      if (body) {
        index += body.length;
        push("ref", start, index, { prefix: "", sheet: null, kind: body.kind, a: body.a, b: body.b });
        continue;
      }
      if (!ident) throw new FormulaSyntaxError(`읽지 못한 글자: ${ch}`);
      index += ident[0].length;
      let look = index;
      while (look < text.length && /\s/.test(text[look])) look += 1;
      if (text[look] === "(") {
        push("func", start, index, { name: ident[0] });
        continue;
      }
      if (text[index] === "[") {
        index = readBrackets(text, index);
        push("structured", start, index);
        continue;
      }
      if (/^(TRUE|FALSE)$/i.test(ident[0])) {
        push("bool", start, index, { value: ident[0].toUpperCase() === "TRUE" });
        continue;
      }
      push("name", start, index, { name: ident[0], sheet: null, prefix: "" });
      continue;
    }
    const op = OPERATORS.find((item) => text.startsWith(item, index));
    if (op) {
      index += op.length;
      push("op", start, index, { op });
      continue;
    }
    if (ch === "(" || ch === ")") {
      index += 1;
      push("paren", start, index);
      continue;
    }
    if (ch === "{" || ch === "}") {
      index += 1;
      push("brace", start, index);
      continue;
    }
    if (ch === ",") {
      index += 1;
      push("comma", start, index);
      continue;
    }
    if (ch === ";") {
      index += 1;
      push("semicolon", start, index);
      continue;
    }
    throw new FormulaSyntaxError(`읽지 못한 글자: ${ch}`);
  }
  return tokens;
};

const COMPARE = new Set(["=", "<>", "<", ">", "<=", ">="]);
const BINARY = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };
const REF_NODES = new Set(["ref", "range", "name"]);

/** 함수 이름: 대문자, _xlfn. / _xlws. 접두사를 뗀다 */
export const normalizeFunctionName = (name) => String(name).toUpperCase().replace(/^(_XLFN\.|_XLWS\.)+/, "");

const refNode = (token) => {
  const { kind, a, b, sheet } = token;
  if (kind === "cell") return { type: "ref", sheet, row: a.row, col: a.col, rowAbs: a.rowAbs, colAbs: a.colAbs };
  if (kind === "area") {
    return {
      type: "range",
      sheet,
      top: Math.min(a.row, b.row),
      left: Math.min(a.col, b.col),
      bottom: Math.max(a.row, b.row),
      right: Math.max(a.col, b.col),
      whole: null,
      start: a,
      end: b,
    };
  }
  if (kind === "cols") {
    return { type: "range", sheet, top: 0, bottom: MAX_ROWS - 1, left: Math.min(a.col, b.col), right: Math.max(a.col, b.col), whole: "col", start: a, end: b };
  }
  return { type: "range", sheet, left: 0, right: MAX_COLS - 1, top: Math.min(a.row, b.row), bottom: Math.max(a.row, b.row), whole: "row", start: a, end: b };
};

/** 수식 글 → AST */
export const parseFormula = (input) => {
  const source = String(input ?? "").replace(/^\s*=/, "");
  const all = tokenize(source);
  const tokens = all.filter((token) => token.type !== "space");
  // 교차 연산자(띄어쓰기)를 알려고 각 토큰 앞이 띄어쓰기였는지 적는다
  for (let i = 0, j = 0; i < all.length; i += 1) {
    if (all[i].type === "space") continue;
    tokens[j].spaceBefore = i > 0 && all[i - 1].type === "space";
    j += 1;
  }
  let pos = 0;
  const peek = () => tokens[pos];
  const next = () => tokens[pos++];
  const isOp = (token, op) => token && token.type === "op" && token.op === op;
  const expect = (type, text) => {
    const token = next();
    if (!token || token.type !== type || (text && token.text !== text)) throw new FormulaSyntaxError(`'${text || type}'가 있어야 해요.`);
    return token;
  };

  const startsOperand = (token) => token && (["ref", "name", "func", "number", "string", "bool", "error", "external", "structured", "unsupported"].includes(token.type) || token.text === "(");

  const parseArray = () => {
    const rows = [[]];
    for (;;) {
      let token = next();
      if (!token) throw new FormulaSyntaxError("배열 상수가 닫히지 않았어요.");
      let sign = 1;
      while (isOp(token, "-") || isOp(token, "+")) {
        if (token.op === "-") sign = -sign;
        token = next();
      }
      if (token.type === "number") rows.at(-1).push({ type: "number", value: sign * token.value });
      else if (token.type === "string") rows.at(-1).push({ type: "string", value: token.value });
      else if (token.type === "bool") rows.at(-1).push({ type: "bool", value: token.value });
      else if (token.type === "error") rows.at(-1).push({ type: "error", value: token.value });
      else throw new FormulaSyntaxError("배열 상수에는 숫자·글자·논리·오류 값만 쓸 수 있어요.");
      const sep = next();
      if (!sep) throw new FormulaSyntaxError("배열 상수가 닫히지 않았어요.");
      if (sep.type === "brace" && sep.text === "}") break;
      if (sep.type === "semicolon") rows.push([]);
      else if (sep.type !== "comma") throw new FormulaSyntaxError("배열 상수 구분자가 잘못됐어요.");
    }
    if (rows.some((row) => row.length !== rows[0].length)) throw new FormulaSyntaxError("배열 상수의 줄 길이가 달라요.");
    return { type: "array", rows };
  };

  const parsePrimary = () => {
    const token = next();
    if (!token) throw new FormulaSyntaxError("수식이 끝나지 않았어요.");
    switch (token.type) {
      case "number":
        return { type: "number", value: token.value };
      case "string":
        return { type: "string", value: token.value };
      case "bool":
        return { type: "bool", value: token.value };
      case "error":
        return { type: "error", value: token.value };
      case "ref":
        return refNode(token);
      case "name":
        return { type: "name", name: token.name, sheet: token.sheet ?? null };
      case "external":
        return { type: "external", raw: token.text, dde: !!token.dde };
      case "structured":
        return { type: "structured", raw: token.text };
      case "unsupported":
        return { type: "unsupported", raw: token.text, reason: token.reason };
      case "func": {
        expect("paren", "(");
        const args = [];
        if (peek()?.text === ")") {
          next();
        } else {
          for (;;) {
            const head = peek();
            if (head && (head.type === "comma" || head.type === "semicolon" || head.text === ")")) args.push({ type: "missing" });
            else args.push(parseExpression(0));
            const sep = next();
            if (!sep) throw new FormulaSyntaxError(`${token.name}( 괄호가 닫히지 않았어요.`);
            if (sep.text === ")") break;
            if (sep.type !== "comma" && sep.type !== "semicolon") throw new FormulaSyntaxError(`${token.name} 인수 사이에 쉼표가 있어야 해요.`);
          }
        }
        return { type: "func", name: normalizeFunctionName(token.name), raw: token.name, args };
      }
      case "paren": {
        if (token.text !== "(") throw new FormulaSyntaxError("괄호 짝이 맞지 않아요.");
        const inner = parseExpression(0);
        const close = next();
        if (!close || close.text !== ")") {
          if (close && close.type === "comma") throw new FormulaSyntaxError("합집합 참조 (A1,B1)는 아직 쓸 수 없어요.");
          throw new FormulaSyntaxError("괄호가 닫히지 않았어요.");
        }
        return inner;
      }
      case "brace":
        if (token.text !== "{") throw new FormulaSyntaxError("중괄호 짝이 맞지 않아요.");
        return parseArray();
      default:
        throw new FormulaSyntaxError(`여기에 '${token.text}'가 올 수 없어요.`);
    }
  };

  /** 참조 연산: A1:B2(함수 결과와), 교차(띄어쓰기) */
  const parseReference = () => {
    let left = parsePrimary();
    for (;;) {
      const token = peek();
      if (isOp(token, ":")) {
        next();
        left = { type: "binary", op: ":", left, right: parsePrimary() };
        continue;
      }
      if (token && token.spaceBefore && startsOperand(token) && (REF_NODES.has(left.type) || (left.type === "binary" && left.op === ":")) && token.type !== "func" && (token.type === "ref" || token.type === "name")) {
        left = { type: "binary", op: " ", left, right: parsePrimary() };
        continue;
      }
      return left;
    }
  };

  const parseUnary = () => {
    const token = peek();
    if (isOp(token, "-") || isOp(token, "+") || isOp(token, "@")) {
      next();
      return { type: "unary", op: token.op, arg: parseUnary() };
    }
    let node = parseReference();
    while (isOp(peek(), "%")) {
      next();
      node = { type: "percent", arg: node };
    }
    return node;
  };

  function parseExpression(minPrec) {
    let left = parseUnary();
    for (;;) {
      const token = peek();
      if (!token || token.type !== "op" || !BINARY[token.op]) return left;
      const prec = BINARY[token.op];
      if (prec < minPrec) return left;
      next();
      const right = parseExpression(prec + 1);
      left = { type: "binary", op: token.op, left, right };
    }
  }

  if (!tokens.length) throw new FormulaSyntaxError("수식이 비었어요.");
  const ast = parseExpression(0);
  if (pos < tokens.length) throw new FormulaSyntaxError(`'${tokens[pos].text}' 앞에 연산자가 빠졌어요.`);
  return ast;
};

/** AST를 차례로 돈다 */
export const walkAst = (node, visit) => {
  if (!node || typeof node !== "object") return;
  visit(node);
  if (node.args) node.args.forEach((arg) => walkAst(arg, visit));
  if (node.arg) walkAst(node.arg, visit);
  if (node.left) walkAst(node.left, visit);
  if (node.right) walkAst(node.right, visit);
};

/** 수식에 쓴 함수 이름 (대문자) */
export const functionNames = (ast) => {
  const names = new Set();
  walkAst(ast, (node) => {
    if (node.type === "func") names.add(node.name);
  });
  return names;
};

export { COMPARE };
