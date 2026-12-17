// 수식 계산기: AST와 ctx(모델이 넣어 주는 칸 읽기 통로)로 값 하나를 낸다.
//
// ctx: { sheet, row, col, cell(sheet, row, col), resolveSheet(name), usedRange(sheet), name(name, sheet), now(), date1904, random?() }
// 범위는 RangeRef로 함수에 넘겨 필요할 때 칸을 읽는다. 연산자는 범위·배열에 원소별로 동작한다 (SUMPRODUCT((A1:A3>1)*B1:B3)).
// 맨 위 결과가 범위·배열이면 엑셀 예전 방식처럼 지금 행·열과 겹치는 칸 하나를 고른다(암묵적 교차).
import { FUNCTIONS, LAZY_FUNCTIONS } from "./functions.js";
import {
  ERRORS,
  FormulaError,
  MISSING,
  Matrix,
  RangeRef,
  compareValues,
  err,
  implicit,
  isError,
  toMatrix,
  toNumber,
  toText,
} from "./values.js";

export { ERRORS, FormulaError, isError };

const MAX_NAME_DEPTH = 32;

/** 범위가 가리키는 시트 이름 (없으면 null → #REF!) */
const sheetOf = (node, ctx) => (node.sheet == null ? ctx.sheet : ctx.resolveSheet ? ctx.resolveSheet(node.sheet) : node.sheet);

const checkNumber = (value) => (Number.isFinite(value) ? value : err(ERRORS.NUM));

/** 숫자 둘의 연산 */
const arithmetic = (op, a, b) => {
  const x = toNumber(a);
  if (isError(x)) return x;
  const y = toNumber(b);
  if (isError(y)) return y;
  switch (op) {
    case "+":
      return checkNumber(x + y);
    case "-":
      return checkNumber(x - y);
    case "*":
      return checkNumber(x * y);
    case "/":
      return y === 0 ? err(ERRORS.DIV0) : checkNumber(x / y);
    default: {
      if (x === 0 && y < 0) return err(ERRORS.DIV0);
      if (x === 0 && y === 0) return err(ERRORS.NUM);
      const result = x ** y;
      return Number.isNaN(result) ? err(ERRORS.NUM) : checkNumber(result);
    }
  }
};

/** 값 둘의 이항 연산 (하나짜리) */
const scalarBinary = (op, a, b) => {
  const left = a === MISSING ? null : a;
  const right = b === MISSING ? null : b;
  if (isError(left)) return left;
  if (isError(right)) return right;
  if (op === "&") {
    const x = toText(left);
    if (isError(x)) return x;
    const y = toText(right);
    if (isError(y)) return y;
    return x + y;
  }
  if (op === "=" || op === "<>" || op === "<" || op === ">" || op === "<=" || op === ">=") {
    const order = compareValues(left, right);
    switch (op) {
      case "=":
        return order === 0;
      case "<>":
        return order !== 0;
      case "<":
        return order < 0;
      case ">":
        return order > 0;
      case "<=":
        return order <= 0;
      default:
        return order >= 0;
    }
  }
  return arithmetic(op, left, right);
};

/** 배열 원소별로 (크기가 1인 쪽은 퍼뜨리고, 모자란 칸은 #N/A) */
export const elementwise = (a, b, fn, ctx) => {
  const arrayA = a instanceof RangeRef || a instanceof Matrix;
  const arrayB = b instanceof RangeRef || b instanceof Matrix;
  if (!arrayA && !arrayB) return fn(a, b);
  const left = arrayA ? toMatrix(a, ctx) : null;
  const right = arrayB ? toMatrix(b, ctx) : null;
  const height = Math.max(left?.height ?? 1, right?.height ?? 1);
  const width = Math.max(left?.width ?? 1, right?.width ?? 1);
  const pick = (matrix, scalar, row, col) => {
    if (!matrix) return scalar;
    const r = matrix.height === 1 ? 0 : row;
    const c = matrix.width === 1 ? 0 : col;
    return r < matrix.height && c < matrix.width ? matrix.rows[r][c] : err(ERRORS.NA);
  };
  const rows = [];
  for (let row = 0; row < height; row += 1) {
    const line = [];
    for (let col = 0; col < width; col += 1) line.push(fn(pick(left, a, row, col), pick(right, b, row, col)));
    rows.push(line);
  }
  // 범위에서 온 배열이면 자리를 남겨 맨 위에서 암묵적 교차를 할 수 있게 한다
  const source = [left, right].find((matrix) => matrix?.origin && matrix.height === height && matrix.width === width);
  return new Matrix(rows, source ? source.origin : null);
};

/** 하나짜리 함수를 배열에 원소별로 */
export const mapValues = (value, fn, ctx) => {
  if (!(value instanceof RangeRef) && !(value instanceof Matrix)) return fn(value);
  const matrix = toMatrix(value, ctx);
  return new Matrix(
    matrix.rows.map((row) => row.map(fn)),
    matrix.origin
  );
};

const rangeOf = (value) => (value instanceof RangeRef ? value : null);

/** 노드 하나 계산 (범위·배열이 나올 수 있다) */
export const evaluateNode = (node, ctx) => {
  switch (node.type) {
    case "number":
    case "string":
    case "bool":
      return node.value;
    case "error":
      return err(node.value);
    case "missing":
      return MISSING;
    case "ref": {
      const sheet = sheetOf(node, ctx);
      if (!sheet) return err(ERRORS.REF);
      return new RangeRef(sheet, node.row, node.col, node.row, node.col);
    }
    case "range": {
      const sheet = sheetOf(node, ctx);
      if (!sheet) return err(ERRORS.REF);
      return new RangeRef(sheet, node.top, node.left, node.bottom, node.right, node.whole);
    }
    case "name": {
      const depth = ctx.nameDepth || 0;
      if (depth > MAX_NAME_DEPTH) return err(ERRORS.NAME);
      const ast = ctx.name ? ctx.name(node.name, node.sheet == null ? ctx.sheet : node.sheet) : null;
      if (!ast) return err(ERRORS.NAME);
      return evaluateNode(ast, { ...ctx, nameDepth: depth + 1 });
    }
    case "array":
      return new Matrix(node.rows.map((row) => row.map((item) => (item.type === "error" ? err(item.value) : item.value))));
    case "external":
      return err(ERRORS.REF);
    case "structured": {
      // 표 참조 → 칸 범위 (calc.js가 통합 문서의 표로 푼다)
      const range = ctx.structured ? ctx.structured(node.raw) : null;
      return range ? new RangeRef(ctx.resolveSheet ? ctx.resolveSheet(range.sheet) ?? range.sheet : range.sheet, range.top, range.left, range.bottom, range.right) : err(ERRORS.REF);
    }
    case "unsupported":
      return err(ERRORS.NAME);
    case "percent":
      return mapValues(evaluateNode(node.arg, ctx), (value) => (isError(value) ? value : arithmetic("/", value, 100)), ctx);
    case "unary": {
      const value = evaluateNode(node.arg, ctx);
      if (node.op === "@") return implicit(value, ctx);
      if (node.op === "+") return value;
      return mapValues(value, (item) => (isError(item) ? item : arithmetic("*", item === MISSING ? null : item, -1)), ctx);
    }
    case "binary": {
      if (node.op === ":" || node.op === " ") {
        const left = rangeOf(evaluateNode(node.left, ctx));
        const right = rangeOf(evaluateNode(node.right, ctx));
        if (!left || !right || left.sheet !== right.sheet) return err(ERRORS.VALUE);
        if (node.op === ":") {
          return new RangeRef(left.sheet, Math.min(left.top, right.top), Math.min(left.left, right.left), Math.max(left.bottom, right.bottom), Math.max(left.right, right.right));
        }
        const top = Math.max(left.top, right.top);
        const leftCol = Math.max(left.left, right.left);
        const bottom = Math.min(left.bottom, right.bottom);
        const rightCol = Math.min(left.right, right.right);
        if (top > bottom || leftCol > rightCol) return err(ERRORS.NULL);
        return new RangeRef(left.sheet, top, leftCol, bottom, rightCol);
      }
      const left = evaluateNode(node.left, ctx);
      const right = evaluateNode(node.right, ctx);
      return elementwise(left, right, (a, b) => scalarBinary(node.op, a, b), ctx);
    }
    case "func": {
      const fn = FUNCTIONS[node.name];
      if (!fn) return err(ERRORS.NAME);
      // INDIRECT("이름")처럼 함수가 AST를 계산해야 할 때
      if (!ctx.evaluate) ctx.evaluate = (ast) => evaluateNode(ast, ctx);
      if (LAZY_FUNCTIONS.has(node.name)) {
        const thunks = node.args.map((arg) => () => evaluateNode(arg, ctx));
        return fn(thunks, ctx);
      }
      return fn(
        node.args.map((arg) => evaluateNode(arg, ctx)),
        ctx
      );
    }
    default:
      return err(ERRORS.NAME);
  }
};

/** 수식 하나 계산 → number | string | boolean | FormulaError (빈 칸 참조는 0) */
export const evaluateFormula = (ast, ctx) => {
  let value;
  try {
    value = implicit(evaluateNode(ast, ctx), ctx);
  } catch (error) {
    if (error instanceof RangeError) return err(ERRORS.CALC); // 너무 깊은 재귀
    throw error;
  }
  if (value === null || value === undefined || value === MISSING) return 0;
  if (typeof value === "number") return Number.isFinite(value) ? (Object.is(value, -0) ? 0 : value) : err(ERRORS.NUM);
  if (value instanceof FormulaError || typeof value === "string" || typeof value === "boolean") return value;
  return err(ERRORS.VALUE);
};
