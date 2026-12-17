// 통합 문서 다시 계산. 수식 칸을 의존 순서대로(먼저 쓰이는 칸부터) 한 번씩 계산해 sheet.computed에 둔다.
//
// - 이 앱이 계산하지 못하는 수식(모르는 함수, 다른 통합 문서 참조, 풀 수 없는 표 참조, 배열 수식)은 파일에 적힌 계산 값을 그대로 쓴다.
//   그런 수식을 이번에 새로 썼으면 #NAME?이 되고 calcIssues에 남긴다 (엑셀은 열 때 다시 계산한다: workbook.js fullCalcOnLoad).
// - 순환 참조는 #순환! 으로 보이고, 저장할 때는 파일에 있던 값을 그대로 둔다.
// - 긴 연쇄(A2=A1+1 …)에서 재귀가 깊어지지 않도록 미리 순서를 정해 계산한다.
import { parseFormula } from "./formula/parser.js";
import { FormulaError, evaluateFormula } from "./formula/evaluate.js";
import { SUPPORTED_FUNCTIONS } from "./formula/functions.js";
import { formulaDependencies } from "./formula/transform.js";
import { cellKey } from "./workbook.js";
import { kid, kids, relKind } from "./parts.js";
import { resolveStructured } from "./formula/structured.js";
import { parseRangeA1 } from "./formula/refs.js";
import { filterHosts } from "./filter.js";

export const CYCLE = "#순환!";

const analysisCache = new Map();

/** 수식 글 → { ast, calculable, missing: 모르는 함수, error } (같은 글은 한 번만 푼다) */
export const analyzeFormula = (text) => {
  const known = analysisCache.get(text);
  if (known) return known;
  let info;
  try {
    const ast = parseFormula(text);
    const missing = new Set();
    const structured = [];
    let calculable = true;
    const visit = (node) => {
      if (!node || typeof node !== "object") return;
      if (node.type === "func" && !SUPPORTED_FUNCTIONS.has(node.name)) {
        missing.add(node.name);
        calculable = false;
      }
      // 표 참조는 통합 문서의 표로 풀 수 있을 때 계산한다 (recalculate가 칸마다 확인)
      if (node.type === "structured") structured.push(node.raw);
      if (node.type === "external" || node.type === "unsupported") calculable = false;
      for (const value of Object.values(node)) {
        if (Array.isArray(value)) value.forEach((item) => (Array.isArray(item) ? item.forEach(visit) : visit(item)));
        else if (value && typeof value === "object" && value.type) visit(value);
      }
    };
    visit(ast);
    info = { ast, calculable, missing: [...missing], structured, error: null };
  } catch (error) {
    info = { ast: null, calculable: false, missing: [], structured: [], error: error.message };
  }
  if (analysisCache.size > 50000) analysisCache.clear();
  analysisCache.set(text, info);
  return info;
};

/**
 * 모두 다시 계산한다.
 * @param {import("./workbook.js").Workbook} wb
 * @returns {{ formulas: number, calculated: number, kept: number, cycles: number, missing: string[] }}
 */
export const recalculate = (wb, { now = new Date() } = {}) => {
  const sheets = wb.worksheets;
  const byName = new Map(sheets.map((sheet) => [sheet.name.toLowerCase(), sheet]));
  const sheetIndex = new Map(wb.sheets.map((sheet, index) => [sheet, index]));
  const used = new Map();
  const usedRange = (sheet) => {
    if (!used.has(sheet)) used.set(sheet, sheet.usedRange({ withStyles: false }));
    return used.get(sheet);
  };

  // 표(Table): 이름(소문자) → { name, sheet, ref, header, totals, columns } (표 참조 표1[수량]·[@단가]를 풀 때 쓴다)
  const tables = new Map();
  for (const sheet of sheets) {
    if (!sheet.path) continue;
    for (const rel of wb.pkg.rels(sheet.path)) {
      if (relKind(rel.type) !== "table" || !rel.path || !wb.pkg.has(rel.path)) continue;
      const root = wb.pkg.xml(rel.path)?.root;
      const ref = root ? parseRangeA1(root.attrs.ref || "") : null;
      if (!ref) continue;
      const info = {
        name: root.attrs.displayName || root.attrs.name || "",
        sheet: sheet.name,
        ref,
        header: root.attrs.headerRowCount === undefined ? 1 : Number(root.attrs.headerRowCount) || 0,
        totals: Number(root.attrs.totalsRowCount) || 0,
        columns: kids(kid(root, "tableColumns"), "tableColumn").map((column) => column.attrs.name || ""),
      };
      for (const key of [root.attrs.displayName, root.attrs.name]) if (key) tables.set(key.toLowerCase(), info);
    }
  }

  // 정의된 이름
  const names = wb.definedNames;
  const nameAst = new Map();
  const findName = (name, sheet) => {
    const lower = name.toLowerCase();
    const index = sheetIndex.get(sheet);
    const found = names.find((item) => item.name.toLowerCase() === lower && item.localSheet === index) || names.find((item) => item.name.toLowerCase() === lower && item.localSheet === null);
    if (!found) return null;
    if (!nameAst.has(found)) {
      const info = analyzeFormula(found.text);
      nameAst.set(found, info.ast);
    }
    return nameAst.get(found);
  };

  // 수식 칸 모으기
  const nodes = [];
  const nodeOf = new Map(sheets.map((sheet) => [sheet, new Map()]));
  const missing = new Set();
  let kept = 0;
  for (const sheet of sheets) {
    sheet.computed = new Map();
    for (const [key, cell] of sheet.cells) {
      if (cell.f === null) continue;
      const info = analyzeFormula(cell.f);
      // 사람·AI가 이번에 쓴 수식만 "새 수식"이다. 행 넣기·시트 이름 바꾸기로 참조만 옮겨진 수식은 파일 값을 그대로 보여 준다
      // (엑셀은 아는 함수인데 이 앱이 모르는 함수를 쓴 수식이 행을 넣자마자 #NAME?으로 보이지 않게)
      const fresh = !!cell.user;
      const tablesOk = !info.structured.length || info.structured.every((raw) => resolveStructured(raw, { sheet: sheet.name, row: cell.row, col: cell.col }, tables));
      if (cell.fk === "array" || cell.fk === "dataTable" || ((!info.calculable || !info.ast || !tablesOk) && !fresh)) {
        sheet.computed.set(key, cell.cached ?? cell.v ?? null);
        kept += 1;
        continue;
      }
      info.missing.forEach((name) => missing.add(name));
      const node = { sheet, key, cell, info, deps: [], state: 0, cycle: false };
      nodes.push(node);
      nodeOf.get(sheet).set(key, node);
    }
  }

  // 열마다 수식 칸의 행 (범위 안의 수식 칸을 빨리 찾으려고)
  const columns = new Map();
  for (const node of nodes) {
    let byCol = columns.get(node.sheet);
    if (!byCol) columns.set(node.sheet, (byCol = new Map()));
    const col = node.cell.col;
    if (!byCol.has(col)) byCol.set(col, []);
    byCol.get(col).push(node.cell.row);
  }
  for (const byCol of columns.values()) for (const rows of byCol.values()) rows.sort((a, b) => a - b);
  const lowerBound = (rows, value) => {
    let lo = 0;
    let hi = rows.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (rows[mid] < value) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };

  const depsOfAst = (ast, sheet, out, seenNames = new Set(), at = null) => {
    for (const dep of formulaDependencies(ast, sheet.name)) out.push(dep);
    const visit = (node) => {
      if (!node || typeof node !== "object") return;
      if (node.type === "structured" && at) {
        const range = resolveStructured(node.raw, at, tables);
        if (range) out.push(range);
      }
      if (node.type === "name" && !seenNames.has(node.name.toLowerCase())) {
        seenNames.add(node.name.toLowerCase());
        const target = findName(node.name, sheet);
        if (target) depsOfAst(target, sheet, out, seenNames, at);
      }
      for (const value of Object.values(node)) {
        if (Array.isArray(value)) value.forEach((item) => (Array.isArray(item) ? item.forEach(visit) : visit(item)));
        else if (value && typeof value === "object" && value.type) visit(value);
      }
    };
    visit(ast);
  };

  for (const node of nodes) {
    const deps = [];
    depsOfAst(node.info.ast, node.sheet, deps, new Set(), { sheet: node.sheet.name, row: node.cell.row, col: node.cell.col });
    for (const dep of deps) {
      const target = dep.sheet ? byName.get(String(dep.sheet).toLowerCase()) : node.sheet;
      if (!target) continue;
      const byCol = columns.get(target);
      if (!byCol) continue;
      const area = usedRange(target);
      if (!area) continue;
      const top = Math.max(dep.top, area.top);
      const bottom = Math.min(dep.bottom, area.bottom);
      const left = Math.max(dep.left, area.left);
      const right = Math.min(dep.right, area.right);
      if (top > bottom || left > right) continue;
      const targets = nodeOf.get(target);
      const spanCols = right - left + 1;
      // 넓은 범위는 수식이 있는 열만 본다
      const colList = spanCols > byCol.size ? [...byCol.keys()].filter((col) => col >= left && col <= right) : Array.from({ length: spanCols }, (_, i) => left + i);
      for (const col of colList) {
        const rows = byCol.get(col);
        if (!rows) continue;
        for (let i = lowerBound(rows, top); i < rows.length && rows[i] <= bottom; i += 1) {
          const other = targets.get(cellKey(rows[i], col));
          if (other) node.deps.push(other);
        }
      }
    }
  }

  // 순서 정하기 (반복문으로 깊이 우선)
  const order = [];
  for (const start of nodes) {
    if (start.state) continue;
    const stack = [[start, 0]];
    start.state = 1;
    while (stack.length) {
      const top = stack[stack.length - 1];
      const [node, index] = top;
      if (index < node.deps.length) {
        top[1] += 1;
        const dep = node.deps[index];
        if (dep.state === 0) {
          dep.state = 1;
          stack.push([dep, 0]);
        } else if (dep.state === 1) {
          // 스택에서 dep부터 맨 위까지가 순환이다
          let at = stack.length - 1;
          while (at >= 0 && stack[at][0] !== dep) at -= 1;
          for (let i = Math.max(0, at); i < stack.length; i += 1) stack[i][0].cycle = true;
        }
      } else {
        node.state = 2;
        order.push(node);
        stack.pop();
      }
    }
  }

  // 계산
  const evaluating = new Set();
  const date1904 = wb.date1904;
  // 한 번 다시 계산하는 동안 함께 쓰는 것: 찾기 함수의 열 목록·색인 (VLOOKUP 수천 개가 같은 표를 볼 때 한 번만 읽는다)
  const cache = new Map();
  const sheetFor = (sheetName, fallback) => (sheetName ? byName.get(String(sheetName).toLowerCase()) : fallback);
  // 자동 필터 범위: 시트 필터와 표 필터 (거른 행: SUBTOTAL은 늘 빼고 센다)
  const filterRanges = new Map();
  const filterRangesOf = (target) => {
    if (!filterRanges.has(target)) filterRanges.set(target, filterHosts(wb, target).map((host) => host.range));
    return filterRanges.get(target);
  };
  const makeContext = (sheet, row, col) => ({
    sheet: sheet.name,
    row,
    col,
    date1904,
    cache,
    now: () => now,
    cell: (sheetName, r, c) => valueAt(sheetFor(sheetName, sheet), r, c),
    /** 칸의 수식 글 (없으면 null) */
    formula: (sheetName, r, c) => sheetFor(sheetName, sheet)?.cells.get(cellKey(r, c))?.f ?? null,
    /** 숨긴 행: "hidden"(사람이 숨김) | "filtered"(자동 필터로 거름) | null */
    /** 표 참조 글 → { sheet, top, left, bottom, right } (못 풀면 null) */
    structured: (raw) => resolveStructured(raw, { sheet: sheet.name, row, col }, tables),
    rowHidden: (sheetName, r) => {
      const target = sheetFor(sheetName, sheet);
      if (!target?.rowHidden(r)) return null;
      return filterRangesOf(target).some((range) => r > range.top && r <= range.bottom) ? "filtered" : "hidden";
    },
    resolveSheet: (name) => byName.get(String(name).toLowerCase())?.name ?? null,
    usedRange: (name) => {
      const target = byName.get(String(name).toLowerCase());
      return target ? usedRange(target) : null;
    },
    name: (name, sheetName) => findName(name, byName.get(String(sheetName || sheet.name).toLowerCase()) || sheet),
  });

  const run = (node) => {
    const { sheet, cell, info } = node;
    if (node.cycle) return new FormulaError(CYCLE);
    evaluating.add(node);
    try {
      const value = evaluateFormula(info.ast, makeContext(sheet, cell.row, cell.col));
      return value === null || value === undefined ? 0 : value;
    } catch (error) {
      return new FormulaError(error instanceof RangeError ? CYCLE : "#VALUE!");
    } finally {
      evaluating.delete(node);
    }
  };

  /** 정해 둔 순서 밖에서 필요해진 칸(이름·INDIRECT 같은 것)은 그때 계산한다 */
  const valueAt = (sheet, row, col) => {
    if (!sheet) return new FormulaError("#REF!");
    const key = cellKey(row, col);
    if (sheet.computed.has(key)) return sheet.computed.get(key);
    const cell = sheet.cells.get(key);
    if (!cell) return null;
    if (cell.f === null) return cell.v;
    const node = nodeOf.get(sheet)?.get(key);
    if (!node) return cell.cached ?? cell.v ?? null;
    if (evaluating.has(node) || evaluating.size > 1500) return new FormulaError(CYCLE);
    const value = run(node);
    sheet.computed.set(key, value);
    return value;
  };

  let cycles = 0;
  for (const node of order) {
    if (node.sheet.computed.has(node.key)) continue;
    if (node.cycle) cycles += 1;
    node.sheet.computed.set(node.key, run(node));
  }

  wb.calcIssues = [...missing].sort();
  // 계산이 끝난 값으로 수식 하나를 칸 자리에서 계산하는 함수 (조건부 서식의 수식 조건 등). 다음 다시 계산 때까지 쓴다.
  // 계산 순서용 자료는 놓아 메모리를 붙잡지 않는다 (모든 수식 칸은 이미 computed에 있다)
  const calculated = nodes.length;
  nodeOf.clear();
  columns.clear();
  nodes.length = 0;
  order.length = 0;
  wb.evaluate = (sheet, row, col, text) => {
    const info = analyzeFormula(String(text).replace(/^=/, ""));
    if (!info.ast) return new FormulaError("#NAME?");
    if (!info.calculable) return new FormulaError("#NAME?");
    try {
      const value = evaluateFormula(info.ast, makeContext(sheet, row, col));
      return value === null || value === undefined ? 0 : value;
    } catch {
      return new FormulaError("#VALUE!");
    }
  };
  return { formulas: calculated + kept, calculated, kept, cycles, missing: wb.calcIssues };
};
