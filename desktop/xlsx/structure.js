// 행·열 넣기와 지우기. 셀만 옮기면 다른 곳의 참조가 어긋나 데이터가 망가지므로, 엑셀처럼 이것들을 함께 고친다:
// 모든 시트의 수식, 정의된 이름, 병합, 행 높이·열 너비, 조건부 서식·데이터 유효성·하이퍼링크·자동 필터 범위,
// 표(Table) 범위, 그림·차트 자리, 차트 데이터 범위, 메모, 피벗 원본 범위.
// 고치기 어려운 경우(배열 수식을 가르는 경우, 표 안에 열 넣기, 피벗 표가 있는 시트)는 하지 않고 까닭을 알린다.
import { cellKey, MAX_COLS, MAX_ROWS } from "./workbook.js";
import { shiftFormula } from "./formula/transform.js";
import { parseRangeA1, rangeToA1 } from "./formula/refs.js";
import { kid, kids, relKind, readText, encodeText } from "./parts.js";
import { localName } from "./xml.js";
import { OpError } from "./ops.js";
import { shiftFilterColumns } from "./filter.js";

/** 한 축의 구간 [start, end]를 옮긴다. 다 지워지면 null */
const shiftSpan = (start, end, at, count, max) => {
  if (start === 0 && end >= max - 1) return [start, end];
  if (count > 0) {
    if (start >= at) return start + count > max - 1 ? null : [start + count, Math.min(max - 1, end + count)];
    if (end >= at) return [start, Math.min(max - 1, end + count)];
    return [start, end];
  }
  const deleteEnd = at - count - 1;
  if (end < at) return [start, end];
  if (start > deleteEnd) return [start + count, end + count];
  const before = start < at ? at - start : 0;
  const after = end > deleteEnd ? end - deleteEnd : 0;
  if (!before && !after) return null;
  const from = start < at ? start : at;
  return [from, from + before + after - 1];
};

/** 범위 하나를 옮긴다 (지워지면 null) */
export const shiftRange = (range, { axis, at, count }) => {
  if (axis === "row") {
    const span = shiftSpan(range.top, range.bottom, at, count, MAX_ROWS);
    return span ? { ...range, top: span[0], bottom: span[1] } : null;
  }
  const span = shiftSpan(range.left, range.right, at, count, MAX_COLS);
  return span ? { ...range, left: span[0], right: span[1] } : null;
};

/** "A1:B2 D4" 같은 범위 목록 글을 옮긴다 (다 지워지면 "") */
const shiftSqref = (text, change) =>
  String(text || "")
    .split(/\s+/)
    .filter(Boolean)
    .map((part) => {
      const range = parseRangeA1(part);
      if (!range) return part;
      const moved = shiftRange(range, change);
      return moved ? rangeToA1(moved) : null;
    })
    .filter(Boolean)
    .join(" ");

/** 한 칸 위치를 옮긴다 (지워지면 null) */
const shiftIndex = (index, at, count) => {
  if (count > 0) return index >= at ? index + count : index;
  const deleteEnd = at - count - 1;
  if (index < at) return index;
  if (index > deleteEnd) return index + count;
  return null;
};

const textChildren = (node) => node.children.filter((item) => typeof item === "string").join("");

const isElement = (node) => !!node && typeof node === "object" && node.name !== undefined && Array.isArray(node.children);

/** extLst 안의 요소를 차례로 */
const walkExtensions = (root, visit) => {
  for (const ext of kids(kid(root, "extLst"), "ext")) {
    const go = (node, parent) => {
      if (!isElement(node)) return;
      visit(node, parent);
      [...node.children].forEach((item) => go(item, node));
    };
    go(ext, null);
  }
};

/**
 * 시트 XML 안의 수식 글 요소들: 조건부 서식·데이터 유효성의 수식, 엑셀 2010 확장(x14)의 xm:f (목록 유효성·데이터 막대·스파크라인).
 * 행·열 넣기와 시트 이름 바꾸기·지우기가 함께 고친다.
 */
export const sheetFormulaNodes = (root) => {
  const nodes = [
    ...kids(root, "conditionalFormatting").flatMap((block) => kids(block, "cfRule").flatMap((rule) => kids(rule, "formula"))),
    ...kids(kid(root, "dataValidations"), "dataValidation").flatMap((item) => [kid(item, "formula1"), kid(item, "formula2")].filter(Boolean)),
  ];
  walkExtensions(root, (node) => {
    if (localName(node.name) === "f") nodes.push(node);
  });
  return nodes;
};

/** extLst의 xm:sqref 자리를 옮기고(다 지워지면 그 규칙을 빼고) xm:f 수식을 고친다 */
const shiftExtensions = (root, change, shiftText) => {
  const removals = [];
  walkExtensions(root, (node, parent) => {
    const name = localName(node.name);
    if (name === "f") {
      const text = textChildren(node);
      const next = shiftText(text);
      if (next !== text) node.children = [next];
    } else if (name === "sqref" && parent) {
      const next = shiftSqref(textChildren(node), change);
      if (next) node.children = [next];
      else removals.push(parent);
    }
  });
  if (!removals.length) return;
  // 지운 규칙의 묶음(x14:dataValidations 등)이 비면 묶음도, 그 ext도, extLst도 뺀다 (다른 확장은 그대로)
  const extList = kid(root, "extLst");
  const parents = new Map();
  walkExtensions(root, (node, parent) => parents.set(node, parent));
  let doomed = new Set(removals);
  while (doomed.size) {
    const next = new Set();
    for (const node of doomed) {
      const parent = parents.get(node);
      if (parent) {
        parent.children = parent.children.filter((item) => item !== node);
        if (parent.attrs.count !== undefined) parent.attrs.count = String(parent.children.filter(isElement).length);
        if (!parent.children.some(isElement)) next.add(parent);
      } else {
        // ext (extLst 바로 밑)
        extList.children = extList.children.filter((item) => item !== node);
      }
    }
    doomed = next;
  }
  if (extList && !extList.children.some(isElement)) root.children = root.children.filter((item) => item !== extList);
};

/** 묶음 안에서 시트와 이어진 파일들 */
const sheetRels = (wb, sheet) => (sheet.path ? wb.pkg.rels(sheet.path) : []);

const checkSafe = (wb, sheet, { axis, at, count }) => {
  const deleteEnd = count < 0 ? at - count - 1 : at;
  // 배열 수식: 넣는 자리가 가운데이거나 지우는 구간과 일부만 겹치면 안 된다
  for (const cell of sheet.cells.values()) {
    if (cell.fk !== "array" || !cell.fref) continue;
    const range = parseRangeA1(cell.fref);
    if (!range) continue;
    const [lo, hi] = axis === "row" ? [range.top, range.bottom] : [range.left, range.right];
    const cuts = count > 0 ? at > lo && at <= hi : !(hi < at || lo > deleteEnd) && !(lo >= at && hi <= deleteEnd);
    if (cuts) throw new OpError(`배열 수식(${cell.fref})을 가르게 돼서 ${axis === "row" ? "행" : "열"}을 ${count > 0 ? "넣을" : "지울"} 수 없어요.`);
  }
  for (const rel of sheetRels(wb, sheet)) {
    const kind = relKind(rel.type);
    if (kind === "pivotTable") throw new OpError("피벗 표가 있는 시트는 행·열을 넣거나 지울 수 없어요 (피벗 표 자리가 어긋나요). 엑셀에서 해 주세요.");
    if (kind === "table" && axis === "col" && rel.path) {
      const ref = parseRangeA1(wb.pkg.xml(rel.path)?.root.attrs.ref || "");
      if (ref && !(ref.right < at || ref.left > deleteEnd) && !(count > 0 && at <= ref.left)) throw new OpError(`표(${wb.pkg.xml(rel.path).root.attrs.displayName || "Table"}) 안에는 열을 넣거나 지울 수 없어요. 엑셀에서 해 주세요.`);
    }
    if (kind === "table" && axis === "row" && count < 0 && rel.path) {
      const ref = parseRangeA1(wb.pkg.xml(rel.path)?.root.attrs.ref || "");
      if (ref && ref.top >= at && ref.top <= deleteEnd) throw new OpError("표(Table)의 머리글 행은 지울 수 없어요.");
    }
  }
  if (count > 0) {
    const used = sheet.usedRange({ withStyles: true });
    const last = axis === "row" ? used?.bottom : used?.right;
    if (last !== undefined && last + count >= (axis === "row" ? MAX_ROWS : MAX_COLS)) throw new OpError("시트 끝을 넘어서 넣을 수 없어요.");
  }
};

/**
 * 행(axis "row") 또는 열(axis "col")을 at(0부터)에 count개 넣거나(양수) 지운다(음수: at부터 -count개).
 * @returns {{ count, formulas: number, warnings: string[] }}
 */
export const shiftCells = (wb, sheet, { axis, at, count }) => {
  if (!count) return { count: 0, formulas: 0, warnings: [] };
  const change = { axis, at, count };
  checkSafe(wb, sheet, change);
  // CSV 줄마다의 칸 수는 행·열이 옮겨지면 맞지 않으니 잊는다 (저장할 때 쓰인 범위 너비로 맞춘다)
  if (wb.csv?.widths) wb.csv.widths = null;
  const warnings = [];
  const shift = (text, formulaSheet) => shiftFormula(text, { formulaSheet, sheet: sheet.name, axis, at, count });

  // 1. 이 시트의 셀 (공유 수식은 먼저 낱낱으로 푼다)
  for (const si of new Set([...sheet.cells.values()].filter((cell) => cell.fk === "shared").map((cell) => cell.fsi))) wb.expandShared(sheet, si);
  let formulas = 0;
  const cells = new Map();
  for (const cell of sheet.cells.values()) {
    const position = axis === "row" ? cell.row : cell.col;
    const next = shiftIndex(position, at, count);
    if (next === null) continue;
    const row = axis === "row" ? next : cell.row;
    const col = axis === "col" ? next : cell.col;
    const moved = { ...cell, row, col };
    if (next !== position) moved.moved = true;
    if (cell.f !== null) {
      const f = shift(cell.f, sheet.name);
      if (f !== cell.f) {
        moved.f = f;
        moved.changed = true;
        formulas += 1;
      }
    }
    if (cell.fk === "array" && cell.fref) {
      const range = parseRangeA1(cell.fref);
      const fref = range ? shiftRange(range, change) : null;
      if (fref) moved.fref = rangeToA1(fref);
      moved.changed = true;
    }
    cells.set(cellKey(row, col), moved);
  }
  // 넣은 행·열은 엑셀처럼 바로 앞(위·왼쪽) 행·열의 모양을 이어받는다 (값은 비워 둔다)
  if (count > 0 && at > 0) {
    for (const cell of sheet.cells.values()) {
      if (!cell.s || (axis === "row" ? cell.row : cell.col) !== at - 1) continue;
      for (let i = 0; i < count; i += 1) {
        const row = axis === "row" ? at + i : cell.row;
        const col = axis === "col" ? at + i : cell.col;
        cells.set(cellKey(row, col), { row, col, s: cell.s, v: null, f: null, fk: null, el: null, changed: true });
      }
    }
  }
  wb.replaceCells(sheet, cells);

  // 2. 다른 시트의 수식
  for (const other of wb.worksheets) {
    if (other === sheet) continue;
    for (const cell of [...other.cells.values()]) {
      if (cell.f === null) continue;
      const f = shift(cell.f, other.name);
      if (f === cell.f) continue;
      if (cell.fk === "shared") wb.expandShared(other, cell.fsi);
      const current = other.cells.get(cellKey(cell.row, cell.col));
      wb.putCell(other, cell.row, cell.col, { ...current, f, fk: current.fk === "shared" ? null : current.fk, changed: true });
      formulas += 1;
    }
  }

  // 3. 행 높이·열 너비·병합
  wb.updateMeta(sheet, (meta) => {
    if (axis === "row") {
      const rows = new Map();
      for (const [row, value] of meta.rows) {
        const next = shiftIndex(row, at, count);
        if (next !== null) rows.set(next, value);
      }
      meta.rows = rows;
    } else {
      const cols = [];
      for (const item of meta.cols) {
        const span = shiftSpan(item.min - 1, item.max - 1, at, count, MAX_COLS);
        if (span) cols.push({ ...item, min: span[0] + 1, max: span[1] + 1, attrs: { ...item.attrs } });
      }
      meta.cols = cols;
    }
    meta.merges = meta.merges.map((range) => shiftRange(range, change)).filter((range) => range && !(range.top === range.bottom && range.left === range.right));
  });

  // 4. 시트 XML 안의 범위와 수식
  const xml = wb.touchSheetXml(sheet);
  const root = xml.root;
  const rewriteSqref = (node, attr = "sqref") => {
    if (node.attrs[attr] === undefined) return true;
    const next = shiftSqref(node.attrs[attr], change);
    if (!next) return false;
    node.attrs[attr] = next;
    return true;
  };
  // 조건부 서식·유효성의 수식은 sqref 왼쪽 위 칸 기준의 상대 참조다. 그 칸이 지워지면 새 왼쪽 위 칸 기준으로 다시 써야 #REF!가 되지 않는다
  const anchorIndex = (sqref) => {
    const ranges = String(sqref || "").split(/\s+/).filter(Boolean).map(parseRangeA1).filter(Boolean);
    if (!ranges.length) return null;
    return axis === "row" ? Math.min(...ranges.map((r) => r.top)) : Math.min(...ranges.map((r) => r.left));
  };
  // 왼쪽 위 칸이 지워졌으면 상대 참조는 글자 그대로 두고 $가 붙은 참조만 옮긴다 (엑셀과 같다)
  const shiftRule = (text, beforeSqref, afterSqref) => {
    const before = anchorIndex(beforeSqref);
    const after = anchorIndex(afterSqref);
    const anchorGone = before !== null && after !== null && shiftIndex(before, at, count) === null;
    return anchorGone ? shiftFormula(text, { formulaSheet: sheet.name, sheet: sheet.name, axis, at, count, keepRelative: true }) : shift(text, sheet.name);
  };
  for (const block of kids(root, "conditionalFormatting")) {
    const beforeSqref = block.attrs.sqref;
    if (!rewriteSqref(block)) root.children = root.children.filter((item) => item !== block);
    for (const rule of kids(block, "cfRule")) for (const formula of kids(rule, "formula")) formula.children = [shiftRule(textChildren(formula), beforeSqref, block.attrs.sqref)];
  }
  const validations = kid(root, "dataValidations");
  if (validations) {
    const dvBefore = new Map(kids(validations, "dataValidation").map((item) => [item, item.attrs.sqref]));
    validations.children = validations.children.filter((item) => typeof item !== "object" || item.name === undefined || localName(item.name) !== "dataValidation" || rewriteSqref(item));
    for (const item of kids(validations, "dataValidation")) {
      for (const name of ["formula1", "formula2"]) {
        const formula = kid(item, name);
        if (formula) formula.children = [shiftRule(textChildren(formula), dvBefore.get(item), item.attrs.sqref)];
      }
    }
    validations.attrs.count = String(kids(validations, "dataValidation").length);
    if (!kids(validations, "dataValidation").length) root.children = root.children.filter((item) => item !== validations);
  }
  const hyperlinks = kid(root, "hyperlinks");
  if (hyperlinks) {
    hyperlinks.children = hyperlinks.children.filter((item) => typeof item !== "object" || item.name === undefined || rewriteSqref(item, "ref"));
    // 문서 안 이동 주소(location="시트!B3")도 수식 참조와 같은 규칙으로 옮긴다 (지운 칸을 가리키면 그대로 둔다)
    for (const item of kids(hyperlinks, "hyperlink")) {
      if (!item.attrs.location) continue;
      const moved = shift(item.attrs.location, sheet.name);
      if (!moved.includes("#REF!")) item.attrs.location = moved;
    }
    if (!kids(hyperlinks, "hyperlink").length) root.children = root.children.filter((item) => item !== hyperlinks);
  }
  const filter = kid(root, "autoFilter");
  const filterBefore = filter ? parseRangeA1(filter.attrs.ref || "") : null;
  if (filter && !rewriteSqref(filter, "ref")) root.children = root.children.filter((item) => item !== filter);
  else if (filter) shiftFilterColumns(filter, filterBefore, parseRangeA1(filter.attrs.ref || ""), change);
  for (const item of kids(kid(root, "ignoredErrors"), "ignoredError")) rewriteSqref(item);
  for (const item of kids(kid(root, "protectedRanges"), "protectedRange")) rewriteSqref(item);
  // 엑셀 2010 확장(extLst): 다른 시트 목록을 쓰는 데이터 유효성(x14:dataValidation), 데이터 막대(x14:conditionalFormatting),
  // 스파크라인의 xm:sqref 자리와 xm:f 수식. 예전에는 그대로 두어 행을 넣으면 드롭다운·막대가 엉뚱한 칸에 남았다
  shiftExtensions(root, change, (text) => shift(text, sheet.name));
  // 선택 칸은 지운 곳을 가리킬 수 있어 뺀다 (엑셀이 열 때 A1을 고른다)
  for (const view of kids(kid(root, "sheetViews"), "sheetView")) view.children = view.children.filter((item) => typeof item !== "object" || item.name === undefined || localName(item.name) !== "selection");
  const breaks = kid(root, axis === "row" ? "rowBreaks" : "colBreaks");
  if (breaks) {
    for (const brk of kids(breaks, "brk")) {
      const next = shiftIndex(Number(brk.attrs.id), at, count);
      if (next === null) breaks.children = breaks.children.filter((item) => item !== brk);
      else brk.attrs.id = String(next);
    }
  }

  // 다른 시트의 조건부 서식·데이터 유효성 수식이 이 시트를 가리키면
  for (const other of wb.worksheets) {
    if (other === sheet || !other.xml) continue;
    for (const node of sheetFormulaNodes(other.xml.root)) {
      const text = textChildren(node);
      const next = shift(text, other.name);
      if (next === text) continue;
      wb.touchSheetXml(other);
      // touchSheetXml이 나무를 복사해 두었으니 지금 나무를 고쳐도 된다
      node.children = [next];
    }
  }

  // 5. 정의된 이름
  const names = kid(wb.touchPart(wb.path).root, "definedNames");
  for (const item of kids(names, "definedName")) {
    const local = item.attrs.localSheetId !== undefined ? wb.sheets[Number(item.attrs.localSheetId)] : null;
    const text = textChildren(item);
    const next = shift(text, local?.name || sheet.name);
    if (next !== text) item.children = [next];
  }

  // 6. 표 · 그림 · 메모
  for (const rel of sheetRels(wb, sheet)) {
    if (!rel.path || !wb.pkg.has(rel.path)) continue;
    const kind = relKind(rel.type);
    if (kind === "table") {
      const table = wb.touchPart(rel.path).root;
      const range = parseRangeA1(table.attrs.ref || "");
      const moved = range ? shiftRange(range, change) : null;
      if (moved) table.attrs.ref = rangeToA1(moved);
      const tableFilter = kid(table, "autoFilter");
      if (tableFilter && moved) {
        const filterRange = parseRangeA1(tableFilter.attrs.ref || "");
        const movedFilter = filterRange ? shiftRange(filterRange, change) : null;
        if (movedFilter) tableFilter.attrs.ref = rangeToA1(movedFilter);
        shiftFilterColumns(tableFilter, filterRange, movedFilter, change);
      }
    } else if (kind === "drawing") {
      const drawing = wb.touchPart(rel.path).root;
      const visit = (node) => {
        if (!node || typeof node !== "object" || !node.children) return;
        const name = localName(node.name || "");
        if (name === "from" || name === "to") {
          const target = kid(node, axis === "row" ? "row" : "col");
          if (target) {
            const value = Number(textChildren(target));
            const next = shiftIndex(value, at, count);
            target.children = [String(next === null ? at : next)];
          }
          return;
        }
        node.children.forEach(visit);
      };
      visit(drawing);
    } else if (kind === "comments") {
      const comments = wb.touchPart(rel.path).root;
      const list = kid(comments, "commentList");
      if (list) {
        list.children = list.children.filter((item) => {
          if (typeof item !== "object" || item.name === undefined) return true;
          const range = parseRangeA1(item.attrs.ref || "");
          const moved = range ? shiftRange(range, change) : null;
          if (!moved) return false;
          item.attrs.ref = rangeToA1(moved);
          return true;
        });
      }
    } else if (kind === "vmlDrawing") {
      // 메모 상자 자리 (VML은 XML이 아닌 곳이 있어 글로 고친다)
      wb.rememberPart(rel.path);
      const tag = axis === "row" ? "Row" : "Column";
      const text = readText(wb.pkg.files.get(rel.path)).replace(new RegExp(`<x:${tag}>(\\d+)</x:${tag}>`, "g"), (whole, value) => {
        const next = shiftIndex(Number(value), at, count);
        return `<x:${tag}>${next === null ? at : next}</x:${tag}>`;
      });
      wb.pkg.setBytes(rel.path, encodeText(text));
    }
  }

  // 7. 차트 데이터 범위 (어느 시트의 차트든 이 시트를 가리킬 수 있다)
  for (const path of [...wb.pkg.files.keys()].filter((name) => /^xl\/charts\/chart\d*\.xml$/i.test(name))) {
    const chart = wb.pkg.xml(path);
    let touched = false;
    const visit = (node) => {
      if (!node || typeof node !== "object" || !node.children) return;
      if (localName(node.name || "") === "f") {
        const text = textChildren(node);
        const next = shift(text, sheet.name);
        if (next !== text) {
          if (!touched) wb.touchPart(path);
          touched = true;
          node.children = [next];
        }
        return;
      }
      node.children.forEach(visit);
    };
    visit(chart.root);
  }

  // 8. 피벗 원본 범위
  for (const rel of wb.pkg.rels(wb.path)) {
    if (relKind(rel.type) !== "pivotCacheDefinition" || !rel.path || !wb.pkg.has(rel.path)) continue;
    const definition = wb.pkg.xml(rel.path).root;
    const source = kid(kid(definition, "cacheSource"), "worksheetSource");
    if (!source || source.attrs.sheet?.toLowerCase() !== sheet.name.toLowerCase() || !source.attrs.ref) continue;
    const range = parseRangeA1(source.attrs.ref);
    const moved = range ? shiftRange(range, change) : null;
    wb.touchPart(rel.path);
    if (moved) source.attrs.ref = rangeToA1(moved);
    else warnings.push("피벗 표의 원본 범위가 모두 지워졌어요. 엑셀에서 피벗 원본을 다시 정해 주세요.");
    definition.attrs.refreshOnLoad = "1";
  }

  return { count: Math.abs(count), formulas, warnings };
};
