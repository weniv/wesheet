// 자동 필터: 시트의 <autoFilter>와 표(Table)의 <autoFilter>를 읽고, 거르기 조건을 바꾸고, 걸린 행을 숨긴다.
//
// 거른 행은 엑셀처럼 행 숨김(row hidden="1")으로 나타낸다. 조건은 <filterColumn colId="범위 안 열 번호">에 둔다:
//   <filters blank="1"><filter val="보이는 글"/><dateGroupItem year=".." month=".." day=".." dateTimeGrouping="day"/></filters>
//   <customFilters and="1"><customFilter operator="greaterThan" val="80"/></customFilters>, <top10>, <dynamicFilter>
// 이 앱은 값 고르기(filters)를 만들고, 엑셀에서 만든 사용자 지정·상위 10·평균 조건도 읽어 계산한다. 색·아이콘 조건은 계산하지 못해
// 그 열이 있으면 지금 숨김 상태를 그대로 둔다.
// 자동 필터를 쓰지 않으면 아무것도 고치지 않는다 (고치지 않은 파일은 바이트 그대로).
import { cellKey, WORKSHEET_ORDER, WORKBOOK_ORDER } from "./workbook.js";
import { kid, kids, prefixed, putInOrder, relKind, removeKids } from "./parts.js";
import { localName } from "./xml.js";
import { parseRangeA1, quoteSheetName, rangeToA1, toA1 } from "./formula/refs.js";
import { formatValue, isDateFormat } from "./numfmt.js";
import { serialToParts } from "./dates.js";
import { FormulaError } from "./formula/evaluate.js";

export class FilterError extends Error {
  constructor(message) {
    super(message);
    this.name = "OpError";
  }
}

const isElement = (node) => !!node && typeof node === "object" && node.name !== undefined && Array.isArray(node.children);

/**
 * 시트에 있는 자동 필터들. 시트 필터 하나와 필터가 켜진 표들.
 * @returns {Array<{ id: string, kind: "sheet"|"table", range: {top,left,bottom,right}, name: string, path?: string }>}
 */
export const filterHosts = (wb, sheet) => {
  const hosts = [];
  const root = sheet.xml?.root;
  if (!root) return hosts;
  const own = kid(root, "autoFilter");
  const ownRange = own ? parseRangeA1(own.attrs.ref || "") : null;
  if (ownRange) hosts.push({ id: "sheet", kind: "sheet", range: ownRange, name: sheet.name });
  if (sheet.path) {
    for (const rel of wb.pkg.rels(sheet.path)) {
      if (relKind(rel.type) !== "table" || !rel.path || !wb.pkg.has(rel.path)) continue;
      const table = wb.pkg.xml(rel.path)?.root;
      if (!table || table.attrs.headerRowCount === "0") continue;
      const node = kid(table, "autoFilter");
      const range = node ? parseRangeA1(node.attrs.ref || "") : null;
      if (range) hosts.push({ id: `table:${rel.path}`, kind: "table", range, name: table.attrs.displayName || table.attrs.name || "표", path: rel.path });
    }
  }
  return hosts;
};

/** 칸이 든 필터 (머리글 줄 포함). 없으면 null */
export const filterAt = (wb, sheet, row, col) =>
  filterHosts(wb, sheet).find((host) => row >= host.range.top && row <= host.range.bottom && col >= host.range.left && col <= host.range.right) || null;

/** 필터 요소 (읽기만: 고칠 때는 editNode) */
const nodeOf = (wb, sheet, host) => {
  if (host.kind === "sheet") return kid(sheet.xml.root, "autoFilter");
  return kid(wb.pkg.xml(host.path)?.root, "autoFilter");
};

/** 고치기 전에 되돌리기에 기억하고 필터 요소를 돌려준다 */
const editNode = (wb, sheet, host) => {
  if (host.kind === "sheet") return kid(wb.touchSheetXml(sheet).root, "autoFilter");
  return kid(wb.touchPart(host.path).root, "autoFilter");
};

const hostById = (wb, sheet, id) => {
  const host = filterHosts(wb, sheet).find((item) => item.id === id);
  if (!host) throw new FilterError("자동 필터가 없어요.");
  return host;
};

// ── 조건 읽기 ─────────────────────────────────────────────────────────

/**
 * 한 열의 조건.
 * @typedef {{ kind: "values", values: string[], dates: Array<{ year, month?, day?, hour?, minute?, second?, grouping }>, blank: boolean }
 *   | { kind: "custom", and: boolean, items: Array<{ operator: string, val: string }> }
 *   | { kind: "top10", top: boolean, percent: boolean, val: number }
 *   | { kind: "dynamic", type: string }
 *   | { kind: "other", what: string }} Criteria
 */
const readColumn = (columnEl) => {
  const filters = kid(columnEl, "filters");
  if (filters) {
    return {
      kind: "values",
      values: kids(filters, "filter").map((item) => String(item.attrs.val ?? "")),
      dates: kids(filters, "dateGroupItem").map((item) => ({
        year: Number(item.attrs.year),
        month: item.attrs.month !== undefined ? Number(item.attrs.month) : undefined,
        day: item.attrs.day !== undefined ? Number(item.attrs.day) : undefined,
        hour: item.attrs.hour !== undefined ? Number(item.attrs.hour) : undefined,
        minute: item.attrs.minute !== undefined ? Number(item.attrs.minute) : undefined,
        second: item.attrs.second !== undefined ? Number(item.attrs.second) : undefined,
        grouping: item.attrs.dateTimeGrouping || "year",
      })),
      blank: filters.attrs.blank === "1" || filters.attrs.blank === "true",
    };
  }
  const custom = kid(columnEl, "customFilters");
  if (custom) {
    return {
      kind: "custom",
      and: custom.attrs.and === "1" || custom.attrs.and === "true",
      items: kids(custom, "customFilter").map((item) => ({ operator: item.attrs.operator || "equal", val: String(item.attrs.val ?? "") })),
    };
  }
  const top10 = kid(columnEl, "top10");
  if (top10) return { kind: "top10", top: top10.attrs.top !== "0" && top10.attrs.top !== "false", percent: top10.attrs.percent === "1" || top10.attrs.percent === "true", val: Number(top10.attrs.val) || 10 };
  const dynamic = kid(columnEl, "dynamicFilter");
  if (dynamic) return { kind: "dynamic", type: dynamic.attrs.type || "" };
  const other = columnEl.children.find(isElement);
  return { kind: "other", what: other ? localName(other.name) : "" };
};

/**
 * 필터의 지금 조건.
 * @returns {{ range, columns: Map<number, Criteria & { hiddenButton?: boolean }> }} columns의 열쇠는 시트의 열 번호(0부터)
 */
export const readFilter = (wb, sheet, host) => {
  const node = nodeOf(wb, sheet, host);
  const columns = new Map();
  for (const item of kids(node, "filterColumn")) {
    const col = host.range.left + Number(item.attrs.colId || 0);
    const criteria = item.children.some(isElement) ? readColumn(item) : null;
    const hiddenButton = item.attrs.hiddenButton === "1" || item.attrs.hiddenButton === "true" || item.attrs.showButton === "0" || item.attrs.showButton === "false";
    columns.set(col, { ...(criteria || { kind: "none" }), hiddenButton });
  }
  return { range: host.range, columns };
};

/** 조건이 걸린 열이 있는가 */
const hasCriteria = (filter) => [...filter.columns.values()].some((item) => item.kind !== "none");

// ── 맞추어 보기 ───────────────────────────────────────────────────────

const shownText = (wb, sheet, row, col) => {
  const cell = sheet.cells.get(cellKey(row, col));
  if (!cell) return "";
  const value = sheet.value(row, col);
  if (value === null || value === "") return "";
  if (value instanceof FormulaError) return value.code;
  return formatValue(value, wb.styles.look(cell.s).numFmt, { date1904: wb.date1904 }).text;
};

const isBlankValue = (value) => value === null || value === undefined || value === "";

/** 칸 값이 날짜(날짜 표시 형식의 숫자)면 날짜 조각 */
const dateParts = (wb, sheet, row, col) => {
  const value = sheet.value(row, col);
  if (typeof value !== "number") return null;
  const cell = sheet.cells.get(cellKey(row, col));
  if (!cell || !isDateFormat(wb.styles.look(cell.s).numFmt)) return null;
  return serialToParts(value, wb.date1904);
};

const GROUP_LEVELS = ["year", "month", "day", "hour", "minute", "second"];

/** 날짜 표시 형식 → 묶을 단위 (엑셀 dateTimeGrouping) */
export const dateGrouping = (code) => {
  const plain = String(code || "")
    .replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "")
    .toLowerCase();
  if (/s/.test(plain)) return "second";
  if (/h/.test(plain)) return "minute";
  if (/d/.test(plain)) return "day";
  if (/m/.test(plain)) return "month";
  return "year";
};
const dateMatches = (parts, item) => {
  const depth = GROUP_LEVELS.indexOf(item.grouping);
  for (let i = 0; i <= (depth < 0 ? 0 : depth); i += 1) {
    const key = GROUP_LEVELS[i];
    if (item[key] === undefined) break;
    if (parts[key] !== item[key]) return false;
  }
  return true;
};

/** 엑셀 찾기 무늬(* ? ~) → 정규식 */
const wildcard = (text) => {
  let out = "";
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (ch === "~" && i + 1 < text.length) out += text[(i += 1)].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    else if (ch === "*") out += "[\\s\\S]*";
    else if (ch === "?") out += "[\\s\\S]";
    else out += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(`^${out}$`, "i");
};

const customMatches = (wb, sheet, row, col, item) => {
  const value = sheet.value(row, col);
  const text = shownText(wb, sheet, row, col);
  const target = item.val;
  const number = target.trim() !== "" && Number.isFinite(Number(target)) ? Number(target) : null;
  const compare = () => {
    if (number !== null && typeof value === "number") return value - number;
    if (isBlankValue(value)) return null;
    return text.localeCompare(target, "ko", { sensitivity: "base" });
  };
  switch (item.operator) {
    case "equal":
    case "notEqual": {
      let same;
      if (target === "") same = isBlankValue(value);
      else if (number !== null && typeof value === "number") same = value === number;
      else same = /[*?]/.test(target) ? wildcard(target).test(text) : text.toLowerCase() === target.toLowerCase();
      return item.operator === "equal" ? same : !same;
    }
    case "greaterThan":
    case "greaterThanOrEqual":
    case "lessThan":
    case "lessThanOrEqual": {
      const diff = compare();
      if (diff === null) return false;
      if (item.operator === "greaterThan") return diff > 0;
      if (item.operator === "greaterThanOrEqual") return diff >= 0;
      if (item.operator === "lessThan") return diff < 0;
      return diff <= 0;
    }
    default:
      return true;
  }
};

/** 열의 숫자들 (상위 10·평균 조건용) */
const columnNumbers = (sheet, range, col) => {
  const out = [];
  for (let row = range.top + 1; row <= range.bottom; row += 1) {
    const value = sheet.value(row, col);
    if (typeof value === "number") out.push(value);
  }
  return out;
};

/**
 * 한 열의 조건을 행마다 맞춰 보는 함수. 계산할 수 없는 조건이면 null.
 * @returns {null | ((row: number) => boolean)}
 */
const matcherFor = (wb, sheet, range, col, criteria) => {
  switch (criteria.kind) {
    case "none":
      return () => true;
    case "values": {
      const wanted = new Set(criteria.values.map((item) => item.trim().toLowerCase()));
      return (row) => {
        const value = sheet.value(row, col);
        if (isBlankValue(value)) return criteria.blank;
        if (criteria.dates.length) {
          const parts = dateParts(wb, sheet, row, col);
          if (parts && criteria.dates.some((item) => dateMatches(parts, item))) return true;
        }
        return wanted.has(shownText(wb, sheet, row, col).trim().toLowerCase());
      };
    }
    case "custom":
      return (row) => (criteria.and ? criteria.items.every((item) => customMatches(wb, sheet, row, col, item)) : criteria.items.some((item) => customMatches(wb, sheet, row, col, item)));
    case "top10": {
      const numbers = columnNumbers(sheet, range, col).sort((a, b) => (criteria.top ? b - a : a - b));
      if (!numbers.length) return () => false;
      const count = criteria.percent ? Math.max(1, Math.floor((numbers.length * criteria.val) / 100)) : Math.max(1, Math.floor(criteria.val));
      const edge = numbers[Math.min(numbers.length, count) - 1];
      return (row) => {
        const value = sheet.value(row, col);
        return typeof value === "number" && (criteria.top ? value >= edge : value <= edge);
      };
    }
    case "dynamic": {
      if (criteria.type !== "aboveAverage" && criteria.type !== "belowAverage") return null;
      const numbers = columnNumbers(sheet, range, col);
      const average = numbers.length ? numbers.reduce((sum, value) => sum + value, 0) / numbers.length : 0;
      return (row) => {
        const value = sheet.value(row, col);
        return typeof value === "number" && (criteria.type === "aboveAverage" ? value > average : value < average);
      };
    }
    default:
      return null;
  }
};

/** 행마다 보일지: { rows: Map<행, boolean>, unsupported: 계산하지 못한 조건이 있는 열 } */
export const evaluateFilter = (wb, sheet, host) => {
  const filter = readFilter(wb, sheet, host);
  const { range } = filter;
  const matchers = [];
  const unsupported = [];
  for (const [col, criteria] of filter.columns) {
    const matcher = matcherFor(wb, sheet, range, col, criteria);
    if (matcher) matchers.push(matcher);
    else unsupported.push(col);
  }
  const rows = new Map();
  for (let row = range.top + 1; row <= range.bottom; row += 1) {
    let visible = matchers.every((match) => match(row));
    // 계산하지 못한 조건(색 등)이 있으면 지금 숨긴 행은 그대로 둔다
    if (visible && unsupported.length && sheet.rowHidden(row)) visible = false;
    rows.set(row, visible);
  }
  return { rows, unsupported };
};

// ── 고치기 ────────────────────────────────────────────────────────────

/** 행 숨김을 바꾼다 (바뀌는 행만) */
const setRowsHidden = (wb, sheet, changes) => {
  const needed = [...changes].filter(([row, hidden]) => sheet.rowHidden(row) !== hidden);
  if (!needed.length) return 0;
  wb.updateMeta(sheet, (meta) => {
    for (const [row, hidden] of needed) {
      const attrs = { ...(meta.rows.get(row)?.attrs || {}) };
      if (hidden) attrs.hidden = "1";
      else delete attrs.hidden;
      if (Object.keys(attrs).length) meta.rows.set(row, { attrs, ht: attrs.ht !== undefined ? Number(attrs.ht) : undefined, hidden });
      else meta.rows.delete(row);
    }
  });
  return needed.length;
};

/** 시트 필터가 거르고 있는지 엑셀에 알린다 (sheetPr filterMode) */
const setFilterMode = (wb, sheet, on) => {
  const root = sheet.xml.root;
  const current = kid(root, "sheetPr");
  const was = current?.attrs.filterMode === "1" || current?.attrs.filterMode === "true";
  if (was === on) return;
  const sheetPr = kid(wb.touchSheetXml(sheet).root, "sheetPr") || putInOrder(sheet.xml.root, { name: prefixed(root, "sheetPr"), attrs: {}, children: [] }, WORKSHEET_ORDER);
  if (on) sheetPr.attrs.filterMode = "1";
  else delete sheetPr.attrs.filterMode;
};

/** 머리글 아래로 이어진 데이터까지 필터 범위를 늘린다 (엑셀처럼, 필터를 다시 걸 때) */
const extendDown = (sheet, range) => {
  let bottom = range.bottom;
  const filled = (row) => {
    for (let col = range.left; col <= range.right; col += 1) {
      const value = sheet.value(row, col);
      if (!isBlankValue(value)) return true;
    }
    return false;
  };
  while (bottom + 1 < 1048576 && filled(bottom + 1)) bottom += 1;
  return bottom === range.bottom ? range : { ...range, bottom };
};

/** _xlnm._FilterDatabase (엑셀이 시트 필터마다 두는 숨은 이름) */
const filterDatabaseName = (wb, sheet, range) => {
  const index = wb.sheets.indexOf(sheet);
  const find = (root) => kids(kid(root, "definedNames"), "definedName").find((item) => item.attrs.name === "_xlnm._FilterDatabase" && Number(item.attrs.localSheetId) === index);
  // 뺄 이름이 없으면 workbook.xml을 건드리지 않는다 (바이트 그대로)
  if (!range && !find(wb.workbookXml.root)) return;
  const root = wb.touchPart(wb.path).root;
  let names = kid(root, "definedNames");
  const existing = find(root);
  if (!range) {
    if (existing) {
      names.children = names.children.filter((item) => item !== existing);
      if (!kids(names, "definedName").length) root.children = root.children.filter((item) => item !== names);
    }
    return;
  }
  const abs = `${quoteSheetName(sheet.name)}!${toA1(range.top, range.left, { rowAbs: true, colAbs: true })}:${toA1(range.bottom, range.right, { rowAbs: true, colAbs: true })}`;
  if (existing) {
    existing.children = [abs];
    return;
  }
  if (!names) names = putInOrder(root, { name: prefixed(root, "definedNames"), attrs: {}, children: [] }, WORKBOOK_ORDER);
  names.children.push({ name: prefixed(root, "definedName"), attrs: { name: "_xlnm._FilterDatabase", localSheetId: String(index), hidden: "1" }, children: [abs] });
};

/**
 * 필터가 다루는 범위: 시트 필터는 머리글 아래로 이어진 데이터까지 늘린다(엑셀처럼).
 * 표 필터는 늘리지 않고, 요약 행(totalsRowCount)이 범위에 들어 있으면 뺀다 (요약 행이 숨거나 정렬로 옮겨지지 않게).
 */
const hostRange = (wb, sheet, host) => {
  if (host.kind !== "table") return extendDown(sheet, host.range);
  const table = wb.pkg.xml(host.path)?.root;
  const ref = table ? parseRangeA1(table.attrs.ref || "") : null;
  const totals = Number(table?.attrs.totalsRowCount) || 0;
  if (ref && totals > 0) {
    const last = ref.bottom - totals;
    if (host.range.bottom > last) return { ...host.range, bottom: Math.max(host.range.top, last) };
  }
  return host.range;
};

/** 조건대로 행을 숨기고 보인다. 시트 필터는 범위를 아래로 이어진 데이터까지 늘린다 */
const applyHost = (wb, sheet, host) => {
  const grown = hostRange(wb, sheet, host);
  if (grown !== host.range) {
    // 시트 필터만 범위 글을 고친다 (표는 요약 행을 빼고 볼 뿐 파일은 그대로)
    if (host.kind === "sheet") {
      const node = editNode(wb, sheet, host);
      node.attrs.ref = rangeToA1(grown);
      filterDatabaseName(wb, sheet, grown);
    }
    host = { ...host, range: grown };
  }
  const { rows } = evaluateFilter(wb, sheet, host);
  const changes = new Map([...rows].map(([row, visible]) => [row, !visible]));
  const count = setRowsHidden(wb, sheet, changes);
  if (host.kind === "sheet") setFilterMode(wb, sheet, hasCriteria(readFilter(wb, sheet, host)));
  return { host, hidden: [...rows.values()].filter((visible) => !visible).length, changed: count };
};

/** 표 안이면 그 표, 아니면 null */
const tableAt = (wb, sheet, range) => {
  if (!sheet.path) return null;
  for (const rel of wb.pkg.rels(sheet.path)) {
    if (relKind(rel.type) !== "table" || !rel.path || !wb.pkg.has(rel.path)) continue;
    const table = wb.pkg.xml(rel.path)?.root;
    const ref = table ? parseRangeA1(table.attrs.ref || "") : null;
    if (ref && !(ref.bottom < range.top || ref.top > range.bottom || ref.right < range.left || ref.left > range.right)) return { path: rel.path, table, ref };
  }
  return null;
};

/**
 * 고른 칸을 둘러싼 데이터 덩어리 (엑셀의 '현재 영역'): 빈 행·빈 열을 만날 때까지 넓힌다.
 */
export const currentRegion = (sheet, row, col) => {
  const filled = (r, c) => r >= 0 && c >= 0 && !isBlankValue(sheet.value(r, c));
  let range = { top: row, left: col, bottom: row, right: col };
  for (let guard = 0; guard < 64; guard += 1) {
    const next = { ...range };
    const rowHas = (r) => {
      for (let c = Math.max(0, range.left - 1); c <= range.right + 1; c += 1) if (filled(r, c)) return true;
      return false;
    };
    const colHas = (c) => {
      for (let r = Math.max(0, range.top - 1); r <= range.bottom + 1; r += 1) if (filled(r, c)) return true;
      return false;
    };
    if (range.top > 0 && rowHas(range.top - 1)) next.top -= 1;
    if (rowHas(range.bottom + 1)) next.bottom += 1;
    if (range.left > 0 && colHas(range.left - 1)) next.left -= 1;
    if (colHas(range.right + 1)) next.right += 1;
    if (next.top === range.top && next.bottom === range.bottom && next.left === range.left && next.right === range.right) break;
    range = next;
    if (range.bottom - range.top > 200000) break;
  }
  // 아래로는 끝까지 (64번 넓히기로 모자라는 긴 표)
  return extendDown(sheet, range);
};

/**
 * 시트 자동 필터를 켠다. range의 첫 행이 머리글이다.
 * 한 칸만 골랐으면 그 칸을 둘러싼 데이터 덩어리에 건다.
 */
export const setAutoFilter = (wb, sheet, range) => {
  if (kid(sheet.xml.root, "autoFilter")) throw new FilterError("이 시트에는 이미 자동 필터가 있어요.");
  let area = range;
  if (range.top === range.bottom && range.left === range.right) {
    if (isBlankValue(sheet.value(range.top, range.left))) throw new FilterError("필터를 걸 표의 칸을 하나 고르고 다시 해 주세요 (빈 칸이에요).");
    area = currentRegion(sheet, range.top, range.left);
  }
  // 열·행 전체를 골랐으면 쓴 범위로 자른다 (빈 행 백만 개를 숨기지 않게)
  if (area.bottom >= 1048575 || area.right >= 16383) {
    const used = sheet.usedRange();
    if (!used) throw new FilterError("필터를 걸 데이터가 없어요.");
    area = { top: Math.max(area.top, used.top), left: Math.max(area.left, used.left), bottom: Math.min(area.bottom, used.bottom), right: Math.min(area.right, used.right) };
    if (area.top > area.bottom || area.left > area.right) throw new FilterError("고른 곳에 데이터가 없어요.");
  }
  if (area.top === area.bottom) area = extendDown(sheet, area);
  const table = tableAt(wb, sheet, area);
  if (table) throw new FilterError(`이 칸은 표 '${table.table.attrs.displayName || table.table.attrs.name}' 안이에요. 표는 머리글의 필터 단추를 써 주세요.`);
  const root = wb.touchSheetXml(sheet).root;
  putInOrder(root, { name: prefixed(root, "autoFilter"), attrs: { ref: rangeToA1(area) }, children: [] }, WORKSHEET_ORDER);
  filterDatabaseName(wb, sheet, area);
  return { range: area };
};

/** 시트 자동 필터를 끈다: 거른 행을 모두 보이고 필터를 뺀다 */
export const removeAutoFilter = (wb, sheet) => {
  const host = filterHosts(wb, sheet).find((item) => item.kind === "sheet");
  if (!host) return { shown: 0 };
  const filter = readFilter(wb, sheet, host);
  let shown = 0;
  if (hasCriteria(filter)) {
    const changes = new Map();
    for (let row = host.range.top + 1; row <= host.range.bottom; row += 1) changes.set(row, false);
    shown = setRowsHidden(wb, sheet, changes);
  }
  const root = wb.touchSheetXml(sheet).root;
  removeKids(root, "autoFilter");
  setFilterMode(wb, sheet, false);
  filterDatabaseName(wb, sheet, null);
  return { shown };
};

/** filterColumn 요소를 만든다 */
const columnElement = (root, colId, criteria, keep = {}) => {
  const el = (name, attrs = {}, children = []) => ({ name: prefixed(root, name), attrs, children });
  const attrs = { colId: String(colId), ...keep };
  if (criteria.kind === "values") {
    const children = [
      ...criteria.values.map((val) => el("filter", { val })),
      ...(criteria.dates || []).map((item) => {
        const a = { year: String(item.year) };
        for (const key of ["month", "day", "hour", "minute", "second"]) if (item[key] !== undefined) a[key] = String(item[key]);
        a.dateTimeGrouping = item.grouping || "day";
        return el("dateGroupItem", a);
      }),
    ];
    return el("filterColumn", attrs, [el("filters", criteria.blank ? { blank: "1" } : {}, children)]);
  }
  if (criteria.kind === "custom") {
    return el("filterColumn", attrs, [el("customFilters", criteria.and ? { and: "1" } : {}, criteria.items.map((item) => el("customFilter", { ...(item.operator && item.operator !== "equal" ? { operator: item.operator } : {}), val: String(item.val) })))]);
  }
  throw new FilterError("이 조건은 만들 수 없어요.");
};

/**
 * 한 열의 조건을 바꾸고 다시 거른다.
 * @param {string} hostId filterHosts의 id ("sheet" 또는 "table:경로")
 * @param {number} col 시트의 열 번호(0부터)
 * @param {null | { kind: "values", values: string[], dates?: object[], blank: boolean } | { kind: "custom", and?: boolean, items: object[] }} criteria null이면 이 열 조건을 뺀다
 */
export const setColumnFilter = (wb, sheet, hostId, col, criteria) => {
  const host = hostById(wb, sheet, hostId);
  if (col < host.range.left || col > host.range.right) throw new FilterError("필터 범위 밖의 열이에요.");
  const node = editNode(wb, sheet, host);
  const root = host.kind === "sheet" ? sheet.xml.root : wb.pkg.xml(host.path).root;
  const colId = col - host.range.left;
  const index = node.children.findIndex((item) => isElement(item) && localName(item.name) === "filterColumn" && Number(item.attrs.colId || 0) === colId);
  const old = index >= 0 ? node.children[index] : null;
  // 단추 숨김 같은 속성은 지킨다
  const keep = {};
  if (old) for (const key of ["hiddenButton", "showButton"]) if (old.attrs[key] !== undefined) keep[key] = old.attrs[key];
  if (!criteria) {
    if (old) {
      if (Object.keys(keep).length) node.children[index] = { ...old, children: [] };
      else node.children.splice(index, 1);
    }
  } else {
    const next = columnElement(root, colId, criteria, keep);
    if (old) node.children[index] = next;
    else {
      // filterColumn은 colId 차례로, sortState보다 앞에
      const at = node.children.findIndex((item) => isElement(item) && ((localName(item.name) === "filterColumn" && Number(item.attrs.colId || 0) > colId) || localName(item.name) !== "filterColumn"));
      node.children.splice(at < 0 ? node.children.length : at, 0, next);
    }
  }
  return applyHost(wb, sheet, host);
};

/** 필터의 모든 조건을 빼고 행을 모두 보인다 */
export const clearFilters = (wb, sheet, hostId) => {
  const hosts = hostId ? [hostById(wb, sheet, hostId)] : filterHosts(wb, sheet);
  let shown = 0;
  for (const host of hosts) {
    const filter = readFilter(wb, sheet, host);
    if (!hasCriteria(filter)) continue;
    const node = editNode(wb, sheet, host);
    node.children = node.children
      .map((item) => {
        if (!isElement(item) || localName(item.name) !== "filterColumn") return item;
        const keep = Object.keys(item.attrs).some((key) => key === "hiddenButton" || key === "showButton");
        return keep ? { ...item, children: [] } : null;
      })
      .filter((item) => item !== null);
    const changes = new Map();
    for (let row = host.range.top + 1; row <= host.range.bottom; row += 1) changes.set(row, false);
    shown += setRowsHidden(wb, sheet, changes);
    if (host.kind === "sheet") setFilterMode(wb, sheet, false);
  }
  return { shown };
};

/** 조건을 그대로 두고 다시 거른다 (값을 고친 뒤 엑셀의 '다시 적용') */
export const reapplyFilters = (wb, sheet) => {
  let changed = 0;
  for (const host of filterHosts(wb, sheet)) if (hasCriteria(readFilter(wb, sheet, host))) changed += applyHost(wb, sheet, host).changed;
  return { changed };
};

/** 필터 범위를 한 열로 정렬하고 다시 거른다 (머리글은 그대로) */
export const sortFilterRange = (wb, sheet, hostId, col, desc, sortRange) => {
  const host = hostById(wb, sheet, hostId);
  const range = hostRange(wb, sheet, host);
  const result = sortRange(wb, sheet, range, [{ col, desc }], { header: true });
  if (hasCriteria(readFilter(wb, sheet, host))) applyHost(wb, sheet, host);
  return result;
};

/**
 * 필터 메뉴에 보일 값 목록: 이 열의 보이는 글마다 개수, 지금 보이는지(다른 열 조건과 상관없이 이 열 조건으로).
 * @returns {{ items: Array<{ text: string, count: number, checked: boolean, date?: object }>, blank: { count: number, checked: boolean } | null, criteria, truncated: boolean }}
 */
export const columnChoices = (wb, sheet, hostId, col, { limit = 5000 } = {}) => {
  const host = hostById(wb, sheet, hostId);
  const range = hostRange(wb, sheet, host);
  const filter = readFilter(wb, sheet, host);
  const criteria = filter.columns.get(col) || { kind: "none" };
  const matcher = matcherFor(wb, sheet, range, col, criteria) || (() => true);
  const byText = new Map();
  let blank = null;
  for (let row = range.top + 1; row <= range.bottom; row += 1) {
    const value = sheet.value(row, col);
    if (isBlankValue(value)) {
      if (!blank) blank = { count: 0, checked: criteria.kind === "none" ? true : matcher(row) };
      blank.count += 1;
      continue;
    }
    const text = shownText(wb, sheet, row, col);
    const keyText = text.trim().toLowerCase();
    let item = byText.get(keyText);
    if (!item) {
      const parts = dateParts(wb, sheet, row, col);
      let date = null;
      if (parts) {
        // 보이는 글(표시 형식)과 같은 단위로 묶는다: yyyy-mm이면 달, 시각까지 보이면 분·초
        const grouping = dateGrouping(wb.styles.look(sheet.cells.get(cellKey(row, col)).s).numFmt);
        date = { grouping };
        for (const key of GROUP_LEVELS.slice(0, GROUP_LEVELS.indexOf(grouping) + 1)) date[key] = parts[key];
      }
      item = { text, count: 0, checked: matcher(row), sortKey: typeof value === "number" ? value : null, ...(date ? { date } : {}) };
      byText.set(keyText, item);
    }
    item.count += 1;
  }
  const collator = new Intl.Collator("ko", { numeric: true, sensitivity: "base" });
  const items = [...byText.values()].sort((a, b) => {
    if (a.sortKey !== null && b.sortKey !== null) return a.sortKey - b.sortKey;
    if (a.sortKey !== null) return -1;
    if (b.sortKey !== null) return 1;
    return collator.compare(a.text, b.text);
  });
  // 값이 아주 많으면 메뉴는 앞부분만 그리지만(limit), 목록은 모두 돌려준다 — 보이지 않은 값까지 조건에 넣어야 그 행이 숨지 않는다
  return {
    items: items.map(({ sortKey, ...item }) => item),
    blank,
    criteria,
    truncated: items.length > limit,
    limit,
    range,
  };
};

/**
 * 값 목록 고르기 → 조건. 모두 골랐으면 null(조건 없음).
 * @param {Array<{ text, checked, date? }>} items @param {{ checked } | null} blank
 */
export const criteriaFromChoices = (items, blank) => {
  if (items.every((item) => item.checked) && (!blank || blank.checked)) return null;
  const values = [];
  const dates = [];
  for (const item of items) {
    if (!item.checked) continue;
    if (item.date) dates.push({ ...item.date, grouping: item.date.grouping || "day" });
    else values.push(item.text);
  }
  return { kind: "values", values, dates, blank: !!blank?.checked };
};

/**
 * 열을 넣고 지울 때 filterColumn colId를 함께 옮긴다 (structure.js가 부른다). 지운 열의 조건은 뺀다.
 * @param oldRange 옮기기 전 필터 범위 @param newRange 옮긴 뒤 필터 범위
 */
export const shiftFilterColumns = (node, oldRange, newRange, { axis, at, count }) => {
  if (!node || axis !== "col" || !oldRange || !newRange) return;
  node.children = node.children.filter((item) => {
    if (!isElement(item) || localName(item.name) !== "filterColumn") return true;
    const col = oldRange.left + Number(item.attrs.colId || 0);
    let next = col;
    if (count > 0) next = col >= at ? col + count : col;
    else if (col >= at) {
      if (col < at - count) return false;
      next = col + count;
    }
    if (next < newRange.left || next > newRange.right) return false;
    item.attrs.colId = String(next - newRange.left);
    return true;
  });
};


const OPERATOR_TEXT = { equal: "=", notEqual: "≠", greaterThan: ">", greaterThanOrEqual: "≥", lessThan: "<", lessThanOrEqual: "≤" };

/** 조건 하나를 사람이 읽는 글로 */
export const describeCriteria = (criteria) => {
  switch (criteria.kind) {
    case "values": {
      const items = [...criteria.values.map((item) => `'${item}'`), ...criteria.dates.map((item) => [item.year, item.month, item.day].filter((part) => part !== undefined).join("-")), ...(criteria.blank ? ["빈 칸"] : [])];
      return `${items.slice(0, 5).join(", ")}${items.length > 5 ? ` 외 ${items.length - 5}개` : ""}만`;
    }
    case "custom":
      return criteria.items.map((item) => `${OPERATOR_TEXT[item.operator] || item.operator} ${item.val}`).join(criteria.and ? " 그리고 " : " 또는 ");
    case "top10":
      return `${criteria.top ? "상위" : "하위"} ${criteria.val}${criteria.percent ? "%" : "개"}`;
    case "dynamic":
      return criteria.type === "aboveAverage" ? "평균보다 큰 것" : criteria.type === "belowAverage" ? "평균보다 작은 것" : `엑셀 조건(${criteria.type})`;
    default:
      return `이 앱이 계산하지 못하는 조건(${criteria.what || "색·아이콘"})`;
  }
};

/** AI에게 알릴 자동 필터 요약 (없으면 "") */
export const describeFilters = (wb, sheet) =>
  filterHosts(wb, sheet)
    .map((host) => {
      const filter = readFilter(wb, sheet, host);
      const active = [...filter.columns].filter(([, item]) => item.kind !== "none");
      let hidden = 0;
      for (let row = host.range.top + 1; row <= host.range.bottom; row += 1) if (sheet.rowHidden(row)) hidden += 1;
      const where = host.kind === "table" ? `표 '${host.name}'의 필터 ${rangeToA1(host.range)}` : `자동 필터 ${rangeToA1(host.range)}`;
      if (!active.length) return `${where} (조건 없음)`;
      return `${where}: ${active.map(([col, item]) => `${toA1(0, col).replace(/\d+/, "")}열 ${describeCriteria(item)}`).join(", ")} → ${hidden}행이 걸러져 숨어 있어요`;
    })
    .join("\n");

/**
 * 범위에서 자동 필터로 거른 행을 뺀 조각들 (엑셀처럼 지우기·모양·복사는 보이는 행에만 한다).
 * 거른 행이 없으면 [range] 그대로. 사람이 숨긴 행(필터 밖)은 빼지 않는다.
 */
export const visibleRowSegments = (wb, sheet, range) => {
  const active = filterHosts(wb, sheet).filter((host) => hasCriteria(readFilter(wb, sheet, host)) && !(host.range.bottom < range.top || host.range.top > range.bottom));
  if (!active.length) return [range];
  const filtered = (row) => sheet.rowHidden(row) && active.some((host) => row > host.range.top && row <= host.range.bottom && !(range.right < host.range.left || range.left > host.range.right));
  const segments = [];
  let start = null;
  for (let row = range.top; row <= range.bottom + 1; row += 1) {
    const skip = row > range.bottom || filtered(row);
    if (!skip && start === null) start = row;
    if (skip && start !== null) {
      segments.push({ ...range, top: start, bottom: row - 1 });
      start = null;
    }
  }
  return segments;
};

/**
 * 행 지우기: 자동 필터로 거른 행은 남기고 보이는 행만 지운다 (엑셀과 같다). 뒤 덩어리부터 지워 앞 행 번호가 흔들리지 않게 한다.
 * shiftCells는 structure.js의 것을 받는다 (서로 읽으면 고리가 생긴다).
 * @returns {{ count: number, formulas: number, warnings: string[] }}
 */
export const deleteVisibleRows = (wb, sheet, top, bottom, shiftCells) => {
  const parts = visibleRowSegments(wb, sheet, { top, left: 0, bottom, right: 16383 });
  let count = 0;
  let formulas = 0;
  const warnings = [];
  for (const part of [...parts].reverse()) {
    const result = shiftCells(wb, sheet, { axis: "row", at: part.top, count: -(part.bottom - part.top + 1) });
    count += part.bottom - part.top + 1;
    formulas += result?.formulas || 0;
    for (const item of result?.warnings || []) if (!warnings.includes(item)) warnings.push(item);
  }
  return { count, formulas, warnings, skipped: bottom - top + 1 - count };
};
