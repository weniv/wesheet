// 통합 문서(xlsx) 하나: 시트 목록, 셀, 공유 글(sharedStrings), 모양(styles), 되돌리기.
//
// 셀은 시트마다 Map(열쇠 = 행 × MAX_COLS + 열, 0부터)에 둔다. 셀 객체는 고치지 않고 새로 만들어 바꾼다(불변).
// 그래서 되돌리기는 바꾸기 전 셀 객체를 기억해 두었다가 돌려놓으면 된다.
// 저장할 때 고치지 않은 시트는 읽은 바이트 그대로, 고친 시트는 sheetData를 다시 쓰되 고치지 않은 셀은 원래 XML 요소를 그대로 쓴다.
// 수식을 고쳤으면 calcChain을 빼고 fullCalcOnLoad를 켜 엑셀이 열 때 다시 계산하게 한다.
import { Package, XlsxError, CONTENT_TYPE, REL, encodeText, readText, kid, kids, prefixed, putInOrder, relKind, removeKids, textOf } from "./parts.js";
import { cloneNode, decodeXString, decodeXmlContent, encodeXString, localName, parseAttrs, parseXml, serializeXml } from "./xml.js";
import { Styles, readThemeColors } from "./styles.js";
import { FormulaError } from "./formula/evaluate.js";
import { MAX_COLS, MAX_ROWS, parseRangeA1, rangeToA1 } from "./formula/refs.js";
import { fromFileFormula, toFileFormula, translateFormula } from "./formula/transform.js";

export { XlsxError, MAX_COLS, MAX_ROWS };

export const cellKey = (row, col) => row * MAX_COLS + col;
export const keyRow = (key) => Math.floor(key / MAX_COLS);
export const keyCol = (key) => key % MAX_COLS;

/** "AB12" → [행, 열] (0부터). 빠르게 (셀이 많은 파일을 읽을 때 쓴다) */
export const decodeAddress = (text) => {
  let col = 0;
  let index = 0;
  const length = text.length;
  while (index < length) {
    const code = text.charCodeAt(index);
    if (code === 36) {
      index += 1;
      continue;
    }
    if (code >= 65 && code <= 90) col = col * 26 + (code - 64);
    else if (code >= 97 && code <= 122) col = col * 26 + (code - 96);
    else break;
    index += 1;
  }
  let row = 0;
  while (index < length) {
    const code = text.charCodeAt(index);
    if (code >= 48 && code <= 57) row = row * 10 + (code - 48);
    else if (code !== 36) break;
    index += 1;
  }
  return [row - 1, col - 1];
};

export const WORKSHEET_ORDER = [
  "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
  "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
  "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
  "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
];
export const WORKBOOK_ORDER = [
  "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr",
  "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
];

/** 엑셀 열 너비(글자 수) ↔ 화면 픽셀 (기본 글꼴의 숫자 너비 7px 기준) */
export const widthToPx = (width) => Math.trunc(((256 * width + Math.trunc(128 / 7)) / 256) * 7);
export const pxToWidth = (px) => Math.round(((px - 5) / 7) * 100 + 0.5) / 100 + 0.71;
export const ptToPx = (pt) => Math.round((pt * 96) / 72);

/**
 * 셀 하나. 고치지 않고 새로 만든다.
 * @typedef {{ row: number, col: number, s: number, v: any, f: string|null, fk: null|"shared"|"array"|"dataTable", fsi?: string, fref?: string,
 *   el: object|null, cached?: any, changed?: boolean, moved?: boolean, user?: boolean }} Cell
 *   v: 값(수식이면 파일에 적혀 있던 계산 값) — number | string | boolean | FormulaError | null
 *   f: 수식 글('=' 뺀 것), el: 파일에서 읽은 원래 XML 요소(고치지 않았으면 그대로 다시 쓴다), user: 이번에 사람·AI가 쓴 수식
 */
export const makeCell = (row, col, fields = {}) => ({ row, col, s: 0, v: null, f: null, fk: null, el: null, changed: true, ...fields });

const numberText = (value) => {
  if (!Number.isFinite(value)) return null;
  const text = String(value);
  return text.includes("e") ? text.toUpperCase() : text;
};

/** 시트 하나 */
export class Sheet {
  constructor(workbook, { name, sheetId, rId, path, kind = "worksheet", state = "visible" }) {
    this.workbook = workbook;
    this.name = name;
    this.sheetId = sheetId;
    this.rId = rId;
    this.path = path;
    this.kind = kind;
    this.state = state;
    /** @type {Map<number, Cell>} */
    this.cells = new Map();
    this.meta = { rows: new Map(), cols: [], merges: [], freeze: null, defaultColWidth: 8.43, defaultRowHeight: 15, gridLines: true, zoom: 100 };
    this.xml = null;
    this.dirty = false;
    /** 계산한 값: 열쇠 → 값 (calc.js가 채운다) */
    this.computed = new Map();
  }

  get isWorksheet() {
    return this.kind === "worksheet";
  }

  cell(row, col) {
    return this.cells.get(cellKey(row, col)) || null;
  }

  /** 셀의 지금 값 (수식은 계산한 값) */
  value(row, col) {
    const key = cellKey(row, col);
    if (this.computed.has(key)) return this.computed.get(key);
    const cell = this.cells.get(key);
    return cell ? cell.v : null;
  }

  /** 값이나 수식이 있는 곳 { top, left, bottom, right } (없으면 null) */
  usedRange({ withStyles = false } = {}) {
    let top = Infinity;
    let left = Infinity;
    let bottom = -1;
    let right = -1;
    for (const cell of this.cells.values()) {
      if (!withStyles && cell.f === null && (cell.v === null || cell.v === "")) continue;
      if (cell.row < top) top = cell.row;
      if (cell.row > bottom) bottom = cell.row;
      if (cell.col < left) left = cell.col;
      if (cell.col > right) right = cell.col;
    }
    return bottom < 0 ? null : { top, left, bottom, right };
  }

  /** 열 너비(글자 수) */
  colWidth(col) {
    const found = this.meta.cols.find((item) => col + 1 >= item.min && col + 1 <= item.max);
    if (found?.hidden) return 0;
    return found?.width ?? this.meta.defaultColWidth;
  }

  colHidden(col) {
    return !!this.meta.cols.find((item) => col + 1 >= item.min && col + 1 <= item.max)?.hidden;
  }

  /** 행 높이(pt) */
  rowHeight(row) {
    const meta = this.meta.rows.get(row);
    if (meta?.hidden) return 0;
    return meta?.ht ?? this.meta.defaultRowHeight;
  }

  rowHidden(row) {
    return !!this.meta.rows.get(row)?.hidden;
  }

  /** 이 칸을 덮는 병합 범위 */
  mergeAt(row, col) {
    return this.meta.merges.find((range) => row >= range.top && row <= range.bottom && col >= range.left && col <= range.right) || null;
  }
}

// ── 읽기 ──────────────────────────────────────────────────────────────

const readCellValue = (cellEl, sst) => {
  const type = cellEl.attrs.t || "n";
  let vEl = null;
  let fEl = null;
  let isEl = null;
  for (const item of cellEl.children) {
    if (typeof item !== "object" || item.name === undefined) continue;
    const name = localName(item.name);
    if (name === "v") vEl = item;
    else if (name === "f") fEl = item;
    else if (name === "is") isEl = item;
  }
  const raw = vEl ? textOf(vEl) : null;
  let value = null;
  if (type === "s") value = raw === null ? null : sst[Number(raw)]?.text ?? "";
  else if (type === "inlineStr") value = isEl ? richText(isEl) : raw ?? "";
  else if (type === "str") value = raw === null ? "" : decodeXString(raw);
  else if (type === "b") value = raw === null ? null : raw === "1" || raw === "true";
  else if (type === "e") value = raw === null ? null : new FormulaError(raw);
  else if (type === "d") value = raw;
  else if (raw !== null && raw !== "") {
    const number = Number(raw);
    value = Number.isFinite(number) ? number : raw;
  }
  return { value, fEl };
};

/** <si>나 <is> 안의 글 (rPh 읽는 법 표시는 뺀다) */
const richText = (node) => {
  let out = "";
  for (const item of node.children) {
    if (typeof item !== "object" || item.name === undefined) continue;
    const name = localName(item.name);
    if (name === "t") out += decodeXString(textOf(item));
    else if (name === "r") out += decodeXString(textOf(kid(item, "t")));
  }
  return out;
};

/** 시트 XML에서 셀 말고 나머지(열 너비·병합·틀 고정 등)를 읽는다 */
const readSheetMeta = (sheet, xml) => {
  const root = xml.root;
  sheet.xml = xml;
  const meta = sheet.meta;
  const format = kid(root, "sheetFormatPr");
  if (format) {
    if (format.attrs.defaultColWidth) meta.defaultColWidth = Number(format.attrs.defaultColWidth);
    else if (format.attrs.baseColWidth) meta.defaultColWidth = Number(format.attrs.baseColWidth) + 0.71;
    if (format.attrs.defaultRowHeight) meta.defaultRowHeight = Number(format.attrs.defaultRowHeight);
  }
  meta.cols = kids(kid(root, "cols"), "col").map((item) => ({
    min: Number(item.attrs.min),
    max: Number(item.attrs.max),
    width: item.attrs.width !== undefined ? Number(item.attrs.width) : undefined,
    hidden: item.attrs.hidden === "1" || item.attrs.hidden === "true",
    attrs: { ...item.attrs },
  }));
  meta.merges = kids(kid(root, "mergeCells"), "mergeCell")
    .map((item) => parseRangeA1(item.attrs.ref || ""))
    .filter(Boolean);
  const view = kid(kid(root, "sheetViews"), "sheetView");
  if (view) {
    if (view.attrs.showGridLines === "0" || view.attrs.showGridLines === "false") meta.gridLines = false;
    if (view.attrs.zoomScale) meta.zoom = Number(view.attrs.zoomScale) || 100;
    const pane = kid(view, "pane");
    if (pane && (pane.attrs.state === "frozen" || pane.attrs.state === "frozenSplit")) {
      meta.freeze = { rows: Math.round(Number(pane.attrs.ySplit) || 0), cols: Math.round(Number(pane.attrs.xSplit) || 0) };
    }
  }
};

/** 행 요소의 속성 → meta.rows (r·spans 말고 다른 속성이 있을 때만) */
const readRowAttrs = (meta, rowIndex, attrs) => {
  const rowAttrs = {};
  let special = false;
  for (const key in attrs) {
    if (key === "r" || key === "spans") continue;
    rowAttrs[key] = attrs[key];
    special = true;
  }
  if (special) {
    meta.rows.set(rowIndex, {
      attrs: rowAttrs,
      ht: rowAttrs.ht !== undefined ? Number(rowAttrs.ht) : undefined,
      hidden: rowAttrs.hidden === "1" || rowAttrs.hidden === "true",
    });
  }
};

/** 구글 시트는 수식 오류 값을 글(t="str")로 적는다: "#DIV/0!" 같은 글이면 오류 값으로 읽는다 */
const ERROR_TEXT = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|ERROR!|CALC!|SPILL!)$/;

/** 셀 하나를 만든다. formula: { text, attrs } 또는 null. el: 원래 XML(요소 또는 글) */
const buildCell = (rowIndex, colIndex, s, value, formula, el, type, shared) => {
  const cell = { row: rowIndex, col: colIndex, s, v: value, f: null, fk: null, el, changed: false };
  if (formula) {
    const kind = formula.attrs.t || null;
    cell.fk = kind === "normal" ? null : kind;
    cell.f = fromFileFormula(formula.text);
    if (type === "str" && typeof value === "string" && ERROR_TEXT.test(value)) cell.v = new FormulaError(value);
    cell.cached = cell.v;
    if (kind === "shared") {
      cell.fsi = formula.attrs.si;
      if (formula.attrs.ref) {
        cell.fref = formula.attrs.ref;
        shared.set(cell.fsi, cell);
      }
    } else if (kind === "array" || kind === "dataTable") cell.fref = formula.attrs.ref;
  }
  return cell;
};

/** 공유 수식: 첫 칸의 글을 옮겨 각 칸의 수식 글을 만든다 */
const expandSharedFormulas = (cells, shared) => {
  if (!shared.size) return;
  for (const cell of cells.values()) {
    if (cell.fk !== "shared" || cell.fref) continue;
    const master = shared.get(cell.fsi);
    if (!master) continue;
    cell.f = translateFormula(master.f, cell.row - master.row, cell.col - master.col);
  }
};

/** (느린 길) 나무로 읽은 sheetData의 셀들 */
const readCellsFromTree = (sheet, sheetData, sst) => {
  const cells = sheet.cells;
  const meta = sheet.meta;
  let rowIndex = -1;
  const shared = new Map();
  for (const rowEl of sheetData.children) {
    if (typeof rowEl !== "object" || rowEl.name === undefined) continue;
    rowIndex = rowEl.attrs.r ? Number(rowEl.attrs.r) - 1 : rowIndex + 1;
    readRowAttrs(meta, rowIndex, rowEl.attrs);
    let colIndex = -1;
    for (const cellEl of rowEl.children) {
      if (typeof cellEl !== "object" || cellEl.name === undefined) continue;
      if (cellEl.attrs.r) {
        const [, col] = decodeAddress(cellEl.attrs.r);
        colIndex = col;
      } else colIndex += 1;
      const { value, fEl } = readCellValue(cellEl, sst);
      const formula = fEl ? { text: textOf(fEl), attrs: fEl.attrs } : null;
      cells.set(cellKey(rowIndex, colIndex), buildCell(rowIndex, colIndex, Number(cellEl.attrs.s) || 0, value, formula, cellEl, cellEl.attrs.t || "n", shared));
    }
  }
  expandSharedFormulas(cells, shared);
  // 셀 요소는 셀이 들고 있으니 나무에서는 비운다 (저장할 때 다시 채운다)
  sheetData.children = [];
};

class SlowPath extends Error {}

/** 여는 태그의 끝 '>' 자리 (속성 값 안의 '>'는 건너뛴다) */
const tagEnd = (text, from) => {
  let quote = 0;
  for (let i = from; i < text.length; i += 1) {
    const ch = text.charCodeAt(i);
    if (quote) {
      if (ch === quote) quote = 0;
    } else if (ch === 34 || ch === 39) quote = ch;
    else if (ch === 62) return i;
  }
  throw new SlowPath();
};

/** 태그 이름과 속성 글: <x:c r="A1" s="2"> → { name: "x:c", local: "c", attrsText } */
const tagParts = (text, lt, gt) => {
  let end = lt + 1;
  while (end < gt) {
    const ch = text.charCodeAt(end);
    if (ch === 32 || ch === 9 || ch === 10 || ch === 13 || ch === 47) break;
    end += 1;
  }
  const name = text.slice(lt + 1, end);
  const colon = name.indexOf(":");
  return { name, local: colon < 0 ? name : name.slice(colon + 1), attrsText: text.slice(end, text.charCodeAt(gt - 1) === 47 ? gt - 1 : gt) };
};

/** 셀 안(<c>와 </c> 사이)의 v·f·is */
const readCellInner = (text, start, end) => {
  let v = null;
  let formula = null;
  let inline = null;
  let pos = start;
  while (pos < end) {
    const lt = text.indexOf("<", pos);
    if (lt < 0 || lt >= end) break;
    const next = text[lt + 1];
    if (next === "/" || next === "!" || next === "?") {
      pos = text.indexOf(">", lt) + 1;
      continue;
    }
    const gt = tagEnd(text, lt);
    const { name, local, attrsText } = tagParts(text, lt, gt);
    let inner = "";
    let after = gt + 1;
    if (text.charCodeAt(gt - 1) !== 47) {
      const close = text.indexOf(`</${name}>`, gt);
      if (close < 0 || close > end) throw new SlowPath();
      inner = text.slice(gt + 1, close);
      after = close + name.length + 3;
    }
    if (local === "v") v = inner.includes("<") ? textOf(parseXml(text.slice(lt, after)).root) : decodeXmlContent(inner);
    else if (local === "f") formula = { text: inner.includes("<") ? textOf(parseXml(text.slice(lt, after)).root) : decodeXmlContent(inner), attrs: parseAttrs(attrsText) };
    else if (local === "is") inline = richText(parseXml(text.slice(lt, after)).root);
    pos = after;
  }
  return { v, formula, inline };
};

const cellValueOf = (type, raw, inline, sst) => {
  if (type === "s") return raw === null ? null : sst[Number(raw)]?.text ?? "";
  if (type === "inlineStr") return inline ?? raw ?? "";
  if (type === "str") return raw === null ? "" : decodeXString(raw);
  if (type === "b") return raw === null ? null : raw === "1" || raw === "true";
  if (type === "e") return raw === null ? null : new FormulaError(raw);
  if (type === "d") return raw;
  if (raw !== null && raw !== "") {
    const number = Number(raw);
    return Number.isFinite(number) ? number : raw;
  }
  return null;
};

/**
 * (빠른 길) sheetData 글을 바로 훑어 셀을 만든다. 셀이 수십만 개인 시트를 나무로 바꾸면 메모리가 크게 들어서다.
 * 고치지 않은 셀은 원래 XML 글(el: 문자열)을 들고 있다가 저장할 때 그대로 쓴다. 모르는 요소를 만나면 SlowPath.
 */
const scanSheetData = (sheet, text, start, end, sst) => {
  const cells = sheet.cells;
  const meta = sheet.meta;
  const shared = new Map();
  let rowIndex = -1;
  let colIndex = -1;
  let pos = start;
  while (pos < end) {
    const lt = text.indexOf("<", pos);
    if (lt < 0 || lt >= end) break;
    const next = text[lt + 1];
    if (next === "/") {
      pos = text.indexOf(">", lt) + 1;
      continue;
    }
    if (next === "!" || next === "?") {
      if (!text.startsWith("<!--", lt)) throw new SlowPath();
      pos = text.indexOf("-->", lt) + 3;
      continue;
    }
    const gt = tagEnd(text, lt);
    const { name, local, attrsText } = tagParts(text, lt, gt);
    if (local === "row") {
      const attrs = parseAttrs(attrsText);
      rowIndex = attrs.r ? Number(attrs.r) - 1 : rowIndex + 1;
      colIndex = -1;
      readRowAttrs(meta, rowIndex, attrs);
      pos = gt + 1;
      continue;
    }
    if (local !== "c") throw new SlowPath();
    let after = gt + 1;
    let inner = { v: null, formula: null, inline: null };
    if (text.charCodeAt(gt - 1) !== 47) {
      const close = text.indexOf(`</${name}>`, gt);
      if (close < 0 || close > end) throw new SlowPath();
      inner = readCellInner(text, gt + 1, close);
      after = close + name.length + 3;
    }
    const attrs = parseAttrs(attrsText);
    if (attrs.r) colIndex = decodeAddress(attrs.r)[1];
    else colIndex += 1;
    const type = attrs.t || "n";
    const value = cellValueOf(type, inner.v, inner.inline, sst);
    cells.set(cellKey(rowIndex, colIndex), buildCell(rowIndex, colIndex, Number(attrs.s) || 0, value, inner.formula, text.slice(lt, after), type, shared));
    pos = after;
  }
  expandSharedFormulas(cells, shared);
};

const SHEET_DATA_OPEN = /<((?:[A-Za-z_][\w.-]*:)?sheetData)(\s[^>]*?)?(\/?)>/;

/** 시트 XML 글 → 시트. sheetData는 빠른 길로 훑고, 나머지만 나무로 만든다 */
const parseWorksheetText = (sheet, text, sst) => {
  const match = SHEET_DATA_OPEN.exec(text);
  if (match && !match[3]) {
    const qname = match[1];
    const openEnd = match.index + match[0].length;
    const close = text.indexOf(`</${qname}>`, openEnd);
    if (close >= 0) {
      try {
        scanSheetData(sheet, text, openEnd, close, sst);
        const rest = text.slice(0, match.index) + match[0].slice(0, -1) + "/>" + text.slice(close + qname.length + 3);
        readSheetMeta(sheet, parseXml(rest));
        return;
      } catch (error) {
        if (!(error instanceof SlowPath)) throw error;
        sheet.cells = new Map();
        sheet.meta.rows = new Map();
      }
    }
  }
  const xml = parseXml(text);
  readSheetMeta(sheet, xml);
  const sheetData = kid(xml.root, "sheetData");
  if (sheetData) readCellsFromTree(sheet, sheetData, sst);
};

// ── 통합 문서 ─────────────────────────────────────────────────────────

export class Workbook {
  constructor(pkg) {
    this.pkg = pkg;
    this.path = "xl/workbook.xml";
    /** @type {Sheet[]} */
    this.sheets = [];
    this.sst = null;
    this.styles = null;
    this.date1904 = false;
    this.kind = "xlsx";
    this.tx = null;
    this.version = 0;
    /** 이 앱이 계산하지 못하는 함수 등 (calc.js가 채운다) */
    this.calcIssues = [];
    this.formulasChanged = false;
    /** (시트, 행, 열, 수식 글) → 값. 다시 계산할 때마다 calc.js가 새로 둔다 (조건부 서식의 수식 조건 등) */
    this.evaluate = null;
  }

  /** @param {Uint8Array} bytes */
  static load(bytes) {
    const pkg = Package.load(bytes);
    if (!pkg.has("[Content_Types].xml")) throw new XlsxError("xlsx 파일이 아니에요 ([Content_Types].xml이 없어요).", "NOT_XLSX");
    const wb = new Workbook(pkg);
    const start = pkg.rels("").find((rel) => relKind(rel.type) === "officeDocument");
    wb.path = start?.path || "xl/workbook.xml";
    const xml = pkg.xml(wb.path);
    if (!xml || localName(xml.root.name) !== "workbook") {
      if (pkg.has("word/document.xml")) throw new XlsxError("워드 문서(docx)예요. 시트 파일(xlsx)을 열어 주세요.", "NOT_XLSX");
      if (pkg.has("ppt/presentation.xml")) throw new XlsxError("파워포인트 파일(pptx)이에요. 시트 파일(xlsx)을 열어 주세요.", "NOT_XLSX");
      throw new XlsxError("시트 파일(xlsx)이 아니에요.", "NOT_XLSX");
    }
    const mainType = pkg.contentType(wb.path) || "";
    if (/macroEnabled/i.test(mainType)) wb.kind = "xlsm";
    else if (/template/i.test(mainType)) wb.kind = "xltx";
    const props = kid(xml.root, "workbookPr");
    wb.date1904 = props?.attrs.date1904 === "1" || props?.attrs.date1904 === "true";

    const rels = pkg.rels(wb.path);
    const relById = new Map(rels.map((rel) => [rel.id, rel]));
    const sstRel = rels.find((rel) => relKind(rel.type) === "sharedStrings");
    const stylesRel = rels.find((rel) => relKind(rel.type) === "styles");
    const themeRel = rels.find((rel) => relKind(rel.type) === "theme");
    wb.#readSharedStrings(sstRel?.path || null);
    const themeColors = readThemeColors(themeRel?.path ? pkg.xml(themeRel.path) : null);
    const stylesXml = stylesRel?.path ? pkg.xml(stylesRel.path) : null;
    wb.styles = new Styles(stylesXml, themeColors);
    wb.stylesPath = stylesXml ? stylesRel.path : null;

    for (const item of kids(kid(xml.root, "sheets"), "sheet")) {
      const rId = item.attrs["r:id"] || Object.entries(item.attrs).find(([key]) => /:id$/.test(key))?.[1];
      const rel = relById.get(rId);
      const kind = relKind(rel?.type);
      const sheet = new Sheet(wb, {
        name: item.attrs.name,
        sheetId: item.attrs.sheetId,
        rId,
        path: rel?.path || null,
        kind: kind === "worksheet" ? "worksheet" : kind || "unknown",
        state: item.attrs.state || "visible",
      });
      if (sheet.isWorksheet && sheet.path && pkg.files.has(sheet.path)) {
        parseWorksheetText(sheet, readText(pkg.files.get(sheet.path)), wb.sst.strings);
      } else if (sheet.isWorksheet) sheet.kind = "missing";
      wb.sheets.push(sheet);
    }
    if (!wb.sheets.some((sheet) => sheet.isWorksheet)) throw new XlsxError("볼 수 있는 시트가 없는 파일이에요.", "NOT_XLSX");
    return wb;
  }

  #readSharedStrings(path) {
    const xml = path ? this.pkg.xml(path) : null;
    const strings = xml ? kids(xml.root, "si").map((si) => ({ text: richText(si), rich: !!kid(si, "r") })) : [];
    const index = new Map();
    strings.forEach((item, i) => {
      if (!item.rich && !index.has(item.text)) index.set(item.text, i);
    });
    this.sst = { path, xml, strings, index };
  }

  /** 글을 공유 글 목록에 넣고 번호를 돌려준다 (같은 글이 있으면 그 번호). 공유 글 파일이 없으면 만든다 */
  stringIndex(text) {
    const value = String(text);
    const known = this.sst.index.get(value);
    if (known !== undefined) return known;
    if (!this.sst.xml) this.#createSharedStrings();
    const root = this.sst.xml.root;
    const t = { name: prefixed(root, "t"), attrs: /^\s|\s$|\n/.test(value) ? { "xml:space": "preserve" } : {}, children: [encodeXString(value)] };
    root.children.push({ name: prefixed(root, "si"), attrs: {}, children: [t] });
    this.sst.strings.push({ text: value, rich: false });
    const index = this.sst.strings.length - 1;
    this.sst.index.set(value, index);
    this.pkg.touch(this.sst.path);
    return index;
  }

  #createSharedStrings() {
    const path = "xl/sharedStrings.xml";
    const xml = parseXml('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>');
    this.pkg.setXml(path, xml);
    this.pkg.addRel(this.path, REL.sharedStrings, path);
    this.pkg.setContentType(path, CONTENT_TYPE.sharedStrings);
    this.sst.path = path;
    this.sst.xml = xml;
  }

  get workbookXml() {
    return this.pkg.xml(this.path);
  }

  /** 정의된 이름: [{ name, text, localSheet(시트 순번 또는 null), hidden }] */
  get definedNames() {
    return kids(kid(this.workbookXml.root, "definedNames"), "definedName").map((item) => ({
      name: item.attrs.name,
      text: textOf(item),
      localSheet: item.attrs.localSheetId !== undefined ? Number(item.attrs.localSheetId) : null,
      hidden: item.attrs.hidden === "1",
      el: item,
    }));
  }

  get worksheets() {
    return this.sheets.filter((sheet) => sheet.isWorksheet);
  }

  /** 시트 찾기 (이름은 대소문자 구분 없이, 숫자면 1부터 순번) */
  sheet(nameOrIndex) {
    if (typeof nameOrIndex === "number") return this.sheets[nameOrIndex] || null;
    const lower = String(nameOrIndex).toLowerCase();
    return this.sheets.find((sheet) => sheet.name.toLowerCase() === lower) || null;
  }

  /** 처음 보일 시트 (bookViews의 activeTab) */
  get activeSheetIndex() {
    const view = kid(kid(this.workbookXml.root, "bookViews"), "workbookView");
    const index = Number(view?.attrs.activeTab) || 0;
    return this.sheets[index]?.isWorksheet ? index : Math.max(0, this.sheets.findIndex((sheet) => sheet.isWorksheet));
  }

  // ── 되돌리기 ──────────────────────────────────────────────────────────

  /** 편집 하나를 시작한다. 그동안 바꾼 것을 기억해 commit()이 되돌리기 한 단계로 돌려준다 */
  begin(label = "") {
    this.tx = { label, cells: new Map(), meta: new Map(), sheetXml: new Map(), parts: new Map(), sheets: null, sheetProps: new Map() };
    return this.tx;
  }

  commit() {
    const tx = this.tx;
    this.tx = null;
    this.version += 1;
    return tx;
  }

  /** 편집을 되돌린다. 다시 실행할 수 있게 반대 편집을 돌려준다 */
  revert(tx) {
    const redo = { label: tx.label, cells: new Map(), meta: new Map(), sheetXml: new Map(), parts: new Map(), sheets: null, sheetProps: new Map() };
    if (tx.sheets) {
      redo.sheets = [...this.sheets];
      this.sheets = [...tx.sheets];
    }
    for (const [sheet, props] of tx.sheetProps) {
      redo.sheetProps.set(sheet, { name: sheet.name, state: sheet.state, path: sheet.path, rId: sheet.rId });
      Object.assign(sheet, props);
      sheet.dirty = true;
    }
    for (const [sheet, before] of tx.cells) {
      const after = new Map();
      for (const [key, cell] of before) {
        after.set(key, sheet.cells.get(key));
        if (cell) sheet.cells.set(key, cell);
        else sheet.cells.delete(key);
      }
      redo.cells.set(sheet, after);
      sheet.dirty = true;
    }
    for (const [sheet, meta] of tx.meta) {
      redo.meta.set(sheet, sheet.meta);
      sheet.meta = meta;
      sheet.dirty = true;
    }
    for (const [sheet, xml] of tx.sheetXml) {
      redo.sheetXml.set(sheet, sheet.xml);
      sheet.xml = xml;
      sheet.dirty = true;
    }
    for (const [path, before] of tx.parts) {
      redo.parts.set(path, this.#partState(path));
      this.#restorePart(path, before);
    }
    if (tx.parts.has(this.sst.path)) this.#readSharedStrings(this.sst.path);
    this.version += 1;
    this.formulasChanged = true;
    return redo;
  }

  #partState(path) {
    const tree = this.pkg.trees.get(path);
    return { exists: this.pkg.files.has(path), bytes: this.pkg.files.get(path), tree: tree ? { xml: cloneNode(tree.xml.root), prolog: tree.xml.prolog, epilog: tree.xml.epilog, dirty: tree.dirty } : null };
  }

  #restorePart(path, state) {
    if (!state.exists) {
      this.pkg.remove(path);
      return;
    }
    this.pkg.files.set(path, state.bytes);
    if (state.tree) {
      // 나무는 그 자리에서 바꾼다 (다른 곳이 같은 나무를 들고 있다: styles, sst)
      const current = this.pkg.trees.get(path);
      const xml = { prolog: state.tree.prolog, root: cloneNode(state.tree.xml), epilog: state.tree.epilog };
      if (current) {
        current.xml.prolog = xml.prolog;
        current.xml.root = xml.root;
        current.xml.epilog = xml.epilog;
        current.dirty = true;
      } else this.pkg.trees.set(path, { xml, dirty: true });
      if (this.styles && path === this.stylesPath) this.styles.reload(current ? current.xml : xml);
    } else this.pkg.trees.delete(path);
  }

  /** 셀을 바꾸기 전에 부른다 (편집 안이면 원래 셀을 기억) */
  #rememberCell(sheet, key) {
    if (!this.tx) return;
    let map = this.tx.cells.get(sheet);
    if (!map) {
      map = new Map();
      this.tx.cells.set(sheet, map);
    }
    if (!map.has(key)) map.set(key, sheet.cells.get(key));
  }

  /** 셀을 넣거나(null이면 지운다) */
  putCell(sheet, row, col, cell) {
    const key = cellKey(row, col);
    this.#rememberCell(sheet, key);
    const before = sheet.cells.get(key);
    if (cell) sheet.cells.set(key, { ...cell, row, col });
    else sheet.cells.delete(key);
    sheet.dirty = true;
    if ((before && before.f !== null) || (cell && cell.f !== null && cell.f !== undefined)) this.formulasChanged = true;
  }

  /** 모양을 고칠 준비: styles.xml을 되돌리기에 기억하고(없으면 만든다) Styles를 돌려준다 */
  stylesForEdit() {
    if (!this.stylesPath) {
      const path = "xl/styles.xml";
      this.rememberPart(path);
      this.pkg.setXml(path, this.styles.xml);
      this.touchPart(this.path);
      this.touchPart("[Content_Types].xml");
      this.touchPart(`xl/_rels/${this.path.split("/").pop()}.rels`);
      this.pkg.addRel(this.path, REL.styles, path);
      this.pkg.setContentType(path, CONTENT_TYPE.styles);
      this.stylesPath = path;
    }
    this.touchPart(this.stylesPath);
    return this.styles;
  }

  /** 시트의 셀을 통째로 바꾼다 (행 넣기 등). 원래 셀을 모두 기억한다 */
  replaceCells(sheet, cells) {
    if (this.tx) {
      let map = this.tx.cells.get(sheet);
      if (!map) {
        map = new Map();
        this.tx.cells.set(sheet, map);
      }
      for (const key of sheet.cells.keys()) if (!map.has(key)) map.set(key, sheet.cells.get(key));
      for (const key of cells.keys()) if (!map.has(key)) map.set(key, undefined);
    }
    sheet.cells = cells;
    sheet.dirty = true;
    this.formulasChanged = true;
  }

  /** 행 높이·열 너비·병합·틀 고정을 바꾼다: 고칠 함수에 meta 사본을 준다 */
  updateMeta(sheet, change) {
    if (this.tx && !this.tx.meta.has(sheet)) this.tx.meta.set(sheet, sheet.meta);
    const meta = { ...sheet.meta, rows: new Map(sheet.meta.rows), cols: sheet.meta.cols.map((item) => ({ ...item, attrs: { ...item.attrs } })), merges: sheet.meta.merges.map((item) => ({ ...item })) };
    change(meta);
    sheet.meta = meta;
    sheet.dirty = true;
  }

  /** 시트 XML(조건부 서식·데이터 유효성 등)을 고치기 전에 부른다 */
  touchSheetXml(sheet) {
    if (this.tx && !this.tx.sheetXml.has(sheet)) this.tx.sheetXml.set(sheet, { prolog: sheet.xml.prolog, root: cloneNode(sheet.xml.root), epilog: sheet.xml.epilog });
    sheet.dirty = true;
    return sheet.xml;
  }

  /** 묶음 안 XML 파일을 고치기 전에 부른다. 나무를 돌려준다 */
  touchPart(path) {
    if (this.tx && !this.tx.parts.has(path)) {
      this.pkg.xml(path);
      this.tx.parts.set(path, this.#partState(path));
    }
    const xml = this.pkg.xml(path);
    this.pkg.touch(path);
    return xml;
  }

  /** 파일을 더하거나 빼기 전에 부른다 */
  rememberPart(path) {
    if (this.tx && !this.tx.parts.has(path)) this.tx.parts.set(path, this.#partState(path));
  }

  /** 시트 목록(차례·더하기·빼기)을 바꾸기 전에 부른다 */
  rememberSheets() {
    if (this.tx && !this.tx.sheets) this.tx.sheets = [...this.sheets];
  }

  /** 시트 이름·상태를 바꾸기 전에 부른다 */
  rememberSheetProps(sheet) {
    if (this.tx && !this.tx.sheetProps.has(sheet)) this.tx.sheetProps.set(sheet, { name: sheet.name, state: sheet.state, path: sheet.path, rId: sheet.rId });
  }

  /**
   * 열었을 때 이 앱이 계산한 값을 수식 칸에 적어 둔다(base). 저장할 때 지금 값이 base와 같으면 편집의 영향을 받지 않은 칸이라
   * 파일에 있던 계산 값을 그대로 둔다 (isStale). 셀을 옮겨도({...cell}) base가 따라간다.
   */
  markBaseline() {
    for (const sheet of this.worksheets) {
      for (const [key, value] of sheet.computed) {
        const cell = sheet.cells.get(key);
        if (cell && cell.f !== null) cell.base = value;
      }
    }
  }

  /** 공유 수식 묶음을 낱낱의 수식으로 푼다 (묶음의 첫 칸이나 범위가 바뀔 때) */
  expandShared(sheet, si) {
    for (const cell of [...sheet.cells.values()]) {
      if (cell.fk !== "shared" || cell.fsi !== si) continue;
      this.putCell(sheet, cell.row, cell.col, { ...cell, fk: null, fsi: undefined, fref: undefined, changed: true });
    }
  }

  // ── 저장 ──────────────────────────────────────────────────────────────

  #writeSheet(sheet) {
    const xml = { prolog: sheet.xml.prolog, root: cloneNode(sheet.xml.root), epilog: sheet.xml.epilog };
    const root = xml.root;
    const el = (name, attrs = {}, children = []) => ({ name: prefixed(root, name), attrs, children });
    const meta = sheet.meta;
    const used = sheet.usedRange({ withStyles: true });
    putInOrder(root, el("dimension", { ref: used ? rangeToA1(used) : "A1" }), WORKSHEET_ORDER);

    // 틀 고정
    const views = kid(root, "sheetViews") || putInOrder(root, el("sheetViews"), WORKSHEET_ORDER);
    let view = kid(views, "sheetView");
    if (!view) {
      view = el("sheetView", { workbookViewId: "0" });
      views.children.push(view);
    }
    const oldPane = kid(view, "pane");
    const wasFrozen = oldPane && (oldPane.attrs.state === "frozen" || oldPane.attrs.state === "frozenSplit");
    if (meta.freeze && (meta.freeze.rows || meta.freeze.cols)) {
      const { rows, cols } = meta.freeze;
      const pane = el("pane", {
        ...(cols ? { xSplit: String(cols) } : {}),
        ...(rows ? { ySplit: String(rows) } : {}),
        topLeftCell: rangeToA1({ top: rows, left: cols, bottom: rows, right: cols }),
        activePane: rows && cols ? "bottomRight" : rows ? "bottomLeft" : "topRight",
        state: "frozen",
      });
      view.children = view.children.filter((item) => !(typeof item === "object" && ["pane", "selection"].includes(localName(item.name || ""))));
      view.children.unshift(pane);
    } else if (wasFrozen) {
      view.children = view.children.filter((item) => !(typeof item === "object" && ["pane", "selection"].includes(localName(item.name || ""))));
    }

    // 열
    if (meta.cols.length) {
      putInOrder(root, el("cols", {}, meta.cols.map((item) => el("col", { ...item.attrs, min: String(item.min), max: String(item.max) }))), WORKSHEET_ORDER);
    } else removeKids(root, "cols");

    // 셀
    const sheetData = kid(root, "sheetData") || putInOrder(root, el("sheetData"), WORKSHEET_ORDER);
    const byRow = new Map();
    for (const cell of sheet.cells.values()) {
      let list = byRow.get(cell.row);
      if (!list) byRow.set(cell.row, (list = []));
      list.push(cell);
    }
    const rowNumbers = [...new Set([...byRow.keys(), ...meta.rows.keys()])].sort((a, b) => a - b);
    sheetData.children = rowNumbers.map((row) => {
      const cells = (byRow.get(row) || []).sort((a, b) => a.col - b.col);
      const attrs = { r: String(row + 1), ...(meta.rows.get(row)?.attrs || {}) };
      return el("row", attrs, cells.map((cell) => this.#cellElement(sheet, cell, root)));
    });

    // 병합
    if (meta.merges.length) {
      putInOrder(root, el("mergeCells", { count: String(meta.merges.length) }, meta.merges.map((range) => el("mergeCell", { ref: rangeToA1(range) }))), WORKSHEET_ORDER);
    } else removeKids(root, "mergeCells");
    return encodeText(serializeXml(xml));
  }

  /** 셀 하나의 XML 요소. 고치지 않은 셀은 원래 요소를 그대로 (자리만 옮겼으면 주소만 고쳐) 쓴다 */
  #cellElement(sheet, cell, root) {
    const key = cellKey(cell.row, cell.col);
    const computed = sheet.computed.has(key) ? sheet.computed.get(key) : cell.v;
    const address = rangeToA1({ top: cell.row, left: cell.col, bottom: cell.row, right: cell.col });
    if (cell.el && !cell.changed) {
      const stale = isStale(cell, computed);
      // 빠르게 읽은 셀은 원래 XML 글을 들고 있다 (그대로 쓴다)
      if (!cell.moved && !stale) return typeof cell.el === "string" ? { raw: cell.el } : cell.el;
      const copy = typeof cell.el === "string" ? parseXml(cell.el).root : cloneNode(cell.el);
      copy.attrs.r = address;
      if (stale) setFormulaValue(copy, computed, root);
      return copy;
    }
    const attrs = { r: address };
    if (cell.s) attrs.s = String(cell.s);
    const children = [];
    const el = (name, a = {}, c = []) => ({ name: prefixed(root, name), attrs: a, children: c });
    if (cell.f !== null) {
      const fAttrs = {};
      if (cell.fk === "array" || cell.fk === "dataTable") {
        fAttrs.t = cell.fk;
        if (cell.fref) fAttrs.ref = cell.fref;
      } else if (cell.fk === "shared") {
        fAttrs.t = "shared";
        if (cell.fref) fAttrs.ref = cell.fref;
        fAttrs.si = cell.fsi;
      }
      const sharedMember = cell.fk === "shared" && !cell.fref;
      children.push(el("f", fAttrs, sharedMember ? [] : [toFileFormula(cell.f)]));
      const value = computed instanceof FormulaError && computed.code === "#순환!" ? cell.cached ?? null : computed;
      const typed = valueChild(value, el);
      if (typed.t) attrs.t = typed.t === "s" ? "str" : typed.t;
      if (typed.v !== null) children.push(el("v", {}, [typed.v]));
    } else if (cell.v !== null && cell.v !== undefined && cell.v !== "") {
      if (typeof cell.v === "string") {
        attrs.t = "s";
        children.push(el("v", {}, [String(this.stringIndex(fitText(cell.v)))]));
      } else {
        const typed = valueChild(cell.v, el);
        if (typed.t) attrs.t = typed.t;
        if (typed.v !== null) children.push(el("v", {}, [typed.v]));
      }
    }
    return { name: prefixed(root, "c"), attrs, children };
  }

  /** 시트 하나에 계산 값이 파일과 달라진 수식 칸이 있는지 */
  #hasStaleFormulas(sheet) {
    for (const [key, value] of sheet.computed) {
      const cell = sheet.cells.get(key);
      if (cell && !cell.changed && isStale(cell, value)) return true;
    }
    return false;
  }

  /** 저장할 바이트 */
  toBytes() {
    const extra = new Map();
    let anyFormulaChange = this.formulasChanged;
    for (const sheet of this.sheets) {
      if (!sheet.isWorksheet || !sheet.path) continue;
      const stale = this.#hasStaleFormulas(sheet);
      if (stale) anyFormulaChange = true;
      if (sheet.dirty || stale) extra.set(sheet.path, this.#writeSheet(sheet));
    }
    if (extra.size || anyFormulaChange) this.#prepareCalc();
    // 공유 글 수(count·uniqueCount)는 시트를 다시 쓸 때만 고친다 (고치지 않은 파일의 sharedStrings.xml은 바이트 그대로)
    if (this.sst.xml && (extra.size || this.pkg.trees.get(this.sst.path)?.dirty)) {
      const root = this.sst.xml.root;
      let count = 0;
      for (const sheet of this.worksheets) for (const cell of sheet.cells.values()) if (sharedStringCell(cell)) count += 1;
      const unique = String(this.sst.strings.length);
      if (root.attrs.count !== String(count) || root.attrs.uniqueCount !== unique) {
        root.attrs.count = String(count);
        root.attrs.uniqueCount = unique;
        this.pkg.touch(this.sst.path);
      }
    }
    return this.pkg.toBytes(extra);
  }

  /** 수식을 고쳤으면 엑셀이 열 때 다시 계산하게 한다: calcChain을 빼고 fullCalcOnLoad를 켠다 */
  #prepareCalc() {
    const rels = this.pkg.rels(this.path);
    for (const rel of rels) {
      if (relKind(rel.type) !== "calcChain") continue;
      this.pkg.removeRel(this.path, rel.id);
      if (rel.path) {
        this.pkg.remove(rel.path);
        this.pkg.removeContentType(rel.path);
      }
    }
    const root = this.workbookXml.root;
    let calcPr = kid(root, "calcPr");
    if (!calcPr) calcPr = putInOrder(root, { name: prefixed(root, "calcPr"), attrs: {}, children: [] }, WORKBOOK_ORDER);
    calcPr.attrs.fullCalcOnLoad = "1";
    this.pkg.touch(this.path);
  }
}

/** 공유 글을 가리키는 칸인가 (저장할 때 t="s"로 쓰이는 칸) */
const SHARED_STRING_TAG = /^<[^>]*\st="s"/;
const sharedStringCell = (cell) => {
  if (cell.el && !cell.changed) return typeof cell.el === "string" ? SHARED_STRING_TAG.test(cell.el) : cell.el.attrs?.t === "s";
  return cell.f === null && typeof cell.v === "string" && cell.v !== "";
};

/**
 * 파일에 적힌 계산 값을 새 값으로 바꿔 써야 하는 수식 칸인가.
 * 열었을 때 계산한 값(base)과 지금 값이 같으면 이번 편집의 영향을 받지 않은 칸이라 파일 값을 그대로 둔다
 * (TODAY 같은 함수, 실수 끝자리, 구글 시트가 적은 값 차이 때문에 고치지 않은 시트를 다시 쓰지 않으려고).
 */
const isStale = (cell, computed) => {
  if (cell.f === null || cell.fk === "array" || cell.fk === "dataTable") return false;
  if (computed instanceof FormulaError && computed.code === "#순환!") return false;
  if (sameValue(computed, cell.cached)) return false;
  return !(cell.base !== undefined && sameValue(computed, cell.base));
};

const sameValue = (a, b) => {
  if (a instanceof FormulaError || b instanceof FormulaError) return a instanceof FormulaError && b instanceof FormulaError && a.code === b.code;
  if (typeof a === "number" && typeof b === "number") return a === b || Math.abs(a - b) <= Math.abs(a) * 1e-15;
  return (a ?? null) === (b ?? null) || ((a === "" || a === null) && (b === "" || b === null));
};

/** 값 → { t, v } (t: 셀 형식, v: <v> 안 글) */
/** 엑셀은 한 칸에 32,767자까지다. 넘는 글이 든 파일은 열지 못하므로(CSV로 연 긴 글 등) 그 길이로 자른다 */
const fitText = (text) => (text.length > 32767 ? text.slice(0, 32767) : text);

const valueChild = (value) => {
  if (value === null || value === undefined) return { t: null, v: null };
  if (value instanceof FormulaError) return { t: "e", v: value.code };
  if (typeof value === "boolean") return { t: "b", v: value ? "1" : "0" };
  if (typeof value === "number") {
    const text = numberText(value);
    return text === null ? { t: "e", v: "#NUM!" } : { t: null, v: text };
  }
  return { t: "s", v: encodeXString(fitText(String(value))) };
};

/** 원래 수식 셀 요소의 계산 값만 바꾼다 */
const setFormulaValue = (cellEl, value, root) => {
  const typed = valueChild(value);
  cellEl.children = cellEl.children.filter((item) => !(typeof item === "object" && item.name !== undefined && localName(item.name) === "v"));
  if (typed.t === "s") cellEl.attrs.t = "str";
  else if (typed.t) cellEl.attrs.t = typed.t;
  else delete cellEl.attrs.t;
  if (typed.v !== null) cellEl.children.push({ name: prefixed(root, "v"), attrs: {}, children: [typed.v] });
};
