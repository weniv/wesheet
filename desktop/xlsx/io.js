// 파일 열기·저장 (xlsx·xlsm·csv). 화면과 MCP 서버가 같이 쓴다.
import { Workbook, XlsxError, cellKey } from "./workbook.js";
import { createBlankWorkbook } from "./blank.js";
import { cp949Unencodable, csvCellValue, decodeCsvBytes, detectDelimiter, detectLineEnding, encodeCsvAs, parseCsv, rawCsvField, serializeCsv, serializeCsvField } from "./csv.js";
import { formatKind, formatValue } from "./numfmt.js";
import { FormulaError } from "./formula/evaluate.js";
import { recalculate } from "./calc.js";
import { Package, relKind, relsPathOf } from "./parts.js";

export const SHEET_EXTENSIONS = ["xlsx", "xlsm", "csv", "tsv"];
export const isSheetPath = (filePath) => /\.(xlsx|xlsm|csv|tsv)$/i.test(filePath || "");
export const isCsvPath = (filePath) => /\.(csv|tsv)$/i.test(filePath || "");
export const isOldXlsPath = (filePath) => /\.(xls|xlsb)$/i.test(filePath || "");

const baseName = (fileName) => String(fileName || "").split(/[\\/]/).pop().replace(/\.[^.]+$/, "");

/** 시트 이름으로 쓸 수 있게 다듬는다 */
const sheetNameFrom = (fileName) => baseName(fileName).replace(/[\\/?*[\]:]/g, " ").replace(/^'+|'+$/g, "").trim().slice(0, 31) || "Sheet1";

/**
 * 바이트를 통합 문서로 연다. CSV는 시트 하나짜리 통합 문서가 된다 (값만, 날짜처럼 보이는 글은 글자 그대로).
 * @returns {Workbook}
 */
export const openWorkbook = (bytes, fileName = "") => {
  if (/\.(xls|xlsb)$/i.test(fileName)) {
    throw new XlsxError(`${/\.xlsb$/i.test(fileName) ? "바이너리 통합 문서(.xlsb)" : "옛 엑셀 형식(.xls)"}는 열 수 없어요. 엑셀에서 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 바꾼 뒤 열어 주세요.`, "OLD_XLS");
  }
  if (isCsvPath(fileName)) {
    const { text, encoding } = decodeCsvBytes(bytes);
    const delimiter = /\.tsv$/i.test(fileName) ? "\t" : detectDelimiter(text);
    const rows = parseCsv(text, { delimiter, quoted: true });
    const wb = createBlankWorkbook({ sheetName: sheetNameFrom(fileName) });
    const sheet = wb.worksheets[0];
    rows.forEach((row, r) => {
      const quoted = row.quoted;
      row.forEach((item, c) => {
        const { value, kind } = csvCellValue(item);
        if (kind === "empty") {
          // 따옴표만 있는 빈 칸("")도 원래 모양대로 쓰려고 값 없는 칸으로 둔다
          if (quoted?.has(c)) sheet.cells.set(cellKey(r, c), { row: r, col: c, s: 0, v: null, f: null, fk: null, el: null, changed: true, src: '""' });
          return;
        }
        const cell = { row: r, col: c, s: 0, v: value, f: null, fk: null, el: null, changed: true };
        // 값을 다시 쓰면 원래 글과 달라지는 칸(1,234·4.0·앞뒤 공백·따옴표·'-')은 원래 글을 들고 있다가, 값을 고치지 않았으면 그대로 쓴다
        const raw = quoted?.has(c) ? `"${item.replace(/"/g, '""')}"` : item;
        if (serializeCsvField(value, { delimiter }) !== raw) cell.src = raw;
        sheet.cells.set(cellKey(r, c), cell);
      });
    });
    sheet.dirty = true;
    wb.kind = "csv";
    // 줄마다의 칸 수를 기억한다 (칸 수가 다른 줄·빈 칸만 있는 줄을 그대로 쓰려고. 행·열을 넣고 지우면 잊는다: structure.js)
    wb.csv = { encoding, delimiter, widths: rows.map((row) => row.length), ...detectLineEnding(text) };
    recalculate(wb);
    return wb;
  }
  const wb = Workbook.load(bytes);
  recalculate(wb);
  wb.markBaseline();
  return wb;
};

/** CSV에 쓸 값: 날짜·시각 형식은 보이는 글로, 나머지는 원래 값 (천 단위 쉼표 같은 표시는 넣지 않는다) */
const csvValue = (wb, sheet, row, col) => {
  const value = sheet.value(row, col);
  if (value === null || value === undefined) return null;
  if (value instanceof FormulaError) return value.code;
  if (typeof value === "number") {
    const cell = sheet.cells.get(cellKey(row, col));
    const code = wb.styles.look(cell?.s || 0).numFmt;
    const kind = formatKind(code);
    if (kind === "date" || kind === "time" || kind === "datetime" || kind === "text") return formatValue(value, code, { date1904: wb.date1904 }).text;
  }
  return value;
};

/** 열 때 읽은 글을 그대로 써도 되는 칸인가 (값을 고치지 않았으면 원래 글을 지킨다) */
const keepsSource = (cell, delimiter) => {
  if (cell.src === undefined || cell.f !== null) return false;
  const quoted = cell.src.length > 1 && cell.src.startsWith('"') && cell.src.endsWith('"');
  const text = quoted ? cell.src.slice(1, -1).replace(/""/g, '"') : cell.src;
  if (!quoted && (text.includes(delimiter) || /["\r\n]/.test(text))) return false;
  const { value } = csvCellValue(text);
  return value === cell.v;
};

/** CSV로 쓸 글 (보이는 첫 시트 또는 sheet) */
const csvText = (wb, { sheet = null, delimiter = null } = {}) => {
  const target = sheet || wb.worksheets.find((item) => item.state === "visible") || wb.worksheets[0];
  const sep = delimiter || wb.csv?.delimiter || ",";
  // 원래 글을 지키는 것은 같은 구분자로 다시 쓸 때만이다
  const sameDelimiter = sep === (wb.csv?.delimiter || ",");
  const used = target.usedRange();
  const widths = wb.kind === "csv" && target === wb.worksheets[0] ? wb.csv?.widths : null;
  const bottom = Math.max(used ? used.bottom : -1, widths ? widths.length - 1 : -1);
  const right = used ? used.right : -1;
  const rows = [];
  {
    for (let row = 0; row <= bottom; row += 1) {
      const line = [];
      for (let col = 0; col <= right; col += 1) {
        const cell = target.cells.get(cellKey(row, col));
        if (cell && sameDelimiter && keepsSource(cell, sep)) line.push(rawCsvField(cell.src));
        else line.push(csvValue(wb, target, row, col));
      }
      if (widths && row < widths.length) {
        let last = line.length - 1;
        while (last >= 0 && (line[last] === null || line[last] === "")) last -= 1;
        line.length = Math.max(last + 1, widths[row]);
        for (let i = 0; i < line.length; i += 1) if (line[i] === undefined) line[i] = null;
      }
      rows.push(line);
    }
  }
  const { lineEnding = "\r\n", finalNewline = true, trailer = null } = wb.csv || {};
  return serializeCsv(rows, { delimiter: sep, guardFormulas: true, lineEnding, finalNewline, trailer });
};

/** CSV를 쓸 인코딩: CSV로 연 파일은 그 인코딩 그대로, 아니면 UTF-8 BOM */
const csvEncoding = (wb) => wb.csv?.encoding || "utf-8-bom";

/**
 * 저장할 바이트.
 * @param {"xlsx"|"csv"} format csv면 보이는 첫 시트의 값만 (CSV로 연 파일은 원래 인코딩·줄 끝·고치지 않은 칸의 글을 지키고,
 *   새로 쓴 글자 앞 = + - @ 는 ' 를 붙여 수식으로 읽히지 않게. 그 밖에는 UTF-8 BOM)
 */
export const saveWorkbook = (wb, format = wb.kind === "csv" ? "csv" : wb.kind === "xlsm" ? "xlsm" : "xlsx", { sheet = null, delimiter = null } = {}) => {
  if (format !== "csv") return matchKind(wb.toBytes(), wb, format);
  return encodeCsvAs(csvText(wb, { sheet, delimiter }), csvEncoding(wb)).bytes;
};

const MAIN_TYPE = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
  xlsm: "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
};

/** 매크로(VBA)가 든 통합 문서인가 */
export const hasMacros = (wb) => wb.pkg.rels(wb.path).some((rel) => relKind(rel.type) === "vbaProject");

/** 묻지 않고 저장하는 길(AI 저장)에서 매크로를 잃게 되면 거절하는 쉬운 말 (아니면 빈 글) */
export const macroLossNotice = (wb, format) =>
  format === "xlsx" && hasMacros(wb) ? "이 파일에는 매크로(VBA)가 들어 있어서 xlsx로 저장하면 매크로가 사라져요. 아무것도 저장하지 않았어요. xlsm 이름으로 저장해 주세요." : "";

/**
 * 저장할 확장자(xlsx·xlsm)에 본문 형식을 맞춘다. 엑셀은 확장자와 본문 형식이 어긋난 파일을 열지 않는다.
 * xlsx로 저장하면 매크로(vbaProject)는 버린다. 이미 맞으면 바이트를 그대로 돌려준다.
 */
const matchKind = (bytes, wb, format) => {
  if (format !== "xlsx" && format !== "xlsm") return bytes;
  const macro = /macroEnabled/i.test(wb.pkg.contentType(wb.path) || "");
  const needsStrip = format === "xlsx" && hasMacros(wb);
  if (format === "xlsm" ? macro : !macro && !needsStrip) return bytes;
  // 템플릿(xltx)은 건드리지 않는다
  if (/template/i.test(wb.pkg.contentType(wb.path) || "")) return bytes;
  const pkg = Package.load(bytes);
  pkg.setContentType(wb.path, MAIN_TYPE[format]);
  if (format === "xlsx") {
    for (const rel of pkg.rels(wb.path)) {
      const kind = relKind(rel.type);
      if (kind !== "vbaProject" && kind !== "vbaProjectSignature") continue;
      pkg.removeRel(wb.path, rel.id);
      if (rel.path) {
        pkg.remove(rel.path);
        pkg.removeContentType(rel.path);
        // 매크로 부품이 거느린 관계 파일(서명 등)도 함께
        pkg.remove(relsPathOf(rel.path));
      }
    }
  }
  return pkg.toBytes();
};

/** CSV로 저장하면 사라지는 것들 (저장 전에 알린다) */
export const csvLosses = (wb) => {
  const losses = [];
  if (wb.worksheets.length > 1) losses.push(`시트 ${wb.worksheets.length}개 중 첫 시트만`);
  if (wb.worksheets.some((sheet) => [...sheet.cells.values()].some((cell) => cell.f !== null))) losses.push("수식(계산 결과만 남아요)");
  if (wb.worksheets.some((sheet) => [...sheet.cells.values()].some((cell) => cell.s))) losses.push("글꼴·색·테두리 같은 모양");
  if (wb.worksheets.some((sheet) => sheet.meta.merges.length)) losses.push("병합");
  if (wb.worksheets.some((sheet) => sheet.path && wb.pkg.rels(sheet.path).some((rel) => relKind(rel.type) === "drawing" && rel.path && wb.pkg.has(rel.path)))) losses.push("그림·차트");
  if (csvEncoding(wb) === "euc-kr") {
    const ch = cp949Unencodable(csvText(wb));
    if (ch) losses.push(`원래 인코딩(CP949)으로 쓸 수 없는 글자(${ch})가 있어 UTF-8로 저장해요`);
  }
  return losses;
};
