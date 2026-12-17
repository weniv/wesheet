// 시트를 글로 읽기 (AI가 읽는 결과와 화면 표시에 함께 쓴다).
// 큰 시트를 통째로 넘기면 AI가 다 읽지 못하므로, 범위와 칸 수를 나눠 읽게 하고 요약(describe)을 따로 준다.
import { cellKey } from "./workbook.js";
import { colToName, rangeToA1, toA1 } from "./formula/refs.js";
import { formatKind, formatValue } from "./numfmt.js";
import { FormulaError } from "./formula/evaluate.js";
import { kids, relKind } from "./parts.js";
import { describeFilters } from "./filter.js";

/** 조건부 서식 규칙 수 */
const conditionalRuleCount = (sheet) => (sheet.xml?.root ? kids(sheet.xml.root, "conditionalFormatting").reduce((sum, block) => sum + kids(block, "cfRule").length, 0) : 0);

/** 칸에 보일 글과 색 */
export const displayOf = (wb, sheet, row, col) => {
  const cell = sheet.cells.get(cellKey(row, col));
  if (!cell) return { text: "", color: null, kind: "empty", value: null };
  const value = sheet.value(row, col);
  const look = wb.styles.look(cell.s);
  const { text, color, fillAt } = formatValue(value, look.numFmt, { date1904: wb.date1904 });
  const kind = value === null || value === "" ? "empty" : value instanceof FormulaError ? "error" : typeof value;
  return { text, color, fillAt, kind, value, look, cell };
};

/**
 * AI에게 돌려주는 결과 글의 상한 (글자 수). Claude Code는 기본 25,000토큰을 넘는 도구 결과를 통째로 버리므로
 * 그보다 넉넉히 작게 잡는다 (wenote 가족 앱 공통 약속: docs/claude-code-연결.md 점검표 6).
 */
export const READ_LIMIT = 24000;
/** 범위 읽기에서 표 몸통에 쓰는 글자 수. 나머지는 수식 목록·병합·이어 읽기 안내 몫이다 */
export const TABLE_LIMIT = 16000;
/** 칸 하나에서 보여 줄 글자 수 (칸 하나에 3만 자까지 들어갈 수 있다) */
const CELL_LIMIT = 1000;

/** 긴 글은 앞부분만 (몇 자인지 함께 알린다) */
export const clip = (text, max) => {
  const value = String(text);
  return value.length > max ? `${value.slice(0, max)}…(${value.length.toLocaleString("en-US")}자 중 앞부분)` : value;
};

const clean = (text) => clip(String(text).replace(/\|/g, "\\|").replace(/\r?\n/g, "⏎"), CELL_LIMIT);

/**
 * 범위를 표로 읽는다. 칸 수(maxCells)나 글자 수(maxChars)가 넘치면 행 경계에서 멈추고 이어 읽을 범위를 알려 준다.
 * @param {"values"|"formulas"|"raw"} show values: 보이는 글(표시 형식 적용), formulas: 수식 칸은 수식 글, raw: 형식 없는 값
 */
export const readRange = (wb, sheet, range, { show = "values", maxCells = 2000, maxChars = TABLE_LIMIT } = {}) => {
  const used = sheet.usedRange();
  if (!used) return { text: `시트 '${sheet.name}'은(는) 비어 있어요.`, range: null };
  const area = {
    top: Math.max(range.top, used.top),
    left: Math.max(range.left, used.left),
    bottom: Math.min(range.bottom, used.bottom),
    right: Math.min(range.right, used.right),
  };
  if (area.top > area.bottom || area.left > area.right) return { text: `${rangeToA1(range)}에는 값이 없어요. 쓰인 범위는 ${rangeToA1(used)}예요.`, range: null };
  const width = area.right - area.left + 1;
  const maxRows = Math.max(1, Math.floor(maxCells / width));
  const lastRow = Math.min(area.bottom, area.top + maxRows - 1);
  const label = show === "formulas" ? "수식" : show === "raw" ? "원래 값" : "값";
  const head = `행 | ${Array.from({ length: width }, (_, i) => colToName(area.left + i)).join(" | ")}`;
  const rows = [];
  let size = head.length;
  // 읽은 마지막 행. 글이 넘쳐 멈추면 그 앞 행이다
  let bottom = area.top - 1;
  let full = false;
  let cutColumn = null;
  const formulas = [];
  for (let row = area.top; row <= lastRow; row += 1) {
    if (sheet.rowHidden(row)) {
      bottom = row;
      continue;
    }
    const cells = [];
    const rowFormulas = [];
    for (let col = area.left; col <= area.right; col += 1) {
      const cell = sheet.cells.get(cellKey(row, col));
      if (!cell) {
        cells.push("");
        continue;
      }
      const shown = displayOf(wb, sheet, row, col);
      if (cell.f !== null) {
        rowFormulas.push(clip(`${toA1(row, col)} =${cell.f} → ${shown.text}`, 200));
        if (show === "formulas") {
          cells.push(clean(`=${cell.f}`));
          continue;
        }
      }
      if (show === "raw") {
        const value = shown.value;
        cells.push(clean(value === null ? "" : value instanceof FormulaError ? value.code : typeof value === "boolean" ? (value ? "TRUE" : "FALSE") : String(value)));
      } else cells.push(clean(shown.text));
    }
    let line = `${row + 1} | ${cells.join(" | ")}`;
    if (size + line.length + 1 > maxChars) {
      full = true;
      if (rows.length) break;
      // 첫 행부터 넘치면(열이 아주 많거나 칸 글이 길면) 들어가는 칸까지만 준다
      let taken = 0;
      line = `${row + 1} |`;
      while (taken < cells.length && size + line.length + cells[taken].length + 4 <= maxChars) line += ` ${cells[taken++]} |`;
      cutColumn = area.left + Math.max(1, taken);
      if (!taken) line += ` ${cells[0].slice(0, Math.max(0, maxChars - size - line.length - 2))}`;
    }
    rows.push(line);
    formulas.push(...rowFormulas);
    size += line.length + 1;
    bottom = row;
    if (full) break;
  }
  const lines = [`시트 '${sheet.name}' ${rangeToA1({ ...area, bottom })} (${label})`, head, ...rows];
  if (show === "values" && formulas.length) {
    lines.push("", `수식 칸 ${formulas.length}개${formulas.length > 30 ? " (앞 30개)" : ""}:`, ...formulas.slice(0, 30));
  }
  const merges = sheet.meta.merges.filter((m) => !(m.bottom < area.top || m.top > bottom || m.right < area.left || m.left > area.right));
  if (merges.length) lines.push("", `병합된 칸: ${merges.slice(0, 20).map(rangeToA1).join(", ")}`);
  if (cutColumn !== null && cutColumn <= area.right) {
    lines.push("", `(글이 길어 ${bottom + 1}행은 ${colToName(cutColumn - 1)}열까지만 읽었어요. 나머지 열은 range: "${rangeToA1({ ...area, left: cutColumn })}"처럼 열을 좁혀 읽어 주세요)`);
  }
  if (bottom < area.bottom) {
    lines.push("", `(${full ? "글이 많아" : "칸이 많아"} ${bottom + 1}행까지만 읽었어요. 이어서 읽으려면 range: "${rangeToA1({ ...area, top: bottom + 1 })}")`);
  }
  return { text: lines.join("\n"), range: { ...area, bottom } };
};

/** 열 하나의 성격 */
const describeColumn = (wb, sheet, col, top, bottom) => {
  let numbers = 0;
  let texts = 0;
  let dates = 0;
  let bools = 0;
  let errors = 0;
  let formulas = 0;
  let blanks = 0;
  let min = Infinity;
  let max = -Infinity;
  let sum = 0;
  let firstFormula = null;
  let dateMin = null;
  let dateMax = null;
  const samples = [];
  for (let row = top; row <= bottom; row += 1) {
    const cell = sheet.cells.get(cellKey(row, col));
    const value = sheet.value(row, col);
    if (cell?.f !== null && cell?.f !== undefined) {
      formulas += 1;
      firstFormula ||= clip(`${toA1(row, col)} =${cell.f}`, 120);
    }
    if (value === null || value === "") {
      blanks += 1;
      continue;
    }
    if (value instanceof FormulaError) errors += 1;
    else if (typeof value === "boolean") bools += 1;
    else if (typeof value === "number") {
      const kind = formatKind(wb.styles.look(cell?.s || 0).numFmt);
      if (kind === "date" || kind === "datetime" || kind === "time") {
        dates += 1;
        const shown = displayOf(wb, sheet, row, col).text;
        if (dateMin === null || value < dateMin.value) dateMin = { value, shown };
        if (dateMax === null || value > dateMax.value) dateMax = { value, shown };
      } else {
        numbers += 1;
        min = Math.min(min, value);
        max = Math.max(max, value);
        sum += value;
      }
    } else texts += 1;
    if (samples.length < 3) samples.push(displayOf(wb, sheet, row, col).text);
  }
  const parts = [];
  if (numbers) parts.push(`숫자 ${numbers}칸 (최소 ${fmt(min)} / 최대 ${fmt(max)} / 합 ${fmt(sum)})`);
  if (dates) parts.push(`날짜 ${dates}칸 (${dateMin.shown} ~ ${dateMax.shown})`);
  if (texts) parts.push(`글자 ${texts}칸`);
  if (bools) parts.push(`참/거짓 ${bools}칸`);
  if (errors) parts.push(`오류 ${errors}칸`);
  if (blanks) parts.push(`빈 칸 ${blanks}`);
  if (formulas) parts.push(`수식 ${formulas}칸 (${firstFormula}${formulas > 1 ? " …" : ""})`);
  return { text: parts.join(", ") || "비어 있음", samples };
};

const fmt = (value) => (Number.isInteger(value) ? value.toLocaleString("en-US") : Number(value.toPrecision(10)).toLocaleString("en-US", { maximumFractionDigits: 6 }));

/** 시트 요약: 쓰인 범위, 머리글, 열마다 자료 종류, 수식 수 */
export const describeSheet = (wb, sheet) => {
  if (!sheet.isWorksheet) return `'${sheet.name}'은(는) 차트 시트라 값이 없어요.`;
  const used = sheet.usedRange();
  const lines = [];
  const formulaCount = [...sheet.cells.values()].filter((cell) => cell.f !== null).length;
  if (!used) return `시트 '${sheet.name}'은(는) 비어 있어요.`;
  const rows = used.bottom - used.top + 1;
  const cols = used.right - used.left + 1;
  lines.push(
    `시트 '${sheet.name}': 쓰인 범위 ${rangeToA1(used)} (${rows}행 × ${cols}열), 수식 ${formulaCount}칸` +
      `${sheet.meta.merges.length ? `, 병합 ${sheet.meta.merges.length}곳` : ""}` +
      `${conditionalRuleCount(sheet) ? `, 조건부 서식 규칙 ${conditionalRuleCount(sheet)}개` : ""}` +
      `${sheet.meta.freeze ? `, 틀 고정 ${sheet.meta.freeze.rows ? `${sheet.meta.freeze.rows}행` : ""}${sheet.meta.freeze.cols ? ` ${sheet.meta.freeze.cols}열` : ""}` : ""}` +
      `${sheet.state !== "visible" ? " (숨긴 시트)" : ""}`
  );
  const filters = describeFilters(wb, sheet);
  if (filters) lines.push(`${filters} (read_range는 숨은 행도 읽어요)`);
  // 사람이 숨긴 행·열 (필터가 없을 때만 행을 센다: 필터로 거른 행은 위에서 알린다)
  const hiddenRows = filters ? [] : [...sheet.meta.rows].filter(([, meta]) => meta.hidden).map(([row]) => row + 1).sort((a, b) => a - b);
  const hiddenCols = sheet.meta.cols.filter((item) => item.hidden).map((item) => (item.min === item.max ? colToName(item.min - 1) : `${colToName(item.min - 1)}:${colToName(item.max - 1)}`));
  if (hiddenRows.length || hiddenCols.length) {
    lines.push(`숨긴 ${[hiddenRows.length ? `행 ${hiddenRows.slice(0, 20).join(", ")}${hiddenRows.length > 20 ? ` 외 ${hiddenRows.length - 20}개` : ""}` : "", hiddenCols.length ? `열 ${hiddenCols.slice(0, 20).join(", ")}` : ""].filter(Boolean).join(", ")} (read_range는 숨은 곳도 읽어요)`);
  }
  // 머리글: 첫 행이 모두 글자이고 아래 행에 숫자·날짜가 있으면 머리글로 본다
  const headerRow = used.top;
  const headerValues = Array.from({ length: cols }, (_, i) => sheet.value(headerRow, used.left + i));
  const allText = headerValues.every((value) => value === null || typeof value === "string") && headerValues.some((value) => typeof value === "string" && value);
  const hasHeader = allText && rows > 1;
  const dataTop = hasHeader ? headerRow + 1 : headerRow;
  lines.push(hasHeader ? `${headerRow + 1}행을 머리글로 봤어요. 열마다:` : "머리글 행이 뚜렷하지 않아요. 열마다:");
  for (let i = 0; i < Math.min(cols, 60); i += 1) {
    const col = used.left + i;
    const header = hasHeader && headerValues[i] ? ` '${clip(headerValues[i], 60)}'` : "";
    const { text } = describeColumn(wb, sheet, col, dataTop, used.bottom);
    lines.push(`- ${colToName(col)}${header}: ${text}`);
  }
  if (cols > 60) lines.push(`- … (열이 많아 앞 60개만 보였어요)`);
  const previewRows = Math.min(used.bottom, used.top + 4);
  lines.push("", readRange(wb, sheet, { ...used, bottom: previewRows }, { maxCells: 200, maxChars: 6000 }).text);
  return lines.join("\n");
};

/** 통합 문서 정보 */
export const workbookInfo = (wb, { name = "", activeSheet = null } = {}) => {
  const lines = [];
  lines.push(`${name ? `파일 '${name}'` : "통합 문서"}${wb.kind === "xlsm" ? " (매크로 포함 — 매크로는 실행하지 않고 그대로 둬요)" : wb.kind === "csv" ? " (CSV — 시트 하나, 값만 저장돼요)" : ""}`);
  lines.push(`시트 ${wb.sheets.length}개:`);
  wb.sheets.forEach((sheet, index) => {
    if (!sheet.isWorksheet) {
      lines.push(`${index + 1}. '${sheet.name}' (${sheet.kind === "chartsheet" ? "차트 시트 — 볼 수만 있어요" : "열 수 없는 시트"})`);
      return;
    }
    const used = sheet.usedRange();
    const formulas = [...sheet.cells.values()].filter((cell) => cell.f !== null).length;
    lines.push(
      `${index + 1}. '${sheet.name}' — ${used ? `${rangeToA1(used)} (${used.bottom - used.top + 1}행 × ${used.right - used.left + 1}열)` : "비어 있음"}` +
        `${formulas ? `, 수식 ${formulas}칸` : ""}${sheet.state !== "visible" ? " (숨김)" : ""}${sheet === activeSheet ? " [지금 보는 시트]" : ""}`
    );
  });
  const names = wb.definedNames.filter((item) => !item.hidden && !item.name.startsWith("_xlnm."));
  if (names.length) lines.push(`정의된 이름: ${names.slice(0, 20).map((item) => `${item.name} = ${clip(item.text, 120)}`).join(", ")}`);
  const extras = [];
  for (const sheet of wb.worksheets) {
    for (const rel of sheet.path ? wb.pkg.rels(sheet.path) : []) {
      const kind = relKind(rel.type);
      if (["table", "drawing", "pivotTable", "comments"].includes(kind)) extras.push(kind);
    }
  }
  const count = (kind) => extras.filter((item) => item === kind).length;
  const parts = [];
  if (count("table")) parts.push(`표(Table) ${count("table")}개`);
  if (count("drawing")) parts.push(`그림·차트가 있는 시트 ${count("drawing")}개`);
  if (count("pivotTable")) parts.push(`피벗 표 ${count("pivotTable")}개`);
  if (count("comments")) parts.push("메모");
  if (parts.length) lines.push(`그 밖에: ${parts.join(", ")} (그대로 지켜요. 이 앱에서는 보이지 않을 수 있어요)`);
  if (wb.calcIssues.length) lines.push(`이 앱이 계산하지 못하는 함수: ${wb.calcIssues.join(", ")} (파일에 저장된 값을 보여 주고, 엑셀이 열 때 다시 계산해요)`);
  return lines.join("\n");
};

/**
 * 글 찾기. 보이는 글과(in_formulas면) 수식 글에서 찾는다.
 * @returns {Array<{ sheet, row, col, text, formula }>}
 */
export const findCells = (wb, query, { sheet = null, matchCase = false, wholeCell = false, inFormulas = true, limit = 100 } = {}) => {
  const needle = matchCase ? String(query) : String(query).toLowerCase();
  if (!needle) return [];
  const found = [];
  for (const target of sheet ? [sheet] : wb.worksheets) {
    const cells = [...target.cells.values()].sort((a, b) => a.row - b.row || a.col - b.col);
    for (const cell of cells) {
      const shown = displayOf(wb, target, cell.row, cell.col).text;
      const hay = matchCase ? shown : shown.toLowerCase();
      const formula = cell.f !== null ? `=${cell.f}` : "";
      const formulaHay = matchCase ? formula : formula.toLowerCase();
      const hit = wholeCell ? hay === needle || (inFormulas && formulaHay === needle) : hay.includes(needle) || (inFormulas && formulaHay.includes(needle));
      if (!hit) continue;
      found.push({ sheet: target, row: cell.row, col: cell.col, text: shown, formula });
      if (found.length >= limit) return found;
    }
  }
  return found;
};
