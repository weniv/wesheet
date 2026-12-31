// AI 명령 목록. 이름 → (통합 문서, 인자, 맥락) → { text, changed }
// MCP 서버(파일에 실행)와 앱 화면(열린 통합 문서에 바로 실행)이 같은 목록을 쓴다. 그래서 어디서 실행해도 결과 글이 같다.
// 바깥(AI)에는 A1 주소와 1부터 세는 행 번호를 쓰고, 안에서는 0부터 센다.
import { OpError, addSheet, clearRange, deleteSheet, fillFormula, formatRange, mergeRange, renameSheet, setColsHidden, setColumnWidth, setFreeze, setRowHeight, setRowsHidden, sortRange, unmergeRange, writeFormulas, writeValues, NUMBER_FORMATS } from "./ops.js";
import { shiftCells } from "./structure.js";
import { clearFilters, deleteVisibleRows, describeFilters, filterHosts, reapplyFilters, removeAutoFilter, setAutoFilter, setColumnFilter } from "./filter.js";
import { clip, describeSheet, displayOf, findCells, readRange, workbookInfo } from "./read.js";
import { recalculate } from "./calc.js";
import { colToName, nameToCol, parseA1, parseRangeA1, parseSheetRef, rangeToA1, toA1 } from "./formula/refs.js";
import { MAX_COLS, MAX_ROWS } from "./workbook.js";
import { CHART_TYPES, addChart, addPicture, anchorRect, arrangeObject, cellPointAt, chartDataRange, decodeBase64, deleteObject, describeObjects, findObject, setObjectRect, sheetObjects, updateChart } from "./objects.js";

export { OpError };

// ── 인자 풀기 ─────────────────────────────────────────────────────────

/** 시트 고르기: 이름(대소문자 무관) 또는 1부터 순번. 없으면 지금 보는 시트 */
const pickSheet = (wb, value, context = {}) => {
  if (value === undefined || value === null || value === "") {
    const active = context.activeSheet || wb.sheets[wb.activeSheetIndex];
    if (!active?.isWorksheet) throw new OpError("시트를 정해 주세요 (sheet).");
    return active;
  }
  // 글자는 먼저 이름으로 찾는다 ("2026"이라는 이름의 시트). 이름이 없을 때만 숫자 글자를 순번으로 읽는다
  const sheet = typeof value === "number" ? wb.sheets[value - 1] : wb.sheet(String(value)) || (/^\d+$/.test(String(value)) ? wb.sheets[Number(value) - 1] : undefined);
  if (!sheet) throw new OpError(`'${value}' 시트가 없어요. 시트: ${wb.sheets.map((item) => `'${item.name}'`).join(", ")}`);
  if (!sheet.isWorksheet) throw new OpError(`'${sheet.name}'은(는) 차트 시트라 고칠 수 없어요.`);
  return sheet;
};

/** "Sheet1!A1:B2"처럼 시트가 붙은 범위도 받는다 */
const pickRange = (wb, args, context, key = "range", { required = true } = {}) => {
  const text = args[key];
  if (text === undefined || text === null || text === "") {
    if (!required) return { sheet: pickSheet(wb, args.sheet, context), range: null };
    throw new OpError(`${key}에 "A1:C10" 같은 범위를 주세요.`);
  }
  const parsed = parseSheetRef(String(text));
  if (!parsed) throw new OpError(`범위를 읽을 수 없어요: ${text} ("A1:C10", "B2", "A:C", "2:5" 꼴)`);
  const sheet = pickSheet(wb, parsed.sheet ?? args.sheet, context);
  return { sheet, range: parsed.range };
};

/** 쉼표로 이은 범위를 나눈다 (시트 이름의 따옴표 안 쉼표는 그대로) */
const splitAreas = (text) => String(text).match(/(?:'(?:[^']|'')*'|[^,'])+/g)?.map((part) => part.trim()).filter(Boolean) || [];

/**
 * 차트 데이터 범위. 엑셀에서 Ctrl로 고른 것처럼 떨어진 범위("A1:A6,D1:D6")도 받는다.
 * 행이 같으면 고른 열만, 열이 같으면 고른 행만 쓴다 (range.cols·range.rows에 고른 것을 담는다).
 */
const pickChartRange = (wb, args, context) => {
  const parts = splitAreas(args.data_range);
  if (parts.length < 2) return pickRange(wb, args, context, "data_range");
  const picked = parts.map((part) => pickRange(wb, { ...args, data_range: part }, context, "data_range"));
  // 뒤 범위에 시트를 안 적었으면 첫 범위의 시트로 본다 ("자료!A1:A6,D1:D6")
  const { sheet } = picked[0];
  if (picked.some((item, i) => item.sheet !== sheet && parts[i].includes("!"))) throw new OpError("data_range의 떨어진 범위는 모두 같은 시트여야 해요.");
  const areas = picked.map((item) => item.range);
  const box = {
    top: Math.min(...areas.map((area) => area.top)),
    left: Math.min(...areas.map((area) => area.left)),
    bottom: Math.max(...areas.map((area) => area.bottom)),
    right: Math.max(...areas.map((area) => area.right)),
  };
  const spread = (from, to) => areas.flatMap((area) => Array.from({ length: area[to] - area[from] + 1 }, (_, i) => area[from] + i));
  if (areas.every((area) => area.top === box.top && area.bottom === box.bottom)) return { sheet, range: { ...box, cols: new Set(spread("left", "right")) } };
  if (areas.every((area) => area.left === box.left && area.right === box.right)) return { sheet, range: { ...box, rows: new Set(spread("top", "bottom")) } };
  throw new OpError(`떨어진 범위는 시작 행과 끝 행이 같아야 해요 (예: "A1:A6,D1:D6"). 받은 값: ${args.data_range}`);
};

const pickCell = (text, key = "cell") => {
  const cell = parseA1(String(text ?? "").replace(/^.*!/, ""));
  if (!cell) throw new OpError(`${key}에 "B2" 같은 칸 주소를 주세요 (받은 값: ${text}).`);
  return cell;
};

const pickRow = (value, key) => {
  const row = Number(value);
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) throw new OpError(`${key}에 1부터 시작하는 행 번호를 주세요.`);
  return row - 1;
};

const pickCol = (value, key) => {
  const text = String(value ?? "").trim();
  const col = /^\d+$/.test(text) ? Number(text) - 1 : nameToCol(text.replace(/\$/g, ""));
  if (!(col >= 0 && col < MAX_COLS)) throw new OpError(`${key}에 "C" 같은 열 이름을 주세요.`);
  return col;
};

const pickCount = (value, max = 10000) => {
  const count = value === undefined ? 1 : Number(value);
  if (!Number.isInteger(count) || count < 1 || count > max) throw new OpError(`count는 1~${max} 사이 정수예요.`);
  return count;
};

const shortList = (items, max = 10) => `${items.slice(0, max).join(", ")}${items.length > max ? ` 외 ${items.length - max}곳` : ""}`;

/** 고친 범위의 결과 일부를 보여 준다 (AI가 계산 결과를 확인할 수 있게) */
const preview = (wb, sheet, range, max = 6) => {
  const items = [];
  for (let row = range.top; row <= range.bottom && items.length < max; row += 1) {
    for (let col = range.left; col <= range.right && items.length < max; col += 1) {
      const shown = displayOf(wb, sheet, row, col);
      if (shown.cell?.f !== null && shown.cell?.f !== undefined) items.push(`${toA1(row, col)}=${shown.text}`);
    }
  }
  return items.length ? ` 계산 결과: ${items.join(", ")}${(range.bottom - range.top + 1) * (range.right - range.left + 1) > max ? " …" : ""}` : "";
};

const errorsIn = (wb, sheet, range) => {
  const found = [];
  for (let row = range.top; row <= range.bottom; row += 1) {
    for (let col = range.left; col <= range.right; col += 1) {
      const shown = displayOf(wb, sheet, row, col);
      if (shown.kind === "error") found.push(`${toA1(row, col)} ${shown.text}`);
      if (found.length >= 10) return found;
    }
  }
  return found;
};

// ── 읽기 명령 ─────────────────────────────────────────────────────────

export const READ_COMMANDS = {
  workbook_info: (wb, _args, context) => ({ text: workbookInfo(wb, { name: context.name, activeSheet: context.activeSheet }) }),
  describe_sheet: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    // 그림·차트가 있으면 목록을 함께 (edit_object·insert_chart의 chart에 번호나 이름을 준다)
    const objects = sheetObjects(wb, sheet).length ? `\n\n${describeObjects(wb, sheet)}` : "";
    return { text: describeSheet(wb, sheet) + objects };
  },
  read_range: (wb, args, context) => {
    const { sheet, range } = pickRange(wb, args, context, "range", { required: false });
    const target = range || sheet.usedRange() || { top: 0, left: 0, bottom: 0, right: 0 };
    const maxCells = Math.max(50, Math.min(5000, Number(args.max_cells) || 2000));
    return { text: readRange(wb, sheet, target, { show: args.show || "values", maxCells }).text };
  },
  find_cells: (wb, args, context) => {
    if (!args.query) throw new OpError("query에 찾을 글을 주세요.");
    const sheet = args.sheet ? pickSheet(wb, args.sheet, context) : null;
    const found = findCells(wb, args.query, { sheet, matchCase: !!args.match_case, wholeCell: !!args.whole_cell, inFormulas: args.in_formulas !== false, limit: Number(args.limit) || 100 });
    if (!found.length) return { text: `'${args.query}'을(를) 찾지 못했어요.` };
    return {
      text: found.map((item) => `${item.sheet.name}!${toA1(item.row, item.col)}: ${clip(item.text, 200)}${item.formula ? ` (${clip(item.formula, 200)})` : ""}`).join("\n") + (found.length >= (Number(args.limit) || 100) ? "\n(더 있을 수 있어요)" : ""),
    };
  },
};

// ── 개체(차트·그림) 인자 ──────────────────────────────────────────────

const LEGENDS = ["bottom", "right", "top", "left", "none"];
const chartOptions = (args) => {
  const out = {};
  if (args.type !== undefined) out.type = args.type;
  if (args.grouping !== undefined) {
    if (!["clustered", "stacked", "percent"].includes(args.grouping)) throw new OpError("grouping은 clustered(묶은), stacked(누적), percent(100% 누적) 가운데 하나예요.");
    out.grouping = args.grouping;
  }
  if (args.title !== undefined) out.title = args.title;
  if (args.legend !== undefined) {
    if (!LEGENDS.includes(args.legend)) throw new OpError(`legend는 ${LEGENDS.join(", ")} 가운데 하나예요.`);
    out.legend = args.legend;
  }
  if (args.data_labels !== undefined) out.labels = !!args.data_labels;
  if (args.x_title !== undefined) out.xTitle = args.x_title;
  if (args.y_title !== undefined) out.yTitle = args.y_title;
  if (args.series_in !== undefined) {
    if (!["auto", "columns", "rows"].includes(args.series_in)) throw new OpError("series_in은 auto, columns(열마다 계열), rows(행마다 계열) 가운데 하나예요.");
    out.by = args.series_in;
  }
  return out;
};

/** 개체 자리를 칸 범위로 (깜빡일 곳) */
const objectRange = (sheet, item, rect) => {
  const corner = item.anchor === "absolute" ? cellPointAt(sheet, rect.x, rect.y) : item.from;
  const end = cellPointAt(sheet, rect.x + rect.width, rect.y + rect.height);
  return { top: corner.row, left: corner.col, bottom: Math.max(corner.row, end.row), right: Math.max(corner.col, end.col) };
};

// ── 고치기 명령 ───────────────────────────────────────────────────────

const FORMAT_KEYS = {
  bold: "bold",
  italic: "italic",
  underline: "underline",
  strike: "strike",
  font_size: "size",
  font_color: "color",
  font: "font",
  fill_color: "fill",
  number_format: "numFmt",
  align: "horizontal",
  valign: "vertical",
  wrap: "wrap",
  indent: "indent",
};

const COLOR = /^#?[0-9a-f]{6}$/i;

export const EDIT_COMMANDS = {
  write_values: (wb, args, context) => {
    const start = args.range ? pickRange(wb, args, context) : { sheet: pickSheet(wb, args.sheet, context), range: null };
    const at = start.range ? { row: start.range.top, col: start.range.left } : pickCell(args.start ?? args.cell, "start");
    const sheet = args.range ? start.sheet : pickSheet(wb, String(args.start || "").includes("!") ? parseSheetRef(args.start)?.sheet : args.sheet, context);
    const values = Array.isArray(args.values) && !Array.isArray(args.values[0]) ? [args.values] : args.values;
    const result = writeValues(wb, sheet, at.row, at.col, values, { overwriteFormulas: !!args.overwrite_formulas });
    const width = Math.max(...values.map((row) => row.length));
    const range = { top: at.row, left: at.col, bottom: at.row + values.length - 1, right: at.col + width - 1 };
    const notes = [];
    if (result.numberLikeTexts.length) notes.push(`숫자처럼 보이는 글자 ${result.numberLikeTexts.length}칸(${shortList(result.numberLikeTexts, 6)})은 글자로 넣었어요. 계산에 쓸 숫자라면 따옴표 없는 숫자로 다시 주세요.`);
    if (result.formulaOverwritten.length) notes.push(`수식 칸 ${result.formulaOverwritten.length}개를 값으로 덮어썼어요.`);
    return {
      text: `'${sheet.name}' ${rangeToA1(range)}에 ${result.count}칸을 넣었어요 (숫자 ${result.numbers}, 글자 ${result.texts}${result.cleared ? `, 비움 ${result.cleared}` : ""}).${notes.length ? ` ${notes.join(" ")}` : ""}`,
      changed: [{ sheet, range }],
    };
  },

  write_formulas: (wb, args, context) => {
    if (args.range && args.formula !== undefined) {
      const { sheet, range } = pickRange(wb, args, context);
      const result = fillFormula(wb, sheet, range, args.formula);
      recalculate(wb);
      const errors = errorsIn(wb, sheet, range);
      return {
        text:
          `'${sheet.name}' ${rangeToA1(range)}에 수식 ${result.count}개를 채웠어요 (왼쪽 위 칸 기준으로 상대 참조를 옮김).` +
          preview(wb, sheet, range) +
          (result.missing.length ? ` 이 앱이 계산하지 못하는 함수(${result.missing.join(", ")})가 있어 #NAME?으로 보여요. 엑셀에서 열면 계산돼요.` : "") +
          (errors.length ? ` 오류가 난 칸: ${errors.join(", ")}` : ""),
        changed: [{ sheet, range }],
      };
    }
    if (!Array.isArray(args.cells) || !args.cells.length) throw new OpError('cells에 [{ "cell": "E2", "formula": "=SUM(B2:D2)" }]를 주거나, range와 formula를 함께 주세요.');
    const sheet = pickSheet(wb, args.sheet, context);
    const items = args.cells.map((item) => ({ ...pickCell(item.cell), formula: item.formula }));
    const result = writeFormulas(wb, sheet, items);
    recalculate(wb);
    const shown = items.slice(0, 8).map((item) => `${toA1(item.row, item.col)}=${displayOf(wb, sheet, item.row, item.col).text}`);
    const errors = items.map((item) => displayOf(wb, sheet, item.row, item.col)).filter((item) => item.kind === "error");
    return {
      text:
        `'${sheet.name}'에 수식 ${result.count}개를 넣었어요. 계산 결과: ${shown.join(", ")}${items.length > 8 ? " …" : ""}` +
        (result.missing.length ? ` (이 앱이 계산하지 못하는 함수: ${result.missing.join(", ")} — 엑셀에서 열면 계산돼요)` : "") +
        (errors.length ? ` 오류가 난 칸이 ${errors.length}개 있어요. 수식을 확인해 주세요.` : ""),
      changed: items.map((item) => ({ sheet, range: { top: item.row, left: item.col, bottom: item.row, right: item.col } })),
    };
  },

  clear_range: (wb, args, context) => {
    const { sheet, range } = pickRange(wb, args, context);
    const what = ["values", "formats", "all"].includes(args.what) ? args.what : "values";
    const result = clearRange(wb, sheet, range, what);
    return { text: `'${sheet.name}' ${rangeToA1(range)}의 ${what === "values" ? "값" : what === "formats" ? "모양" : "값과 모양"}을 지웠어요 (${result.count}칸).`, changed: [{ sheet, range }] };
  },

  insert_rows: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const at = pickRow(args.before_row, "before_row");
    const count = pickCount(args.count);
    const result = shiftCells(wb, sheet, { axis: "row", at, count });
    let note = "";
    if (Array.isArray(args.values) && args.values.length) {
      const values = args.values.slice(0, count);
      writeValues(wb, sheet, at, 0, values.map((row) => (Array.isArray(row) ? row : [row])));
      note = ` 새 행에 값 ${values.length}줄을 넣었어요.`;
    }
    return {
      text: `'${sheet.name}' ${at + 1}행 위에 행 ${count}개를 넣었어요 (아래 행은 ${count}칸씩 내려가고, 수식 ${result.formulas}개의 참조를 맞췄어요).${note}${result.warnings.length ? ` ${result.warnings.join(" ")}` : ""}`,
      changed: [{ sheet, range: { top: at, left: 0, bottom: at + count - 1, right: Math.max(0, sheet.usedRange()?.right ?? 0) } }],
    };
  },

  delete_rows: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const from = pickRow(args.from, "from");
    const to = args.to !== undefined ? pickRow(args.to, "to") : from;
    if (to < from) throw new OpError("to가 from보다 작아요.");
    // 자동 필터로 거른 행은 지우지 않는다 (엑셀과 같다)
    const result = deleteVisibleRows(wb, sheet, from, to, shiftCells);
    return { text: `'${sheet.name}' ${from + 1}~${to + 1}행 가운데 ${result.count}개를 지웠어요${result.skipped ? ` (자동 필터로 숨은 ${result.skipped}행은 남겼어요)` : ""}. 아래 행이 올라왔고, 수식 ${result.formulas}개의 참조를 맞췄어요 (지운 칸을 가리키던 수식은 #REF!).${result.warnings.length ? ` ${result.warnings.join(" ")}` : ""}` };
  },

  insert_columns: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const at = pickCol(args.before_column, "before_column");
    const count = pickCount(args.count, 1000);
    const result = shiftCells(wb, sheet, { axis: "col", at, count });
    return {
      text: `'${sheet.name}' ${colToName(at)}열 앞에 열 ${count}개를 넣었어요 (수식 ${result.formulas}개의 참조를 맞췄어요).${result.warnings.length ? ` ${result.warnings.join(" ")}` : ""}`,
      changed: [{ sheet, range: { top: 0, left: at, bottom: Math.max(0, sheet.usedRange()?.bottom ?? 0), right: at + count - 1 } }],
    };
  },

  delete_columns: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const from = pickCol(args.from, "from");
    const to = args.to !== undefined ? pickCol(args.to, "to") : from;
    if (to < from) throw new OpError("to가 from보다 앞이에요.");
    const result = shiftCells(wb, sheet, { axis: "col", at: from, count: -(to - from + 1) });
    return { text: `'${sheet.name}' ${colToName(from)}~${colToName(to)}열(${to - from + 1}개)을 지웠어요. 수식 ${result.formulas}개의 참조를 맞췄어요 (지운 칸을 가리키던 수식은 #REF!).${result.warnings.length ? ` ${result.warnings.join(" ")}` : ""}` };
  },

  sort_range: (wb, args, context) => {
    const { sheet, range } = pickRange(wb, args, context);
    const by = Array.isArray(args.by) && args.by.length ? args.by : null;
    if (!by) throw new OpError('by에 [{ "column": "C", "order": "desc" }]처럼 정렬 기준을 주세요.');
    const keys = by.map((item) => {
      const col = pickCol(item.column, "by.column");
      if (col < range.left || col > range.right) throw new OpError(`정렬 기준 ${colToName(col)}열이 범위 ${rangeToA1(range)} 밖이에요.`);
      return { col, desc: item.order === "desc" };
    });
    const result = sortRange(wb, sheet, range, keys, { header: !!args.has_header });
    // 걸러져 있었으면 행이 옮겨졌으니 다시 거른다 (숨김이 엉뚱한 행에 남지 않게)
    reapplyFilters(wb, sheet);
    return {
      text:
        `'${sheet.name}' ${rangeToA1(range)}의 ${result.count}행을 ${by.map((item) => `${String(item.column).toUpperCase()}열 ${item.order === "desc" ? "내림차순" : "오름차순"}`).join(", ")}으로 정렬했어요${args.has_header ? " (첫 행은 머리글로 두고)" : ""}.` +
        // read_range는 숨은 행도 읽으므로 섞여 보일 수 있다. 다시 정렬하지 않게 알린다
        (result.skipped ? ` 숨은 행 ${result.skipped}개(필터로 거른 행 포함)는 제자리에 두고 보이는 행끼리 정렬했어요(엑셀과 같다). read_range로 읽으면 숨은 행이 사이에 섞여 보여요.` : ""),
      changed: [{ sheet, range }],
    };
  },

  format_range: (wb, args, context) => {
    const { sheet, range } = pickRange(wb, args, context);
    const change = {};
    for (const [key, target] of Object.entries(FORMAT_KEYS)) if (args[key] !== undefined) change[target] = args[key];
    for (const key of ["color", "fill"]) {
      if (change[key] === undefined || change[key] === null || change[key] === "none" || change[key] === "") {
        if (change[key] !== undefined) change[key] = null;
        continue;
      }
      if (!COLOR.test(change[key])) throw new OpError(`색은 "#C00000" 같은 16진수로 주세요 (받은 값: ${change[key]}).`);
      change[key] = `#${String(change[key]).replace(/^#/, "").toUpperCase()}`;
    }
    if (change.numFmt !== undefined) change.numFmt = NUMBER_FORMATS[change.numFmt] || String(change.numFmt);
    if (args.border) change.border = args.border;
    if (args.border_color) change.borderColor = `#${String(args.border_color).replace(/^#/, "")}`;
    if (!Object.keys(change).length) throw new OpError("바꿀 모양을 하나 이상 주세요 (bold, fill_color, number_format, align, border …).");
    const result = formatRange(wb, sheet, range, change);
    return { text: `'${sheet.name}' ${rangeToA1(range)}의 모양을 바꿨어요 (${result.count}칸).`, changed: [{ sheet, range }] };
  },

  merge_cells: (wb, args, context) => {
    const { sheet, range } = pickRange(wb, args, context);
    if (args.unmerge) {
      const result = unmergeRange(wb, sheet, range);
      return { text: `'${sheet.name}' ${rangeToA1(range)}의 병합 ${result.count}곳을 풀었어요.`, changed: [{ sheet, range }] };
    }
    const result = mergeRange(wb, sheet, range);
    return {
      text: `'${sheet.name}' ${rangeToA1(range)}을(를) 합쳤어요.${result.lost.length ? ` 왼쪽 위 칸 말고 값이 있던 ${result.lost.length}칸(${shortList(result.lost, 6)})의 값은 지워졌어요.` : ""}`,
      changed: [{ sheet, range }],
    };
  },

  set_column_width: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const [a, b = a] = String(args.columns ?? "").split(":");
    const from = Math.min(pickCol(a, "columns"), pickCol(b, "columns"));
    const to = Math.max(pickCol(a, "columns"), pickCol(b, "columns"));
    const span = `${colToName(from)}~${colToName(to)}열`;
    const hide = typeof args.hidden === "boolean" ? args.hidden : null;
    if (hide === null && args.width === undefined) throw new OpError('width(글자 수, "auto", null) 또는 hidden(true/false)을 주세요.');
    // 너비를 먼저 정하고(너비를 바꾸면 숨김이 풀린다) 숨김을 나중에 적용한다. 답에는 실제로 한 일을 모두 적는다
    const done = [];
    let hiddenBefore = 0;
    for (let col = from; col <= to; col += 1) if (sheet.colHidden(col)) hiddenBefore += 1;
    if (args.width === "auto") {
      for (let col = from; col <= to; col += 1) {
        let longest = 0;
        for (const cell of sheet.cells.values()) {
          if (cell.col !== col) continue;
          const text = displayOf(wb, sheet, cell.row, cell.col).text;
          const width = [...text].reduce((sum, ch) => sum + (/[ᄀ-￿]/.test(ch) ? 2 : 1), 0);
          longest = Math.max(longest, width);
        }
        setColumnWidth(wb, sheet, col, col, Math.min(80, Math.max(4, longest + 2)));
      }
      done.push("너비를 내용에 맞췄어요");
    } else if (args.width !== undefined) {
      const width = args.width === null ? null : Number(args.width);
      if (width !== null && !(width >= 0 && width <= 255)) throw new OpError("width는 0~255(글자 수) 또는 \"auto\"예요.");
      setColumnWidth(wb, sheet, from, to, width);
      done.push(`너비를 ${width === null ? "기본" : `${width}`}(으)로 바꿨어요`);
    }
    if (hide === true) done.push(`숨겼어요 (${setColsHidden(wb, sheet, from, to, true).count}개)`);
    else if (hide === false) {
      setColsHidden(wb, sheet, from, to, false);
      done.push(`숨김을 풀었어요 (${hiddenBefore}개)`);
    } else if (hiddenBefore && args.width !== undefined) done.push(`숨어 있던 ${hiddenBefore}개는 너비를 바꾸며 다시 보여요`);
    return { text: `'${sheet.name}' ${span}: ${done.join(", ")}.` };
  },

  set_row_height: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const first = pickRow(args.from, "from");
    const last = args.to !== undefined ? pickRow(args.to, "to") : first;
    const from = Math.min(first, last);
    const to = Math.max(first, last);
    const hide = typeof args.hidden === "boolean" ? args.hidden : null;
    if (hide === null && args.height === undefined) throw new OpError("height(pt 또는 null) 또는 hidden(true/false)을 주세요.");
    const done = [];
    if (args.height !== undefined) {
      const height = args.height === null ? null : Number(args.height);
      if (height !== null && !(height >= 0 && height <= 409)) throw new OpError("height는 0~409(pt)예요.");
      setRowHeight(wb, sheet, from, to, height);
      done.push(`높이를 ${height === null ? "기본" : `${height}pt`}(으)로 바꿨어요`);
    }
    if (hide !== null) {
      const result = setRowsHidden(wb, sheet, from, to, hide);
      done.push(hide ? `숨겼어요 (${result.count}개)` : `숨김을 풀었어요 (${result.count}개)`);
    }
    return { text: `'${sheet.name}' ${from + 1}~${to + 1}행: ${done.join(", ")}.` };
  },

  freeze_panes: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    if (!args.cell) {
      setFreeze(wb, sheet, 0, 0);
      return { text: `'${sheet.name}'의 틀 고정을 풀었어요.` };
    }
    const cell = pickCell(args.cell);
    setFreeze(wb, sheet, cell.row, cell.col);
    return { text: `'${sheet.name}'에서 ${cell.row ? `위 ${cell.row}행` : ""}${cell.row && cell.col ? "과 " : ""}${cell.col ? `왼쪽 ${cell.col}열` : ""}을 고정했어요.` };
  },

  filter_rows: (wb, args, context) => {
    const sheet = pickSheet(wb, args.range && String(args.range).includes("!") ? parseSheetRef(String(args.range))?.sheet : args.sheet, context);
    const own = () => filterHosts(wb, sheet).find((host) => host.kind === "sheet");
    const summary = () => describeFilters(wb, sheet) || "자동 필터가 없어요.";
    if (args.off) {
      if (!own()) return { text: `'${sheet.name}'에는 자동 필터가 없어요.` };
      const result = removeAutoFilter(wb, sheet);
      return { text: `'${sheet.name}'의 자동 필터를 껐어요${result.shown ? ` (숨었던 행 ${result.shown}개를 다시 보여요)` : ""}.`, sheet };
    }
    if (args.clear) {
      const result = clearFilters(wb, sheet, null);
      return { text: `'${sheet.name}'의 필터 조건을 모두 지웠어요${result.shown ? ` (숨었던 행 ${result.shown}개를 다시 보여요)` : ""}.\n${summary()}`, sheet };
    }
    const col = args.column !== undefined && args.column !== null && args.column !== "" ? pickCol(args.column, "column") : null;
    let host = col !== null ? filterHosts(wb, sheet).find((item) => col >= item.range.left && col <= item.range.right) : own();
    let turnedOn = "";
    if (!host) {
      if (own()) throw new OpError(`${args.column}열은 자동 필터 범위 밖이에요. ${summary()}`);
      let range = args.range ? pickRange(wb, args, context).range : null;
      if (!range) {
        const used = sheet.usedRange();
        if (!used) throw new OpError(`'${sheet.name}'은(는) 비어 있어요.`);
        range = used;
      }
      const made = setAutoFilter(wb, sheet, range);
      turnedOn = `자동 필터를 켰어요 (${rangeToA1(made.range)}). `;
      host = own();
      if (col !== null && (col < host.range.left || col > host.range.right)) throw new OpError(`${args.column}열은 필터 범위(${rangeToA1(host.range)}) 밖이에요.`);
    }
    if (col === null) return { text: `${turnedOn || "이미 자동 필터가 있어요. "}${summary()}`, sheet, changed: [{ sheet, range: { ...host.range, bottom: host.range.top } }] };
    let criteria = null;
    if (Array.isArray(args.values)) {
      criteria = { kind: "values", values: args.values.map((item) => String(item ?? "")), blank: !!args.blank };
    } else if (args.condition && typeof args.condition === "object") {
      const OPERATORS = { ">": "greaterThan", ">=": "greaterThanOrEqual", "<": "lessThan", "<=": "lessThanOrEqual", "=": "equal", "<>": "notEqual", "!=": "notEqual" };
      const list = Array.isArray(args.condition) ? args.condition : [args.condition];
      criteria = {
        kind: "custom",
        and: args.match !== "any",
        items: list.slice(0, 2).map((item) => {
          const operator = OPERATORS[item?.operator] || item?.operator;
          if (!Object.values(OPERATORS).includes(operator)) throw new OpError(`operator는 ${Object.keys(OPERATORS).join(" ")} 가운데 하나예요.`);
          return { operator, val: String(item.value ?? "") };
        }),
      };
    } else if (args.values !== null) throw new OpError('values(보일 값 목록), condition({ "operator": ">=", "value": 80 }), 또는 values: null(이 열 조건 지우기)을 주세요.');
    const result = setColumnFilter(wb, sheet, host.id, col, criteria);
    return {
      text: `${turnedOn}${criteria ? `${colToName(col)}열 조건을 걸었어요: ${result.hidden}행을 걸러 숨겼어요.` : `${colToName(col)}열 조건을 지웠어요.`}\n${summary()}`,
      sheet,
      changed: [{ sheet, range: { ...result.host.range, left: col, right: col } }],
    };
  },

  add_sheet: (wb, args) => {
    let index = wb.sheets.length;
    if (args.after) {
      const after = wb.sheet(String(args.after));
      if (!after) throw new OpError(`'${args.after}' 시트가 없어요.`);
      index = wb.sheets.indexOf(after) + 1;
    }
    const sheet = addSheet(wb, args.name, index);
    let note = "";
    if (Array.isArray(args.values) && args.values.length) {
      const result = writeValues(wb, sheet, 0, 0, args.values.map((row) => (Array.isArray(row) ? row : [row])));
      note = ` A1부터 ${result.count}칸을 넣었어요.`;
    }
    return { text: `시트 '${sheet.name}'을(를) 만들었어요 (${index + 1}번째).${note}`, sheet, changed: [{ sheet, range: { top: 0, left: 0, bottom: 0, right: 0 } }] };
  },

  rename_sheet: (wb, args, context) => {
    const sheet = pickSheet(wb, args.sheet, context);
    const result = renameSheet(wb, sheet, args.name);
    return { text: `시트 이름을 '${result.from}'에서 '${result.to}'(으)로 바꿨어요. 이 시트를 가리키던 수식도 함께 고쳤어요.`, sheet };
  },

  delete_sheet: (wb, args, context) => {
    if (!args.sheet) throw new OpError("지울 시트 이름(sheet)을 주세요.");
    const sheet = pickSheet(wb, args.sheet, context);
    const result = deleteSheet(wb, sheet);
    return { text: `시트 '${result.name}'을(를) 지웠어요. 이 시트를 가리키던 수식은 #REF!가 돼요.` };
  },

  insert_chart: (wb, args, context) => {
    // chart를 주면 그 차트를 고친다 (도구를 늘리지 않고 인자를 넓힌다)
    if (args.chart !== undefined && args.chart !== null && args.chart !== "") return updateChartCommand(wb, args, context);
    if (!args.data_range) throw new OpError('data_range에 차트로 그릴 범위를 주세요 (예: "A1:C6", 첫 행은 머리글, 첫 열은 항목 이름).');
    const data = pickChartRange(wb, args, context);
    const sheet = args.sheet ? pickSheet(wb, args.sheet, context) : data.sheet;
    const cell = args.cell ? pickCell(args.cell) : null;
    const options = chartOptions(args);
    const made = addChart(wb, sheet, { ...options, range: data.range, dataSheet: data.sheet, cell, width: args.width, height: args.height, name: args.name });
    const item = findObject(wb, sheet, made.id);
    return {
      text:
        `'${sheet.name}' ${toA1(made.cell.row, made.cell.col)}에 ${CHART_TYPES[made.spec.type]} 차트 '${made.name}'을(를) 넣었어요 (${made.size.width}×${made.size.height}px, 계열 ${made.spec.series.length}개: ` +
        `${made.spec.series.slice(0, 6).map((series) => series.val.ref).join(", ")}${made.spec.series.length > 6 ? " …" : ""}). 값을 고치면 차트가 따라와요.`,
      sheet,
      object: made.id,
      changed: [{ sheet, range: objectRange(sheet, item, anchorRect(sheet, item)) }],
    };
  },

  edit_object: (wb, args, context) => {
    if (args.delete) {
      const sheet = pickSheet(wb, args.sheet, context);
      const result = deleteObject(wb, sheet, args.object);
      return { text: `'${sheet.name}'에서 ${result.kind === "chart" ? "차트" : result.kind === "picture" ? "그림" : "개체"} '${result.name}'을(를) 지웠어요.`, sheet };
    }
    return moveObjectCommand(wb, args, context);
  },
};

const updateChartCommand = (wb, args, context) => {
  const sheet = pickSheet(wb, args.sheet, context);
  const item = findObject(wb, sheet, args.chart);
  const change = chartOptions(args);
  if (args.data_range) {
    const data = pickChartRange(wb, args, context);
    change.range = data.range;
    change.dataSheet = data.sheet;
  }
  if (!Object.keys(change).length) throw new OpError("바꿀 것(type, grouping, title, legend, data_labels, data_range, series_in, x_title, y_title)을 하나 이상 주세요.");
  const result = updateChart(wb, sheet, item, change);
  const block = chartDataRange(result.spec);
  return {
    text: `차트 '${result.name}'을(를) 고쳤어요: ${CHART_TYPES[result.spec.type]}, 계열 ${result.spec.series.length}개${block ? ` (데이터 ${block.text})` : ""}${result.spec.title ? `, 제목 '${result.spec.title}'` : ""}.`,
    sheet,
    object: item.id,
    changed: [{ sheet, range: objectRange(sheet, item, anchorRect(sheet, item)) }],
  };
};

EDIT_COMMANDS.insert_image = (wb, args, context) => {
  const sheet = pickSheet(wb, args.sheet, context);
  const cell = args.cell ? pickCell(args.cell) : context.activeCell || { row: 0, col: 0 };
  const bytes = args.image_bytes instanceof Uint8Array ? args.image_bytes : decodeBase64(args.image_base64);
  const made = addPicture(wb, sheet, { bytes, name: args.name, cell, width: args.width, height: args.height, description: args.description || args.image_name || "" });
  const item = findObject(wb, sheet, made.id);
  return {
    text: `'${sheet.name}' ${toA1(cell.row, cell.col)}에 그림 '${made.name}'을(를) 넣었어요 (${made.size.width}×${made.size.height}px).`,
    sheet,
    object: made.id,
    changed: [{ sheet, range: objectRange(sheet, item, anchorRect(sheet, item)) }],
  };
};

const moveObjectCommand = (wb, args, context) => {
  const sheet = pickSheet(wb, args.sheet, context);
  const item = findObject(wb, sheet, args.object);
  const rect = anchorRect(sheet, item);
  if (args.cell) {
    const cell = pickCell(args.cell);
    const corner = anchorRect(sheet, { anchor: "one", from: { col: cell.col, colOff: 0, row: cell.row, rowOff: 0 }, ext: { cx: 0, cy: 0 } });
    rect.x = corner.x;
    rect.y = corner.y;
  }
  const ratio = rect.height / rect.width;
  if (args.width !== undefined && args.width !== null) {
    const width = Number(args.width);
    if (!(width >= 8 && width <= 4000)) throw new OpError("width는 8~4000(px) 사이 숫자예요.");
    rect.width = width;
    if ((args.height === undefined || args.height === null) && item.kind === "picture") rect.height = Math.round(width * ratio);
  }
  if (args.height !== undefined && args.height !== null) {
    const height = Number(args.height);
    if (!(height >= 8 && height <= 4000)) throw new OpError("height는 8~4000(px) 사이 숫자예요.");
    rect.height = height;
  }
  const place = args.cell || args.width != null || args.height != null;
  if (!place && !args.order) throw new OpError("cell(새 왼쪽 위 칸), width, height, order(front·forward·backward·back), delete 가운데 하나 이상을 주세요.");
  const notes = [];
  if (place) {
    setObjectRect(wb, sheet, item, rect);
    notes.push(`${toA1(objectRange(sheet, item, rect).top, objectRange(sheet, item, rect).left)} 자리, ${Math.round(rect.width)}×${Math.round(rect.height)}px로 바꿨어요`);
  }
  let id = item.id;
  if (args.order) {
    const arranged = arrangeObject(wb, sheet, item, args.order);
    id = arranged.id;
    notes.push(arranged.moved ? { front: "맨 앞으로 가져왔어요", forward: "한 칸 앞으로 가져왔어요", backward: "한 칸 뒤로 보냈어요", back: "맨 뒤로 보냈어요" }[args.order] : "이미 그 차례예요");
  }
  const moved = findObject(wb, sheet, id);
  const range = objectRange(sheet, moved, anchorRect(sheet, moved));
  return { text: `'${item.name}': ${notes.join(", ")}.`, sheet, object: id, changed: [{ sheet, range }] };
};

export const isReadCommand = (name) => Object.hasOwn(READ_COMMANDS, name);
export const isEditCommand = (name) => Object.hasOwn(EDIT_COMMANDS, name);

/**
 * 명령 하나 실행. 고치기 명령은 되돌리기 한 단계로 묶고(실패하면 그동안 고친 것을 되돌린다), 끝나면 다시 계산한다.
 * @param {{ activeSheet?, name? }} context
 * @returns {{ text, edited, changed?, tx?, sheet? }}
 */
export const runCommand = (wb, name, args = {}, context = {}) => {
  if (isReadCommand(name)) return { ...READ_COMMANDS[name](wb, args, context), edited: false };
  if (!isEditCommand(name)) throw new OpError(`알 수 없는 명령: ${name}`);
  wb.begin(name);
  let result;
  try {
    result = EDIT_COMMANDS[name](wb, args, context);
  } catch (error) {
    wb.revert(wb.commit());
    recalculate(wb);
    throw error;
  }
  const tx = wb.commit();
  recalculate(wb);
  return { ...result, edited: true, tx };
};

export { parseRangeA1, rangeToA1, toA1 };
