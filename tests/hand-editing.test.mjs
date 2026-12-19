// 손 편집이 쓰는 엔진 함수: 숨기기(저장 왕복), 머리글 짐작, Ctrl+Enter, 자동 합계 범위, 붙여넣기 옵션, 모양 복사
import test from "node:test";
import assert from "node:assert/strict";
import { strFromU8, unzipSync } from "fflate";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { setCellInput, parseInput, applyFormats, autoSumRange, autoSumTargets, fillInput, guessHeader, pasteCells, pasteText, setColsHidden, setRowsHidden, sortRange } from "../desktop/xlsx/ops.js";
import { transposeFormula } from "../desktop/xlsx/formula/transform.js";
import { FormulaError } from "../desktop/xlsx/formula/evaluate.js";
import { recalculate } from "../desktop/xlsx/calc.js";
import { describeSheet, displayOf } from "../desktop/xlsx/read.js";

const run = (wb, name, args) => runCommand(wb, name, args, {});
const edit = (wb, change) => {
  wb.begin("test");
  const result = change(wb);
  wb.commit();
  recalculate(wb);
  return result;
};
const reopen = (wb) => openWorkbook(saveWorkbook(wb, "xlsx"), "a.xlsx");
const sample = () => {
  const wb = createBlankWorkbook();
  run(wb, "write_values", { start: "A1", values: [["품목", "수량", "단가"], ["사과", 3, 1000], ["배", 5, 2000], ["감", 2, 1500]] });
  return wb;
};

test("행·열 숨기기와 숨김 풀기가 저장하고 다시 열어도 그대로이고, 높이·너비는 지킨다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  run(wb, "set_row_height", { from: 3, height: 30 });
  run(wb, "set_column_width", { columns: "C", width: 20 });
  edit(wb, (b) => setRowsHidden(b, sheet, 1, 2, true));
  edit(wb, (b) => setColsHidden(b, sheet, 1, 2, true));
  let back = reopen(wb).worksheets[0];
  assert.deepEqual([1, 2, 3].map((row) => back.rowHidden(row)), [true, true, false]);
  assert.deepEqual([0, 1, 2, 3].map((col) => back.colHidden(col)), [false, true, true, false]);
  const xml = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<row r="3"[^>]*ht="30"[^>]*hidden="1"|<row r="3"[^>]*hidden="1"[^>]*ht="30"/, "높이는 남는다");
  // 시트 전체를 골라 숨김을 풀어도 숨었던 곳만 바뀐다
  const shown = edit(wb, (b) => setRowsHidden(b, sheet, 0, 1048575, false));
  assert.equal(shown.count, 2);
  edit(wb, (b) => setColsHidden(b, sheet, 0, 16383, false));
  back = reopen(wb).worksheets[0];
  assert.equal(back.rowHidden(1) || back.rowHidden(2) || back.colHidden(1) || back.colHidden(2), false);
  assert.equal(back.rowHeight(2), 30, "숨김을 풀면 원래 높이");
  assert.equal(back.colWidth(2), 20, "숨김을 풀면 원래 너비");
  assert.equal(back.meta.cols.some((item) => item.min === 2 && item.max === 2), false, "숨기려고 더한 열 정의는 뺀다");
});

test("되돌리기 한 번에 숨기기가 풀리고, AI도 hidden으로 같은 일을 한다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  wb.begin("hide");
  setRowsHidden(wb, sheet, 1, 1, true);
  const tx = wb.commit();
  assert.equal(sheet.rowHidden(1), true);
  wb.revert(tx);
  assert.equal(sheet.rowHidden(1), false);
  assert.match(run(wb, "set_row_height", { from: 2, to: 3, hidden: true }).text, /숨겼어요 \(2개\)/);
  assert.match(run(wb, "set_column_width", { columns: "B", hidden: true }).text, /숨겼어요/);
  assert.match(describeSheet(wb, sheet), /숨긴 행 2, 3, 열 B/);
  assert.match(run(wb, "set_column_width", { columns: "A:C", hidden: false }).text, /숨김을 풀었어요 \(1개\)/);
  assert.throws(() => run(wb, "set_row_height", { from: 2 }), /height|hidden/);
});

test("정렬 머리글 짐작: 글자 머리글 아래 숫자, 굵은 머리글, 머리글 없는 자료", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  assert.equal(guessHeader(wb, sheet, { top: 0, left: 0, bottom: 3, right: 2 }), true);
  assert.equal(guessHeader(wb, sheet, { top: 1, left: 0, bottom: 3, right: 2 }), false, "숫자가 든 첫 줄은 머리글이 아니다");
  run(wb, "write_values", { start: "E1", values: [["이름"], ["가"], ["나"]] });
  assert.equal(guessHeader(wb, sheet, { top: 0, left: 4, bottom: 2, right: 4 }), false, "모두 글자이고 모양도 같으면 머리글이 아니다");
  run(wb, "format_range", { range: "E1", bold: true });
  assert.equal(guessHeader(wb, sheet, { top: 0, left: 4, bottom: 2, right: 4 }), true, "첫 줄만 굵으면 머리글");
});

test("Ctrl+Enter: 고른 칸 모두에 넣고, 수식은 칸마다 옮기며 병합 가운데는 건너뛴다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, (b) => fillInput(b, sheet, { top: 1, left: 3, bottom: 3, right: 3 }, "=B2*C2"));
  assert.deepEqual([1, 2, 3].map((row) => sheet.cell(row, 3).f), ["B2*C2", "B3*C3", "B4*C4"]);
  assert.equal(sheet.value(3, 3), 3000);
  run(wb, "merge_cells", { range: "F1:G1" });
  const result = edit(wb, (b) => fillInput(b, sheet, { top: 0, left: 5, bottom: 1, right: 6 }, "7"));
  assert.equal(result.count, 3);
  assert.equal(sheet.value(1, 6), 7);
});

test("자동 합계 범위: 위로 이어지는 숫자, 없으면 왼쪽", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  assert.deepEqual(autoSumRange(sheet, 4, 1), { top: 1, left: 1, bottom: 3, right: 1 }, "머리글에서 멈춘다");
  assert.deepEqual(autoSumRange(sheet, 1, 3), { top: 1, left: 1, bottom: 1, right: 2 }, "왼쪽 숫자 (글자 앞에서 멈춘다)");
  assert.equal(autoSumRange(sheet, 0, 5), null);
});

test("붙여넣기 옵션: 값만·모양만·행열 바꿈, 모양 복사", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  run(wb, "write_formulas", { cells: [{ cell: "D2", formula: "=B2*C2" }] });
  run(wb, "format_range", { range: "A1:C1", bold: true });
  const grab = (top, left, bottom, right) => {
    const grid = [];
    for (let row = top; row <= bottom; row += 1) {
      const line = [];
      for (let col = left; col <= right; col += 1) {
        const cell = sheet.cell(row, col);
        line.push(cell ? { v: sheet.value(row, col), f: cell.f, s: cell.s } : null);
      }
      grid.push(line);
    }
    return grid;
  };
  edit(wb, (b) => pasteCells(b, sheet, 9, 0, grab(1, 3, 1, 3), { origin: { row: 1, col: 3 }, mode: "values" }));
  assert.equal(sheet.cell(9, 0).f, null, "값만: 수식이 아니라 값");
  assert.equal(sheet.value(9, 0), 3000);
  edit(wb, (b) => pasteCells(b, sheet, 10, 0, grab(0, 0, 0, 2), { origin: { row: 0, col: 0 }, transpose: true }));
  assert.deepEqual([10, 11, 12].map((row) => sheet.value(row, 0)), ["품목", "수량", "단가"], "행열 바꿈");
  edit(wb, (b) => pasteCells(b, sheet, 1, 0, grab(0, 0, 0, 0), { mode: "formats" }));
  assert.equal(wb.styles.look(sheet.cell(1, 0).s).font.bold, true, "모양만");
  assert.equal(sheet.value(1, 0), "사과", "값은 그대로");
  assert.throws(() => pasteCells(wb, sheet, 0, 0, grab(0, 0, 0, 0), { mode: "formats", sameBook: false }), /다른 파일/);
  edit(wb, (b) => applyFormats(b, sheet, { top: 2, left: 0, bottom: 3, right: 3 }, [[sheet.cell(0, 0).s, 0]]));
  assert.deepEqual([0, 1, 2, 3].map((col) => !!wb.styles.look(sheet.cell(2, col)?.s ?? 0).font.bold), [true, false, true, false], "모양 복사는 되풀이해 입힌다");
  assert.equal(sheet.value(2, 0), "배");
});

// ── 검토(2026-11-10)에서 나온 것 ──

test("검토 1: 행열 바꿔 붙여넣기는 상대 참조의 행·열 거리를 서로 바꾼다 (밖으로 나가면 #REF!)", () => {
  assert.equal(transposeFormula("H1+I1", 0, 9, 6, 7), "H5+H6", "J1의 =H1+I1을 H7로");
  assert.equal(transposeFormula("$A$1+B$1+SUM(H1:I1)", 0, 9, 6, 7), "$A$1+B$1+SUM(H5:H6)", "범위 밖 참조는 $가 있으면 그대로");
  assert.equal(transposeFormula("A1", 0, 3, 0, 0), "#REF!", "시트 밖");
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "write_values", { start: "H1", values: [[1, 2]] });
  run(wb, "write_formulas", { cells: [{ cell: "J1", formula: "=H1+I1" }] });
  const grid = [[0, 7, 8, 9].slice(1).map((col) => ({ v: sheet.value(0, col), f: sheet.cell(0, col).f, s: sheet.cell(0, col).s }))];
  edit(wb, (b) => pasteCells(b, sheet, 4, 7, grid, { origin: { row: 0, col: 7 }, transpose: true }));
  assert.equal(sheet.cell(6, 7).f, "H5+H6");
  assert.equal(sheet.value(6, 7), 3);
});

test("검토 2: 정렬은 숨은 행을 제자리에 두고 보이는 행끼리만 바꾼다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "write_values", { start: "A1", values: [["이름", "점수"], ["다", 3], ["숨김", 1], ["가", 2]] });
  run(wb, "set_row_height", { from: 3, hidden: true });
  edit(wb, (b) => sortRange(b, sheet, { top: 0, left: 0, bottom: 3, right: 1 }, [{ col: 1 }], { header: true }));
  assert.deepEqual([1, 2, 3].map((row) => sheet.value(row, 0)), ["가", "숨김", "다"]);
  assert.equal(sheet.rowHidden(2), true, "숨은 행은 그대로 숨은 내용");
});

test("검토 4: Ctrl+Enter 수식은 활성 칸 기준으로 옮긴다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "write_values", { start: "B1", values: [[1], [2], [3]] });
  edit(wb, (b) => fillInput(b, sheet, { top: 0, left: 0, bottom: 2, right: 0 }, "=B3", { anchor: { row: 2, col: 0 } }));
  assert.deepEqual([0, 1, 2].map((row) => sheet.cell(row, 0).f), ["B1", "B2", "B3"]);
});

test("검토 5: hidden과 너비·높이를 함께 주면 둘 다 하고 답도 둘 다 적는다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  const text = run(wb, "set_column_width", { columns: "B", width: 20, hidden: true }).text;
  assert.equal(sheet.colHidden(1), true);
  assert.match(text, /너비를 20.*숨겼어요/);
  run(wb, "set_column_width", { columns: "B", hidden: false });
  assert.equal(sheet.colWidth(1), 20, "숨김을 풀면 준 너비");
  assert.match(run(wb, "set_column_width", { columns: "C", width: "auto", hidden: true }).text, /내용에 맞췄어요.*숨겼어요/);
  assert.equal(sheet.colHidden(2), true);
  const rows = run(wb, "set_row_height", { from: 2, height: 30, hidden: true }).text;
  assert.match(rows, /높이를 30pt.*숨겼어요/);
  assert.equal(sheet.rowHidden(1), true);
});

test("검토 6: 머리글 짐작 — 첫 줄 빈 칸 아래 숫자, 줄무늬 표는 머리글로 보지 않는다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "write_values", { start: "A1", values: [["김", null, "서울"], ["이", 30, "부산"], ["박", 20, "대구"]] });
  assert.equal(guessHeader(wb, sheet, { top: 0, left: 0, bottom: 2, right: 2 }), false, "(a) 첫 줄 빈 칸 아래 숫자");
  run(wb, "write_values", { start: "E1", values: [["다"], ["가"], ["나"], ["라"]] });
  run(wb, "format_range", { range: "E1", fill_color: "#D9D9D9" });
  run(wb, "format_range", { range: "E3", fill_color: "#D9D9D9" });
  assert.equal(guessHeader(wb, sheet, { top: 0, left: 4, bottom: 3, right: 4 }), false, "(b) 줄무늬");
  assert.equal(guessHeader(wb, sheet, { top: 0, left: 0, bottom: 1, right: 0 }), false);
});

test("검토 7: 범위 자동 합계는 빈 마지막 줄에 넣고, 내용이 있는 칸은 덮어쓰지 않는다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "write_values", { start: "A1", values: [[1, 1], [2, 2], [3, 3], ["메모", null]] });
  let result = autoSumTargets(sheet, { top: 0, left: 0, bottom: 2, right: 1 });
  assert.deepEqual(result.skipped, ["A4"]);
  assert.deepEqual(result.items, [{ row: 3, col: 1, formula: "SUM(B1:B3)" }]);
  result = autoSumTargets(sheet, { top: 0, left: 1, bottom: 3, right: 1 });
  assert.deepEqual(result.items, [{ row: 3, col: 1, formula: "SUM(B1:B3)" }], "고른 범위의 빈 마지막 줄");
  result = autoSumTargets(sheet, { top: 0, left: 0, bottom: 0, right: 1 });
  assert.deepEqual(result.items, [{ row: 0, col: 2, formula: "SUM(A1:B1)" }], "한 행이면 오른쪽");
});

test("검토 11: 값만 붙여넣기는 오류 값을 오류로, 다른 프로그램의 '=…' 글은 글자로. 모양만은 병합 칸에도", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  edit(wb, (b) => pasteCells(b, sheet, 0, 0, [[{ v: "#DIV/0!", e: true, f: "1/0", s: 0 }, { v: "#DIV/0!", f: null, s: 0 }]], { mode: "values" }));
  assert.ok(sheet.value(0, 0) instanceof FormulaError, "오류 값");
  assert.equal(sheet.value(0, 1), "#DIV/0!", "e가 없으면(친 글) 글자 그대로");
  edit(wb, (b) => pasteText(b, sheet, 1, 0, [["=1+1", "3"]], { formulas: false }));
  assert.equal(sheet.cell(1, 0).f, null);
  assert.equal(sheet.value(1, 0), "=1+1");
  assert.equal(sheet.value(1, 1), 3, "숫자는 그대로 숫자");
  run(wb, "format_range", { range: "A5", bold: true });
  run(wb, "merge_cells", { range: "A7:B7" });
  const bold = sheet.cell(4, 0).s;
  edit(wb, (b) => pasteCells(b, sheet, 6, 0, [[{ v: null, f: null, s: bold }, { v: null, f: null, s: bold }]], { mode: "formats" }));
  assert.equal(wb.styles.look(sheet.cell(6, 1).s).font.bold, true, "병합 가운데 칸도 모양은 바뀐다");
});

test("재검토 R1: 행열 바꿈의 $·혼합·범위·다른 시트·전체 열 참조가 엑셀과 같다 (이 컴퓨터의 엑셀 COM으로 얻은 기대값)", () => {
  const grab = (sheet, top, left, bottom, right) => {
    const grid = [];
    for (let row = top; row <= bottom; row += 1) {
      const line = [];
      for (let col = left; col <= right; col += 1) {
        const cell = sheet.cell(row, col);
        line.push(cell ? { v: sheet.value(row, col), f: cell.f, s: cell.s } : null);
      }
      grid.push(line);
    }
    return grid;
  };
  // A1:H1 → A5 (엑셀: =A5+A6 | =$A$5+A$5+$A5 | =SUM(A5:A6) | =S2!A5+S2!B6 | =E12+A14 | =SUM(5:5))
  let wb = createBlankWorkbook();
  let sheet = wb.worksheets[0];
  run(wb, "add_sheet", { name: "S2" });
  run(wb, "write_values", { sheet: "Sheet1", start: "A1", values: [[1, 2]] });
  run(wb, "write_formulas", { sheet: "Sheet1", cells: [
    { cell: "C1", formula: "=A1+B1" },
    { cell: "D1", formula: "=$A$1+$A1+A$1" },
    { cell: "E1", formula: "=SUM(A1:B1)" },
    { cell: "F1", formula: "=S2!A1+S2!B2" },
    { cell: "G1", formula: "=H5+J1" },
    { cell: "H1", formula: "=SUM(A:A)" },
  ] });
  edit(wb, (b) => pasteCells(b, sheet, 4, 0, grab(sheet, 0, 0, 0, 7), { origin: { row: 0, col: 0, sheet: "Sheet1" }, transpose: true }));
  assert.deepEqual([6, 7, 8, 9, 10, 11].map((row) => sheet.cell(row, 0).f), ["A5+A6", "$A$5+A$5+$A5", "SUM(A5:A6)", "S2!A5+S2!B6", "E12+A14", "SUM(5:5)"]);
  // B2:E2 → H10 (엑셀: H11 =$J$9+$J9+J$9 | H12 =S2!I10+S2!H12 | H13 =SUM($H$10:H11))
  wb = createBlankWorkbook();
  sheet = wb.worksheets[0];
  run(wb, "add_sheet", { name: "S2" });
  run(wb, "write_values", { sheet: "Sheet1", start: "B2", values: [[1]] });
  run(wb, "write_formulas", { sheet: "Sheet1", cells: [{ cell: "C2", formula: "=$J$9+$J9+J$9" }, { cell: "D2", formula: "=S2!B3+S2!D2" }, { cell: "E2", formula: "=SUM($B$2:C2)" }] });
  edit(wb, (b) => pasteCells(b, sheet, 9, 7, grab(sheet, 1, 1, 1, 4), { origin: { row: 1, col: 1, sheet: "Sheet1" }, transpose: true }));
  assert.deepEqual([10, 11, 12].map((row) => sheet.cell(row, 7).f), ["$J$9+$J9+J$9", "S2!I10+S2!H12", "SUM($H$10:H11)"]);
  // 누적 합계: B2:C4(값과 =SUM($B$2:B2)…) → B10 (엑셀: =SUM($B$10:B10)…, 값 1·3·6)
  wb = createBlankWorkbook();
  sheet = wb.worksheets[0];
  run(wb, "write_values", { start: "B2", values: [[1], [2], [3]] });
  run(wb, "write_formulas", { cells: [{ cell: "C2", formula: "=SUM($B$2:B2)" }, { cell: "C3", formula: "=SUM($B$2:B3)" }, { cell: "C4", formula: "=SUM($B$2:B4)" }] });
  edit(wb, (b) => pasteCells(b, sheet, 9, 1, grab(sheet, 1, 1, 3, 2), { origin: { row: 1, col: 1 }, transpose: true }));
  assert.deepEqual([1, 2, 3].map((col) => [sheet.cell(10, col).f, sheet.value(10, col)]), [["SUM($B$10:B10)", 1], ["SUM($B$10:C10)", 3], ["SUM($B$10:D10)", 6]]);
  // 다른 시트 이름이 붙어도 복사한 시트를 가리키면 범위 안으로 본다
  assert.equal(transposeFormula("Sheet1!$A$1", 0, 1, 5, 0, { area: { top: 0, left: 0, bottom: 0, right: 1 }, sheet: "sheet1" }), "Sheet1!$A$5");
});

test("재검토 R4: AI 정렬의 답이 숨은 행을 제자리에 두었다고 알린다", () => {
  const wb = createBlankWorkbook();
  run(wb, "write_values", { start: "A1", values: [["이름", "점수"], ["다", 3], ["숨김", 1], ["가", 2]] });
  run(wb, "set_row_height", { from: 3, hidden: true });
  const text = run(wb, "sort_range", { range: "A1:B4", by: [{ column: "B" }], has_header: true }).text;
  assert.match(text, /숨은 행 1개.*제자리/);
  run(wb, "set_row_height", { from: 3, hidden: false });
  assert.doesNotMatch(run(wb, "sort_range", { range: "A1:B4", by: [{ column: "B" }], has_header: true }).text, /숨은 행/);
});

test("백분율 서식 칸에 5를 치면 5%, 0.1은 10%이고, %를 붙이면 그대로다 (엑셀의 자동 백분율 입력)", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "format_range", { range: "A1:A4", number_format: "percent" });
  edit(wb, (b) => {
    setCellInput(b, sheet, 0, 0, "5");
    setCellInput(b, sheet, 1, 0, "0.1");
    setCellInput(b, sheet, 2, 0, "12.5%");
    setCellInput(b, sheet, 3, 0, "1e2");
  });
  assert.deepEqual([0, 1, 2, 3].map((row) => sheet.value(row, 0)), [0.05, 0.1, 0.125, 1]);
  // 서식이 일반인 칸은 그대로 5
  edit(wb, (b) => setCellInput(b, sheet, 0, 2, "5"));
  assert.equal(sheet.value(0, 2), 5);
  // 저장했다 다시 열어도 같다
  const reopened = reopen(wb).worksheets[0];
  assert.equal(reopened.value(0, 0), 0.05);
});

test("숫자 서식 칸에 날짜·백분율을 치면 서식이 바뀌어 보이고, 너무 큰 수는 글자로 둔다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "format_range", { range: "A1:A3", number_format: "number" });
  edit(wb, (b) => {
    setCellInput(b, sheet, 0, 0, "2026-12-19");
    setCellInput(b, sheet, 1, 0, "50%");
    setCellInput(b, sheet, 2, 0, "1e400");
  });
  assert.equal(displayOf(wb, sheet, 0, 0).text, "2026-12-19");
  assert.equal(displayOf(wb, sheet, 1, 0).text, "50%");
  assert.equal(sheet.value(2, 0), "1e400");
  assert.deepEqual(parseInput("1e400"), { value: "1e400" });
  assert.deepEqual(parseInput("5", { percentFormat: true }), { value: 0.05 });
});

test("쉼표가 든 숫자를 쳐도 숫자·통화 서식 칸의 서식(통화 기호·소수 자릿수)은 그대로다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  const codes = ['"₩"#,##0', "#,##0.00", "0.000"];
  codes.forEach((code, i) => run(wb, "format_range", { range: `A${i + 1}`, number_format: code }));
  const before = codes.map((_, i) => wb.styles.look(sheet.cell(i, 0).s).numFmt);
  edit(wb, (b) => codes.forEach((_, i) => setCellInput(b, sheet, i, 0, "1,234.5")));
  const after = codes.map((_, i) => wb.styles.look(sheet.cell(i, 0).s).numFmt);
  assert.deepEqual(after, before);
  assert.equal(sheet.value(0, 0), 1234.5);
});

test("2차 R1: 붙여넣기도 입력과 같이 백분율 칸에 5는 5%, 숫자 칸에 날짜·백분율은 서식을 바꾼다 (저장 뒤에도)", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  run(wb, "format_range", { range: "A1", number_format: "percent" });
  run(wb, "format_range", { range: "B1:B2", number_format: "number" });
  edit(wb, (b) => pasteText(b, sheet, 0, 0, [["5", "2026-12-19"], ["", "50%"]]));
  assert.equal(sheet.value(0, 0), 0.05);
  assert.equal(displayOf(wb, sheet, 0, 0).text, "5%");
  assert.equal(displayOf(wb, sheet, 0, 1).text, "2026-12-19");
  assert.equal(displayOf(wb, sheet, 1, 1).text, "50%");
  const reopened = reopen(wb);
  assert.equal(reopened.worksheets[0].value(0, 0), 0.05);
  assert.equal(displayOf(reopened, reopened.worksheets[0], 0, 1).text, "2026-12-19");
});

test("2차 R7: 숫자만 이름인 시트는 순번보다 이름으로 먼저 찾고, 이름이 없을 때만 숫자 글자를 순번으로 읽는다", () => {
  const wb = createBlankWorkbook();
  run(wb, "rename_sheet", { sheet: 1, name: "첫째" });
  run(wb, "add_sheet", { name: "2026" });
  run(wb, "write_values", { sheet: "2026", start: "A1", values: [["연도"]] });
  assert.equal(wb.sheet("2026").value(0, 0), "연도");
  assert.equal(wb.sheets.length, 2);
  // "2"는 이름이 아니므로 순번 2(= "2026" 시트)로 읽는다. 숫자는 항상 순번
  run(wb, "write_values", { sheet: "2", start: "B1", values: [["순번"]] });
  assert.equal(wb.sheet("2026").value(0, 1), "순번");
  // 이름이 "2"인 시트가 있으면 글자 "2"는 그 시트, 숫자 2는 순번
  run(wb, "add_sheet", { name: "2" });
  run(wb, "write_values", { sheet: "2", start: "A1", values: [["이름"]] });
  assert.equal(wb.sheet("2").value(0, 0), "이름");
  run(wb, "write_values", { sheet: 2, start: "C1", values: [["번호"]] });
  assert.equal(wb.sheet("2026").value(0, 2), "번호");
});

test("2차 R8: 누계 SUM($A$1:An)은 이어 더해 계산하고 결과가 처음부터 더한 값과 같으며, 큰 시트 편집도 빠르다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  const n = 3000;
  const values = [];
  const formulas = [];
  for (let i = 1; i <= n; i += 1) {
    values.push([i % 7 === 0 ? "글" : i % 11 === 0 ? true : (i % 13) * 0.1 + 0.01]);
    formulas.push({ cell: `B${i}`, formula: `=SUM($A$1:A${i})` });
    formulas.push({ cell: `D${i}`, formula: `=SUM($A$1:A${i},0)` }); // 인수가 둘이라 이어 더하기를 안 쓰는 보통 계산
    formulas.push({ cell: `C${i}`, formula: i === 70 ? "=SUM(A1:A70)+SUM(A1:A100)" : `=SUM(A${Math.max(1, i - 80)}:A${i})` });
  }
  run(wb, "write_values", { start: "A1", values });
  run(wb, "write_formulas", { cells: formulas });
  const expected = (from, to) => values.slice(from - 1, to).reduce((total, [v]) => (typeof v === "number" ? total + v : total), 0);
  for (let i = 1; i <= n; i += 1) assert.equal(sheet.value(i - 1, 1), sheet.value(i - 1, 3), `누계 B${i}`);
  assert.ok(Math.abs(sheet.value(n - 1, 1) - expected(1, n)) < 1e-6);
  assert.ok(Math.abs(sheet.value(1999, 2) - expected(1920, 2000)) < 1e-6);
  const started = performance.now();
  edit(wb, (b) => setCellInput(b, sheet, 0, 0, "5"));
  assert.ok(performance.now() - started < 3000, "한 칸 편집 뒤 다시 계산이 이차 시간으로 느려지지 않는다");
  assert.ok(Math.abs(sheet.value(n - 1, 1) - (expected(1, n) - values[0][0] + 5)) < 1e-6);
  assert.equal(sheet.value(n - 1, 1), sheet.value(n - 1, 3));
});
