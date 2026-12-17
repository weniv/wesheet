// 끌어서 채우기 (xlsx/fill.js 규칙, ops.js autoFill): 숫자·날짜·글 끝 숫자·요일 목록 이어 가기, 수식 상대 참조, 위·왼쪽, 줄이기
import test from "node:test";
import assert from "node:assert/strict";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { recalculate } from "../desktop/xlsx/calc.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { autoFill, formatRange } from "../desktop/xlsx/ops.js";
import { fillSeries } from "../desktop/xlsx/fill.js";
import { dateToSerial, serialToParts } from "../desktop/xlsx/dates.js";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";

const series = (values, options) => {
  const rule = fillSeries(values.map((value) => (typeof value === "object" && value !== null ? value : { value, formula: null })), options);
  return { kind: rule.kind, next: (count) => Array.from({ length: count }, (_, i) => rule.valueAt(values.length + i)), before: (count) => Array.from({ length: count }, (_, i) => rule.valueAt(-count + i)) };
};

test("채우기 규칙: 숫자 하나는 복사(Ctrl이면 1씩), 둘 이상은 간격대로·선형 추세, 소수 끝자리 정리", () => {
  assert.equal(series([5]).kind, "copy");
  assert.deepEqual(series([5], { mode: "series" }).next(3), [6, 7, 8]);
  assert.deepEqual(series([1, 3]).next(3), [5, 7, 9]);
  assert.deepEqual(series([1, 3]).before(2), [-3, -1], "위로 끌면 거꾸로");
  assert.deepEqual(series([0.1, 0.2]).next(3), [0.3, 0.4, 0.5], "0.30000000000000004가 아니다");
  assert.deepEqual(series([1, 2, 4]).next(2), [5.33333333333333, 6.83333333333333], "고르지 않으면 최소 제곱 직선 (엑셀 TREND와 같다)");
  assert.equal(series([1, "가"]).kind, "copy");
  assert.equal(series([{ value: 1, formula: "A1+1" }]).kind, "copy");
});

test("채우기 규칙: 글 끝 숫자·앞 0·요일·달 목록(대소문자·한 바퀴)·천간", () => {
  assert.deepEqual(series(["항목1"]).next(3), ["항목2", "항목3", "항목4"]);
  assert.deepEqual(series(["제1회 모임"]).next(2), ["제2회 모임", "제3회 모임"]);
  assert.deepEqual(series(["A-009"]).next(2), ["A-010", "A-011"], "앞 0 자리 수를 지킨다");
  assert.deepEqual(series(["2반", "4반"]).next(2), ["6반", "8반"]);
  assert.deepEqual(series(["항목1"]).before(2), ["항목1", "항목0"], "위로 끌면 0을 지나 다시 커진다 (엑셀과 같다)");
  assert.deepEqual(series(["월"]).next(3), ["화", "수", "목"]);
  assert.deepEqual(series(["금요일"]).next(3), ["토요일", "일요일", "월요일"], "한 바퀴 돈다");
  assert.deepEqual(series(["11월"]).next(3), ["12월", "1월", "2월"], "1월~12월 목록은 13월이 되지 않는다");
  assert.deepEqual(series(["1사분기"]).next(4), ["2사분기", "3사분기", "4사분기", "1사분기"]);
  assert.deepEqual(series(["갑", "병"]).next(2), ["무", "경"], "두 칸 간격");
  assert.deepEqual(series(["MON"]).next(2), ["TUE", "WED"]);
  assert.deepEqual(series(["jan"]).next(1), ["feb"]);
  assert.deepEqual(series(["December"]).next(1), ["January"]);
  assert.equal(series(["사과"]).kind, "copy");
  assert.equal(series([true]).kind, "copy");
});

test("채우기 규칙: 날짜 하나는 하루씩, 같은 날짜면 달 단위(달 끝은 맞춤), 아니면 그 간격", () => {
  const d = (y, m, day) => ({ value: dateToSerial(y, m, day), formula: null, isDate: true });
  const parts = (serial) => {
    const p = serialToParts(serial);
    return `${p.year}-${p.month}-${p.day}`;
  };
  assert.deepEqual(series([d(2026, 2, 27)]).next(3).map(parts), ["2026-2-28", "2026-3-1", "2026-3-2"]);
  assert.deepEqual(series([d(2026, 1, 31), d(2026, 2, 28)]).next(1).map(parts), ["2026-3-28"], "날(일)이 달라 하루 간격(28일)으로");
  assert.deepEqual(series([d(2026, 1, 31), d(2026, 3, 31)]).next(3).map(parts), ["2026-5-31", "2026-7-31", "2026-9-30"], "두 달씩, 9월은 30일까지");
  assert.deepEqual(series([d(2024, 2, 29), d(2025, 2, 28)]).next(1).map(parts), ["2026-2-28"], "날(일)이 다르면 날 수 간격(365일)");
  assert.deepEqual(series([d(2020, 3, 15), d(2021, 3, 15)]).next(2).map(parts), ["2022-3-15", "2023-3-15"], "해 단위");
  assert.deepEqual(series([d(2026, 10, 1), d(2026, 10, 8)]).next(2).map(parts), ["2026-10-15", "2026-10-22"], "한 주씩");
});

test("끌어서 채우기: 아래·오른쪽·위로 이어 가고, 수식은 상대 참조만 옮기고, 모양도 따라간다. 되돌리기 한 번", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  runCommand(wb, "write_values", { start: "A1", values: [["번호", "요일", "값", "합"], [1, "월", 10], [2, null, 20]] });
  runCommand(wb, "write_formulas", { cells: [{ cell: "D2", formula: "=C2*$C$2" }, { cell: "D3", formula: "=SUM($C$2:C3)" }] });
  wb.begin("fill");
  formatRange(wb, sheet, { top: 1, left: 0, bottom: 1, right: 0 }, { bold: true });
  autoFill(wb, sheet, { top: 1, left: 0, bottom: 2, right: 3 }, { top: 1, left: 0, bottom: 5, right: 3 });
  const tx = wb.commit();
  recalculate(wb);
  assert.deepEqual([3, 4, 5].map((row) => sheet.value(row, 0)), [3, 4, 5], "1, 2 → 3, 4, 5");
  assert.deepEqual([3, 4, 5].map((row) => sheet.value(row, 1)), ["월", null, "월"], "숫자 아닌 줄은 되풀이 복사 (빈 칸 포함)");
  assert.deepEqual([3, 4, 5].map((row) => sheet.value(row, 2)), [30, 40, 50]);
  assert.deepEqual([3, 4, 5].map((row) => sheet.cell(row, 3).f), ["C4*$C$2", "SUM($C$2:C5)", "C6*$C$2"]);
  assert.equal(sheet.value(4, 3), 100);
  assert.equal(wb.styles.look(sheet.cell(3, 0).s).font.bold, true, "A2의 굵게가 A4에");
  assert.equal(wb.styles.look(sheet.cell(4, 0).s).font.bold, false);
  wb.revert(tx);
  recalculate(wb);
  assert.equal(sheet.cell(3, 0), null, "되돌리면 모두 사라진다");

  // 오른쪽으로: 요일 한 칸
  wb.begin("fill");
  autoFill(wb, sheet, { top: 1, left: 1, bottom: 1, right: 1 }, { top: 1, left: 1, bottom: 1, right: 4 });
  wb.commit();
  recalculate(wb);
  assert.deepEqual([1, 2, 3, 4].map((col) => sheet.value(1, col)), ["월", "화", "수", "목"], "C2·D2를 덮어쓴다");
  // 위로: 숫자 둘
  runCommand(wb, "write_values", { start: "F5", values: [[10], [20]] });
  wb.begin("fill");
  autoFill(wb, sheet, { top: 4, left: 5, bottom: 5, right: 5 }, { top: 1, left: 5, bottom: 5, right: 5 });
  wb.commit();
  assert.deepEqual([1, 2, 3, 4, 5].map((row) => sheet.value(row, 5)), [-20, -10, 0, 10, 20]);
  // Ctrl: 숫자 하나는 1씩, 글 끝 숫자는 그대로 복사
  runCommand(wb, "write_values", { start: "H1", values: [[7, "제1회"]] });
  wb.begin("fill");
  autoFill(wb, sheet, { top: 0, left: 7, bottom: 0, right: 8 }, { top: 0, left: 7, bottom: 2, right: 8 }, { alternate: true });
  wb.commit();
  assert.deepEqual([0, 1, 2].map((row) => [sheet.value(row, 7), sheet.value(row, 8)]), [[7, "제1회"], [8, "제1회"], [9, "제1회"]]);
});

test("끌어서 채우기: 안으로 끌면 빠진 칸을 지우고, 대각선·병합은 거절, 저장해도 엑셀이 읽는 값", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  runCommand(wb, "write_values", { start: "A1", values: [[1], [2], [3]] });
  wb.begin("fill");
  autoFill(wb, sheet, { top: 0, left: 0, bottom: 2, right: 0 }, { top: 0, left: 0, bottom: 0, right: 0 });
  wb.commit();
  assert.deepEqual([0, 1, 2].map((row) => sheet.value(row, 0)), [1, null, null]);
  assert.throws(() => autoFill(wb, sheet, { top: 0, left: 0, bottom: 0, right: 0 }, { top: 0, left: 0, bottom: 2, right: 2 }), /한쪽으로만/);
  runCommand(wb, "merge_cells", { range: "B3:C3" });
  assert.throws(() => autoFill(wb, sheet, { top: 0, left: 1, bottom: 0, right: 1 }, { top: 0, left: 1, bottom: 4, right: 1 }), /병합/);
  wb.begin("fill");
  runCommand(wb, "write_values", { start: "E1", values: [["1월"]] });
  wb.commit();
  wb.begin("fill");
  autoFill(wb, sheet, { top: 0, left: 4, bottom: 0, right: 4 }, { top: 0, left: 4, bottom: 13, right: 4 });
  wb.commit();
  const again = openWorkbook(saveWorkbook(wb, "xlsx"), "a.xlsx").worksheets[0];
  assert.deepEqual([0, 11, 12, 13].map((row) => again.value(row, 4)), ["1월", "12월", "1월", "2월"]);
});

test("고침: 시각 하나는 한 시간씩, 1900년 앞 날짜는 비우고, 걸러진 행은 채우지 않는다", async () => {
  assert.deepEqual(series([{ value: 9 / 24, formula: null, isTime: true }]).next(2).map((v) => Math.round(v * 24 * 100) / 100), [10, 11]);
  assert.equal(series([{ value: 9 / 24, formula: null, isTime: true }], { mode: "copy" }).kind, "copy");
  const d = (y, m, day) => ({ value: dateToSerial(y, m, day), formula: null, isDate: true });
  assert.deepEqual(series([d(1900, 2, 15), d(1900, 3, 15)]).before(2), [null, d(1900, 1, 15).value], "1899년 12월은 비우고 1900년 1월은 쓴다 (예전에는 3799년이 됐다)");
  assert.equal(series([d(1900, 1, 2)]).before(3)[0], null, "일련번호 0보다 앞");
  // 걸러진 행 건너뛰기
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  runCommand(wb, "write_values", { start: "A1", values: [[1], [2]] });
  wb.begin("fill");
  autoFill(wb, sheet, { top: 0, left: 0, bottom: 1, right: 0 }, { top: 0, left: 0, bottom: 4, right: 0 }, { skipRows: new Set([2]) });
  wb.commit();
  assert.deepEqual([0, 1, 2, 3, 4].map((row) => sheet.value(row, 0)), [1, 2, null, 3, 4], "3행은 비워 두고 차례를 이어 간다");
});
