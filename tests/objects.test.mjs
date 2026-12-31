// 시트 개체 만들기: 차트·그림 넣기, 옮기기·크기, 차트 고치기, 지우기, 되돌리기, 저장해 다시 읽기
import test from "node:test";
import assert from "node:assert/strict";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { recalculate } from "../desktop/xlsx/calc.js";
import { sheetCharts } from "../desktop/xlsx/charts.js";
import { sheetPictures } from "../desktop/xlsx/drawings.js";
import { sheetObjects, sniffImage, seriesFromRange } from "../desktop/xlsx/objects.js";
import { shiftCells } from "../desktop/xlsx/structure.js";
import { makePng } from "./fixtures.mjs";

const scoreBook = () => {
  const wb = createBlankWorkbook();
  recalculate(wb);
  runCommand(wb, "write_values", { range: "A1", values: [["이름", "국어", "수학"], ["가", 90, 80], ["나", 70, 95], ["다", 85, 60]] });
  return wb;
};

test("그림 바이트 종류와 크기를 읽는다", () => {
  assert.deepEqual(sniffImage(makePng(40, 20)), { ext: "png", mime: "image/png", width: 40, height: 20 });
  assert.equal(sniffImage(new Uint8Array(30)), null);
});

test("범위에서 계열을 엑셀처럼 잡는다 (머리 행·항목 열)", () => {
  const wb = scoreBook();
  const sheet = wb.worksheets[0];
  const result = seriesFromRange(wb, sheet, { top: 0, left: 0, bottom: 3, right: 2 });
  assert.equal(result.series.length, 2);
  assert.equal(result.series[0].name.ref, "Sheet1!$B$1");
  assert.equal(result.series[0].cat.ref, "Sheet1!$A$2:$A$4");
  assert.equal(result.series[1].val.ref, "Sheet1!$C$2:$C$4");
  const rows = seriesFromRange(wb, sheet, { top: 0, left: 0, bottom: 3, right: 2 }, { by: "rows" });
  assert.equal(rows.series.length, 3);
  assert.equal(rows.series[0].name.ref, "Sheet1!$A$2");
});

test("차트를 넣으면 화면이 읽고, 저장해 다시 열어도 남는다", () => {
  const wb = scoreBook();
  const result = runCommand(wb, "insert_chart", { data_range: "A1:C4", type: "column", title: "점수" });
  assert.equal(result.edited, true);
  assert.match(result.text, /세로 막대 차트 '차트 1'/);
  const charts = sheetCharts(wb, wb.worksheets[0]);
  assert.equal(charts.length, 1);
  assert.equal(charts[0].chart.title, "점수");
  assert.deepEqual(charts[0].chart.plots[0].series.map((s) => s.name), ["국어", "수학"]);
  assert.deepEqual(charts[0].chart.plots[0].series[0].values, [90, 70, 85]);
  assert.equal(charts[0].from.col, 4); // 데이터 오른쪽 두 칸 띄고
  // 값을 고치면 따라온다
  runCommand(wb, "write_values", { range: "B2", values: [[100]] });
  assert.equal(sheetCharts(wb, wb.worksheets[0])[0].chart.plots[0].series[0].values[0], 100);
  const again = openWorkbook(saveWorkbook(wb, "xlsx"), "a.xlsx");
  const reread = sheetCharts(again, again.worksheets[0]);
  assert.equal(reread.length, 1);
  assert.equal(reread[0].chart.plots[0].series[1].values[2], 60);
  assert.ok(again.pkg.contentType("xl/charts/chart1.xml").includes("drawingml.chart"));
  assert.ok(again.pkg.contentType("xl/drawings/drawing1.xml").includes("drawing+xml"));
});

test("차트 범위: 떨어진 열만 골라 그리고(A1:A4,C1:C4), 저장해 다시 열어도 그 열을 가리킨다", () => {
  const wb = scoreBook();
  const result = runCommand(wb, "insert_chart", { data_range: "A1:A4,C1:C4" });
  assert.match(result.text, /계열 1개/);
  const read = (book) => sheetCharts(book, book.worksheets[0])[0].chart.plots[0];
  assert.deepEqual(read(wb).series.map((s) => s.name), ["수학"]);
  const plain = scoreBook();
  runCommand(plain, "insert_chart", { data_range: "A1:C4" });
  assert.deepEqual(read(wb).series[0].values, read(plain).series[1].values);
  assert.deepEqual(read(openWorkbook(saveWorkbook(wb, "xlsx"), "a.xlsx")).series.map((s) => s.name), ["수학"]);
  // 시트 이름을 첫 범위에만 적어도 되고, 열이 같은 떨어진 행도 된다
  const name = wb.worksheets[0].name;
  assert.match(runCommand(wb, "insert_chart", { data_range: `'${name}'!A1:A4,B1:B4` }).text, /계열 1개/);
  assert.match(runCommand(wb, "insert_chart", { data_range: "A1:C1,A3:C3" }).text, /계열 1개/);
  // 행이 어긋난 범위는 까닭을 알리고 아무것도 넣지 않는다
  const before = sheetCharts(wb, wb.worksheets[0]).length;
  assert.throws(() => runCommand(wb, "insert_chart", { data_range: "A1:A4,C2:C4" }), /시작 행과 끝 행이 같아야/);
  assert.equal(sheetCharts(wb, wb.worksheets[0]).length, before);
});

test("여러 종류의 차트 XML을 화면이 그 종류로 읽는다", () => {
  const wb = scoreBook();
  for (const type of ["bar", "line", "area", "pie", "doughnut", "scatter", "radar"]) runCommand(wb, "insert_chart", { data_range: "A1:C4", type, grouping: type === "bar" ? "stacked" : undefined });
  const types = sheetCharts(wb, wb.worksheets[0]).map((item) => item.chart.plots[0].type);
  assert.deepEqual(types, ["bar", "line", "area", "pie", "doughnut", "scatter", "radar"]);
  assert.equal(sheetCharts(wb, wb.worksheets[0])[0].chart.plots[0].grouping, "stacked");
  assert.equal(sheetObjects(wb, wb.worksheets[0]).length, 7);
});

test("차트를 고치고(종류·제목·범위) 옮기고 지운다. 되돌리면 그대로", () => {
  const wb = scoreBook();
  runCommand(wb, "insert_chart", { data_range: "A1:C4" });
  const updated = runCommand(wb, "insert_chart", { chart: "차트 1", type: "line", title: "국어만", data_range: "A1:B4" });
  assert.match(updated.text, /꺾은선, 계열 1개/);
  let chart = sheetCharts(wb, wb.worksheets[0])[0].chart;
  assert.equal(chart.plots[0].type, "line");
  assert.equal(chart.title, "국어만");
  runCommand(wb, "edit_object", { object: 1, cell: "B8", width: 300, height: 200 });
  const moved = sheetObjects(wb, wb.worksheets[0])[0];
  assert.deepEqual([moved.from.col, moved.from.row], [1, 7]);
  assert.equal(Math.round(moved.ext.cx / 9525), 300);
  const removed = runCommand(wb, "edit_object", { object: "차트 1", delete: true });
  assert.equal(sheetObjects(wb, wb.worksheets[0]).length, 0);
  assert.equal(wb.pkg.has("xl/charts/chart1.xml"), false);
  wb.revert(removed.tx);
  assert.equal(sheetCharts(wb, wb.worksheets[0]).length, 1);
  assert.match(runCommand(wb, "describe_sheet", {}).text, /1\. 차트 '차트 1' B8, 300×200 — 꺾은선 차트, 계열 1개, 데이터 Sheet1!A1:B4/);
});

test("그림을 넣고 행을 넣으면 따라 내려간다. 되돌리면 그림 파일도 빠진다", () => {
  const wb = scoreBook();
  const png = makePng(200, 100);
  const result = runCommand(wb, "insert_image", { cell: "B6", image_base64: Buffer.from(png).toString("base64"), description: "로고" });
  assert.match(result.text, /그림 '그림 1'.*200×100px/);
  let pictures = sheetPictures(wb, wb.worksheets[0]);
  assert.equal(pictures.length, 1);
  assert.equal(pictures[0].name, "로고");
  assert.deepEqual(wb.pkg.files.get(pictures[0].path), png);
  wb.begin("rows");
  shiftCells(wb, wb.worksheets[0], { axis: "row", at: 0, count: 2 });
  wb.commit();
  assert.equal(sheetObjects(wb, wb.worksheets[0])[0].from.row, 7);
  const again = openWorkbook(saveWorkbook(wb, "xlsx"), "b.xlsx");
  assert.equal(sheetPictures(again, again.worksheets[0]).length, 1);
  wb.revert(result.tx);
  assert.equal(wb.pkg.has("xl/media/image1.png"), false);
  assert.equal(wb.pkg.has("xl/drawings/drawing1.xml"), false);
});

test("그림 크기를 하나만 주면 비율을 지킨다. 모르는 형식은 거절한다", () => {
  const wb = scoreBook();
  runCommand(wb, "insert_image", { cell: "A10", image_base64: Buffer.from(makePng(400, 200)).toString("base64"), width: 100 });
  const item = sheetObjects(wb, wb.worksheets[0])[0];
  assert.equal(Math.round(item.ext.cy / 9525), 50);
  assert.throws(() => runCommand(wb, "insert_image", { image_base64: Buffer.from("hello world, not an image file").toString("base64") }), /PNG·JPG/);
  assert.throws(() => runCommand(wb, "insert_chart", { data_range: "A1:A4" }), /숫자/);
});

test("CSV로 저장하면 그림·차트가 빠진다고 알린다", async () => {
  const { csvLosses } = await import("../desktop/xlsx/io.js");
  const wb = scoreBook();
  assert.ok(!csvLosses(wb).includes("그림·차트"));
  runCommand(wb, "insert_chart", { data_range: "A1:C4" });
  assert.ok(csvLosses(wb).includes("그림·차트"));
});

test("겹친 개체의 차례를 바꾼다 (맨 앞·앞·뒤·맨 뒤), 저장해도 남고 되돌릴 수 있다", () => {
  const wb = scoreBook();
  runCommand(wb, "insert_chart", { data_range: "A1:C4", cell: "E2" });
  runCommand(wb, "insert_image", { cell: "F3", image_base64: Buffer.from(makePng(50, 50)).toString("base64"), name: "도장" });
  const names = (book) => sheetObjects(book, book.worksheets[0]).map((item) => item.name);
  assert.deepEqual(names(wb), ["차트 1", "도장"]);
  const back = runCommand(wb, "edit_object", { object: "도장", order: "back" });
  assert.match(back.text, /맨 뒤로 보냈어요/);
  assert.deepEqual(names(wb), ["도장", "차트 1"]);
  assert.match(runCommand(wb, "edit_object", { object: "도장", order: "back" }).text, /이미 그 차례/);
  runCommand(wb, "edit_object", { object: "도장", order: "forward" });
  assert.deepEqual(names(wb), ["차트 1", "도장"]);
  const front = runCommand(wb, "edit_object", { object: "차트 1", order: "front" });
  const again = openWorkbook(saveWorkbook(wb, "xlsx"), "z.xlsx");
  assert.deepEqual(names(again), ["도장", "차트 1"]);
  // 화면이 그리는 차례(order)도 같다
  assert.ok(sheetPictures(again, again.worksheets[0])[0].order < sheetCharts(again, again.worksheets[0])[0].order);
  wb.revert(front.tx);
  assert.deepEqual(names(wb), ["차트 1", "도장"], "되돌리면 앞 차례로");
  assert.match(runCommand(wb, "describe_sheet", {}).text, /번호가 클수록 위/);
});
