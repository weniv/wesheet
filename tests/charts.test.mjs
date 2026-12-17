// 차트 보기 (xlsx/charts.js): 그림판의 차트를 읽고, 계열 값을 지금 칸에서 다시 읽고, 저장하면 차트 파트는 바이트 그대로
import test from "node:test";
import assert from "node:assert/strict";
import { strFromU8, unzipSync } from "fflate";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { niceScale, readChart, sheetCharts } from "../desktop/xlsx/charts.js";
import { NS, changedParts, makeXlsx } from "./fixtures.mjs";

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const series = (idx, name, cat, val, color, cache = "") =>
  `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/><c:tx><c:strRef><c:f>${name}</c:f></c:strRef></c:tx>` +
  (color ? `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>` : "") +
  `<c:cat><c:strRef><c:f>${cat}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${val}</c:f>${cache}</c:numRef></c:val></c:ser>`;

const chartXml = (plot, extra = "") =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${C}><c:chart>${extra}<c:autoTitleDeleted val="0"/><c:plotArea>${plot}` +
  '<c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:crossAx val="1"/></c:valAx>' +
  '</c:plotArea><c:legend><c:legendPos val="b"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>';

const build = (charts) => {
  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>` +
    '<row r="1"><c r="A1" t="inlineStr"><is><t>월</t></is></c><c r="B1" t="inlineStr"><is><t>교육</t></is></c><c r="C1" t="inlineStr"><is><t>개발</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>1월</t></is></c><c r="B2"><v>120</v></c><c r="C2"><v>98</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>2월</t></is></c><c r="B3"><v>135</v></c><c r="C3"><v>110</v></c></row>' +
    '<row r="4" hidden="1"><c r="A4" t="inlineStr"><is><t>3월</t></is></c><c r="B4"><v>150</v></c><c r="C4"><v>125</v></c></row>' +
    '</sheetData><drawing r:id="rId1"/></worksheet>';
  const anchors = charts
    .map(
      (_, i) =>
        `<xdr:twoCellAnchor><xdr:from><xdr:col>${4 + i * 6}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${9 + i * 6}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
        `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="차트 ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
        `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
    )
    .join("");
  const parts = {
    "xl/worksheets/_rels/sheet1.xml.rels":
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>',
    "xl/drawings/drawing1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`,
    "xl/drawings/_rels/drawing1.xml.rels":
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      charts.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${i + 1}.xml"/>`).join("") +
      "</Relationships>",
  };
  charts.forEach((xml, i) => {
    parts[`xl/charts/chart${i + 1}.xml`] = xml;
  });
  return makeXlsx({
    sheets: [{ name: "실적", xml: sheetXml }],
    parts,
    types: [
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
      ...charts.map((_, i) => `<Override PartName="/xl/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`),
    ],
  });
};

const bar = chartXml(
  '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
    series(0, "실적!$B$1", "실적!$A$2:$A$4", "실적!$B$2:$B$4", "4472C4") +
    series(1, "실적!$C$1", "실적!$A$2:$A$4", "실적!$C$2:$C$4", null) +
    '<c:gapWidth val="219"/><c:axId val="1"/><c:axId val="2"/></c:barChart>',
  '<c:title><c:tx><c:rich><a:p><a:r><a:t>월별 실적</a:t></a:r></a:p></c:rich></c:tx></c:title>'
);
const pie = chartXml(
  '<c:pieChart><c:varyColors val="1"/>' +
    series(0, "없는시트!$B$1", "없는시트!$A$2:$A$3", "없는시트!$B$2:$B$3", null, '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>30</c:v></c:pt><c:pt idx="1"><c:v>70</c:v></c:pt></c:numCache>') +
    '<c:firstSliceAng val="0"/></c:pieChart>'
);

test("차트: 그림판의 차트 자리와 종류·제목·계열·색·범례를 읽고, 숨긴 행은 빼고(plotVisOnly) 값은 지금 칸에서", () => {
  const wb = openWorkbook(build([bar, pie]), "a.xlsx");
  const charts = sheetCharts(wb, wb.worksheets[0]);
  assert.equal(charts.length, 2);
  assert.deepEqual([charts[0].anchor, charts[0].from.col, charts[0].to.row, charts[0].name], ["two", 4, 15, "차트 1"]);
  const model = charts[0].chart;
  assert.equal(model.title, "월별 실적");
  assert.deepEqual(model.legend, { position: "b" });
  const [plot] = model.plots;
  assert.deepEqual([plot.type, plot.barDir, plot.grouping, plot.gapWidth], ["bar", "col", "clustered", 219]);
  assert.deepEqual(plot.series.map((item) => item.name), ["교육", "개발"]);
  assert.deepEqual(plot.series[0].values, [120, 135], "3월은 숨긴 행이라 뺀다");
  assert.deepEqual(plot.series[0].categories, ["1월", "2월"]);
  assert.equal(plot.series[0].color, "#4472C4");
  assert.match(plot.series[1].color, /^#[0-9A-F]{6}$/, "색이 없으면 테마 강조색");
  assert.equal(plot.axes.find((axis) => axis.kind === "valAx").format, "#,##0");
  // 값을 고치면 차트가 따라온다
  runCommand(wb, "write_values", { start: "B2", values: [[999]] });
  assert.deepEqual(sheetCharts(wb, wb.worksheets[0])[0].chart.plots[0].series[0].values, [999, 135]);
  // 범위를 못 읽으면 파일에 저장된 값
  const pieModel = charts[1].chart;
  assert.equal(pieModel.plots[0].type, "pie");
  assert.deepEqual(pieModel.plots[0].series[0].values, [30, 70]);
});

test("차트: 저장하면 차트·그림판 파트는 바이트 그대로 (값을 고쳐도, 행을 넣으면 범위만 옮김)", () => {
  const bytes = build([bar]);
  const wb = openWorkbook(bytes, "a.xlsx");
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), []);
  runCommand(wb, "write_values", { start: "B3", values: [[1]] });
  const edited = saveWorkbook(wb, "xlsx");
  assert.ok(!changedParts(bytes, edited).some((name) => name.includes("chart") || name.includes("drawing")), changedParts(bytes, edited).join(","));
  runCommand(wb, "insert_rows", { before_row: 1, count: 1 });
  const shifted = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/charts/chart1.xml"]);
  assert.match(shifted, /<c:f>실적!\$B\$3:\$B\$5<\/c:f>/);
  assert.equal(readChart(wb, "xl/charts/chart1.xml").plots[0].series[0].values[1], 1);
});

test("차트: 보기 좋은 눈금", () => {
  assert.deepEqual(niceScale(0, 160), { min: 0, max: 200, step: 50 });
  assert.deepEqual(niceScale(98, 143), { min: 0, max: 150, step: 50 });
  assert.deepEqual(niceScale(-15, 20), { min: -20, max: 20, step: 10 });
  assert.deepEqual(niceScale(0.2, 0.9), { min: 0, max: 1, step: 0.2 });
  assert.deepEqual(niceScale(5, 5), { min: 0, max: 5, step: 1 });
  assert.deepEqual(niceScale(0, 0), { min: 0, max: 1, step: 0.2 });
});
