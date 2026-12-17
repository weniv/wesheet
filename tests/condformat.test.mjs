// 조건부 서식 보기 (xlsx/condformat.js): 규칙마다 칸에 덧입힐 모양, priority·stopIfTrue, 저장하면 그대로 남는다
import test from "node:test";
import assert from "node:assert/strict";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { cellKey } from "../desktop/xlsx/workbook.js";
import { conditionalStyles, readConditionalFormats } from "../desktop/xlsx/condformat.js";
import { dateToSerial } from "../desktop/xlsx/dates.js";
import { NS, changedParts, makeXlsx } from "./fixtures.mjs";

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>' +
  '<fonts count="1"><font><sz val="11"/><name val="맑은 고딕"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs>' +
  '<dxfs count="3">' +
  '<dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>' +
  '<dxf><font><color rgb="FF006100"/></font><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>' +
  '<dxf><font><i/></font><numFmt numFmtId="165" formatCode="0.0&quot;점&quot;"/></dxf>' +
  "</dxfs></styleSheet>";

const build = (body, cf, extra = "") => {
  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>${body}</sheetData>${cf}${extra}</worksheet>`;
  const bytes = makeXlsx({
    sheets: [{ name: "S", xml: sheetXml }],
    parts: { "xl/styles.xml": STYLES },
    types: ['<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'],
  });
  const files = unzipSync(bytes);
  files["xl/_rels/workbook.xml.rels"] = strToU8(
    strFromU8(files["xl/_rels/workbook.xml.rels"]).replace("</Relationships>", '<Relationship Id="rId80" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
  );
  return zipSync(files);
};
const numbersColumn = (values, col = "A", start = 1) => values.map((value, i) => `<row r="${start + i}"><c r="${col}${start + i}"><v>${value}</v></c></row>`).join("");

test("조건부 서식: 크기 비교(cellIs)·수식(expression)·글 포함, priority와 stopIfTrue, dxf 모양", () => {
  const body =
    '<row r="1"><c r="A1"><v>95</v></c><c r="B1" t="inlineStr"><is><t>지각</t></is></c></row>' +
    '<row r="2"><c r="A2"><v>40</v></c><c r="B2" t="inlineStr"><is><t>출석</t></is></c></row>' +
    '<row r="3"><c r="A3"><v>70</v></c><c r="B3" t="inlineStr"><is><t>결석(병)</t></is></c></row>' +
    '<row r="4"><c r="A4"><v>50</v></c></row>';
  const cf =
    '<conditionalFormatting sqref="A1:A4"><cfRule type="cellIs" dxfId="0" priority="2" operator="lessThan"><formula>60</formula></cfRule>' +
    '<cfRule type="cellIs" dxfId="1" priority="1" operator="between" stopIfTrue="1"><formula>90</formula><formula>100</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="A1:B4"><cfRule type="expression" dxfId="2" priority="3"><formula>MOD(ROW(),2)=0</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="B1:B4"><cfRule type="containsText" dxfId="0" priority="4" operator="containsText" text="결석"><formula>NOT(ISERROR(SEARCH("결석",B1)))</formula></cfRule></conditionalFormatting>';
  const wb = openWorkbook(build(body, cf), "a.xlsx");
  const sheet = wb.worksheets[0];
  assert.deepEqual(readConditionalFormats(wb, sheet).map((rule) => rule.priority), [1, 2, 3, 4]);
  const styles = conditionalStyles(wb, sheet);
  const at = (address) => styles.get(cellKey(Number(address.slice(1)) - 1, address.charCodeAt(0) - 65));
  assert.deepEqual(at("A1"), { fill: "#C6EFCE", font: { color: "#006100" } }, "90~100은 초록, stopIfTrue라 다른 규칙을 보지 않는다");
  assert.deepEqual(at("A2"), { fill: "#FFC7CE", font: { bold: true, color: "#9C0006", italic: true }, numFmt: '0.0"점"' }, "60 미만 빨강 + 짝수 행 기울임·표시 형식 (색은 먼저 맞은 규칙)");
  assert.equal(at("A3"), undefined, "70은 아무 규칙에도 맞지 않는다");
  assert.deepEqual(at("A4"), { fill: "#FFC7CE", font: { bold: true, color: "#9C0006", italic: true }, numFmt: '0.0"점"' });
  assert.deepEqual(at("B3"), { fill: "#FFC7CE", font: { bold: true, color: "#9C0006" } }, "'결석'이 든 글");
  assert.deepEqual(at("B4"), { font: { italic: true }, numFmt: '0.0"점"' }, "빈 칸도 수식 조건이면 입는다");
  assert.equal(at("B1"), undefined);
});

test("조건부 서식: 상위·평균·중복, 빈 칸·오류, 날짜(이번 달)", () => {
  const body = numbersColumn([10, 50, 30, 50, 20]) + '<row r="6"><c r="B6"><f>1/0</f><v>#DIV/0!</v></c></row>' + `<row r="7"><c r="C7" s="1"><v>${dateToSerial(2026, 10, 9)}</v></c><c r="D7" s="1"><v>${dateToSerial(2026, 9, 30)}</v></c></row>`;
  const cf =
    '<conditionalFormatting sqref="A1:A5"><cfRule type="top10" dxfId="1" priority="1" rank="2"/></conditionalFormatting>' +
    '<conditionalFormatting sqref="A1:A5"><cfRule type="aboveAverage" dxfId="2" priority="2" aboveAverage="0"/></conditionalFormatting>' +
    '<conditionalFormatting sqref="A1:A5"><cfRule type="duplicateValues" dxfId="0" priority="3"/></conditionalFormatting>' +
    '<conditionalFormatting sqref="B5:B6"><cfRule type="containsErrors" dxfId="0" priority="4"/><cfRule type="containsBlanks" dxfId="1" priority="5"/></conditionalFormatting>' +
    '<conditionalFormatting sqref="C7:D7"><cfRule type="timePeriod" dxfId="1" priority="6" timePeriod="thisMonth"/></conditionalFormatting>';
  const wb = openWorkbook(build(body, cf), "a.xlsx");
  const styles = conditionalStyles(wb, wb.worksheets[0], { now: new Date(2026, 9, 13) });
  const fillAt = (row, col) => styles.get(cellKey(row, col))?.fill;
  assert.deepEqual([0, 1, 2, 3, 4].map((row) => fillAt(row, 0)), [undefined, "#C6EFCE", undefined, "#C6EFCE", undefined], "상위 2개(50·50, 같은 값은 함께)");
  assert.deepEqual([0, 1, 2, 3, 4].map((row) => !!styles.get(cellKey(row, 0))?.font?.italic), [true, false, true, false, true], "평균(32)보다 작은 10·30·20");
  assert.equal(styles.get(cellKey(1, 0)).font.bold, true, "중복 50은 굵게(빨강 글자)도 입는다");
  assert.equal(fillAt(5, 1), "#FFC7CE", "오류 칸");
  assert.equal(fillAt(4, 1), "#C6EFCE", "빈 칸");
  assert.equal(fillAt(6, 2), "#C6EFCE", "10월 9일은 이번 달");
  assert.equal(fillAt(6, 3), undefined, "9월 30일은 아님");
});

test("조건부 서식: 색조(2·3색)·데이터 막대(2007·2010 음수)·아이콘(3방향 화살표, 역순)", () => {
  const body = numbersColumn([0, 50, 100]) + numbersColumn([0, 25, 100], "B") + numbersColumn([-50, 0, 100], "C") + numbersColumn([10, 50, 90], "D");
  const cf =
    '<conditionalFormatting sqref="A1:A3"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="B1:B3"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="C1:C3"><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{AAAA0000-0000-0000-0000-000000000001}</x14:id></ext></extLst></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="D1:D3"><cfRule type="iconSet" priority="4"><iconSet iconSet="3Arrows" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>';
  const ext =
    '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
    '<x14:cfRule type="dataBar" id="{AAAA0000-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100" gradient="0" negativeBarColorSameAsPositive="0" axisPosition="automatic"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/></x14:dataBar></x14:cfRule>' +
    "<xm:sqref>C1:C3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
  const wb = openWorkbook(build(body, cf, ext), "a.xlsx");
  const styles = conditionalStyles(wb, wb.worksheets[0]);
  const get = (row, col) => styles.get(cellKey(row, col));
  assert.deepEqual([0, 1, 2].map((row) => get(row, 0).fill), ["#F8696B", "#FFEB84", "#63BE7B"]);
  assert.deepEqual([0, 1, 2].map((row) => Number(get(row, 1).bar.end.toFixed(3))), [0.1, 0.3, 0.9], "2007 막대는 10~90%");
  const negative = get(0, 2).bar;
  assert.equal(negative.color, "#FF0000");
  assert.ok(Math.abs(negative.axis - 1 / 3) < 1e-9 && negative.start === 0 && Math.abs(negative.end - 1 / 3) < 1e-9, "음수는 축 왼쪽");
  assert.equal(get(2, 2).bar.end, 1);
  assert.deepEqual([0, 1, 2].map((row) => get(row, 3).icon.shape), ["up", "side", "down"], "역순");
});

test("조건부 서식: 행을 넣고 값을 고쳐 저장해도 규칙은 그대로 남고(범위만 옮김), 고치지 않으면 바이트 그대로", () => {
  const body = '<row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>50</v></c></row><row r="2"><c r="A2"><v>70</v></c></row><row r="3"><c r="A3"><v>30</v></c></row>';
  const cf = '<conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>$B$1</formula></cfRule></conditionalFormatting>';
  const bytes = build(body, cf);
  const wb = openWorkbook(bytes, "a.xlsx");
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), []);
  runCommand(wb, "write_values", { start: "A3", values: [[80]] });
  runCommand(wb, "insert_rows", { before_row: 1, count: 1 });
  const saved = saveWorkbook(wb, "xlsx");
  const xml = strFromU8(unzipSync(saved)["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<conditionalFormatting sqref="A2:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>\$B\$2<\/formula><\/cfRule><\/conditionalFormatting>/);
  assert.equal(strFromU8(unzipSync(saved)["xl/styles.xml"]), STYLES, "dxf가 든 styles.xml은 그대로");
  const again = openWorkbook(saved, "a.xlsx");
  const styles = conditionalStyles(again, again.worksheets[0]);
  assert.deepEqual([1, 2, 3].map((row) => styles.get(cellKey(row, 0))?.fill), [undefined, "#FFC7CE", "#FFC7CE"], "B2(50)보다 큰 70·80 (행을 넣은 뒤에도)");
});

test("고침: 색조·상위 N은 그리는 곳과 상관없이 규칙 범위 전체로 세고, _xlfn. 함수 수식 조건도 계산한다", () => {
  const body = numbersColumn(Array.from({ length: 300 }, (_, i) => i + 1));
  const cf =
    '<conditionalFormatting sqref="A1:A300"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="B1:B300"><cfRule type="top10" dxfId="1" priority="2" rank="1"/></conditionalFormatting>' +
    '<conditionalFormatting sqref="C1"><cfRule type="expression" dxfId="0" priority="3"><formula>_xlfn.IFS(A1=1,TRUE)</formula></cfRule></conditionalFormatting>';
  const wb = openWorkbook(build(body + '', cf), "a.xlsx");
  const sheet = wb.worksheets[0];
  const small = conditionalStyles(wb, sheet, { limit: { bottom: 99, right: 5 } });
  const full = conditionalStyles(wb, sheet);
  assert.equal(small.get(cellKey(99, 0)).fill, full.get(cellKey(99, 0)).fill, "A100 색이 그리는 범위에 따라 바뀌지 않는다");
  assert.notEqual(small.get(cellKey(99, 0)).fill, "#FFFFFF", "A100은 최대(300)가 아니다");
  assert.equal(small.get(cellKey(0, 2))?.fill, "#FFC7CE", "_xlfn.IFS 조건");
});
