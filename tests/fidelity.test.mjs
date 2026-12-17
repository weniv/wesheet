// 실제 파일에서 본 꼴을 본뜬 시험 (내용은 지어낸 것): 고치지 않은 파트는 바이트 그대로, 큰 시트 빠르게 읽기,
// 구글 시트가 쓴 파일, 공유 글 수, 찾기 함수 색인, SUBTOTAL과 숨긴 행
import test from "node:test";
import assert from "node:assert/strict";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { NS, WS, makeXlsx, changedParts } from "./fixtures.mjs";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { recalculate } from "../desktop/xlsx/calc.js";

const run = (wb, name, args) => runCommand(wb, name, args, {});

test("고치지 않고 저장하면 모든 파트가 바이트 그대로 (TODAY·실수 끝자리·계산 값 없는 수식·공유 글 수가 달라도)", () => {
  const bytes = makeXlsx({
    calcChain: true,
    sst: ["이름", "합계"],
    sheets: [
      {
        name: "견적서",
        xml:
          '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><f>TODAY()</f><v>44000</v></c></row>' +
          '<row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>A2/7</f><v>0.4285714286</v></c></row>' +
          '<row r="3"><c r="A3"><v>2</v></c><c r="B3"><f>A3*A2</f></c></row>' +
          '<row r="4"><c r="A4" t="s"><v>1</v></c><c r="B4"><f>(A2*10% + A3*45%)</f><v>1.2</v></c></row>',
      },
      { name: "요약", xml: '<row r="1"><c r="A1"><f>SUM(견적서!A2:A3)</f><v>5</v></c></row>' },
    ],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  assert.equal(wb.sheet("견적서").value(2, 1), 6, "계산 값이 없는 수식도 계산한다");
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), []);
  // 한 칸을 고치면 그 시트와 그 영향을 받는 시트만 다시 쓴다
  run(wb, "write_values", { sheet: "견적서", start: "A3", values: [[4]] });
  const after = saveWorkbook(wb, "xlsx");
  assert.deepEqual(changedParts(bytes, after), ["[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/calcChain.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]);
  const sheet1 = strFromU8(unzipSync(after)["xl/worksheets/sheet1.xml"]);
  assert.match(sheet1, /<c r="B1"><f>TODAY\(\)<\/f><v>44000<\/v><\/c>/, "편집과 상관없는 TODAY는 파일 값 그대로");
  assert.match(sheet1, /<c r="B2"><f>A2\/7<\/f><v>0.4285714286<\/v><\/c>/, "편집과 상관없는 칸은 원래 글 그대로");
  assert.match(sheet1, /<c r="B3"><f>A3\*A2<\/f><v>12<\/v><\/c>/, "영향을 받은 칸은 새 값");
  assert.match(strFromU8(unzipSync(after)["xl/worksheets/sheet2.xml"]), /<v>7<\/v>/);
  // 되돌리면 다시 처음 값
  const undo = openWorkbook(bytes, "a.xlsx");
  const { tx } = run(undo, "write_values", { sheet: "견적서", start: "A3", values: [[4]] });
  undo.revert(tx);
  recalculate(undo);
  assert.match(strFromU8(unzipSync(saveWorkbook(undo, "xlsx"))["xl/worksheets/sheet2.xml"]), /<v>5<\/v>/);
});

test("공유 글 수(count)는 시트를 다시 쓸 때만, 엑셀처럼 t=\"s\" 칸 수로 고친다", () => {
  const bytes = makeXlsx({
    sst: ["가", "나"],
    sheets: [{ name: "S", xml: '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="inlineStr"><is><t>안</t></is></c></row>' }],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  run(wb, "write_values", { start: "D1", values: [["다"]] });
  const sst = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/sharedStrings.xml"]);
  assert.match(sst, /count="3" uniqueCount="3"/);
  assert.match(sst, /<si><t>다<\/t><\/si>/);
});

test("구글 시트가 쓴 파일: 오류 값을 글(t=\"str\")로 적어도 오류로 읽고, 고치지 않으면 그대로 둔다", () => {
  const bytes = makeXlsx({
    sheets: [
      {
        name: "시트1",
        xml:
          '<row r="1"><c r="A1"><v>0</v></c><c r="B1" t="str"><f>1/A1</f><v>#DIV/0!</v></c><c r="C1" t="str"><f>IFERROR(B1,"없음")</f><v>없음</v></c></row>' +
          '<row r="2"><c r="A2" t="str"><f>D9</f><v></v></c><c r="B2" t="str"><f>IFERROR(__xludf.DUMMYFUNCTION("UNIQUE(A1:A9)"),"가")</f><v>가</v></c></row>',
      },
    ],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  const sheet = wb.worksheets[0];
  assert.equal(sheet.value(0, 1).code, "#DIV/0!");
  assert.equal(sheet.value(0, 2), "없음");
  assert.equal(sheet.value(1, 1), "가", "구글 전용 함수는 파일에 있던 값");
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), []);
});

test("큰 시트를 빠르게 읽는 길: 접두사 붙은 요소, r 없는 행·칸, 글 칸, 주석, 공유 수식 — 고친 시트도 고치지 않은 칸은 원래 글 그대로", () => {
  const sheetXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetFormatPr defaultRowHeight="15"/><x:sheetData>' +
    '<x:row r="1" spans="1:3" x14ac:dyDescent="0.3"><x:c r="A1" t="inlineStr"><x:is><x:r><x:t>굵은 </x:t></x:r><x:r><x:t xml:space="preserve">글 </x:t></x:r></x:is></x:c><x:c t="b"><x:v>1</x:v></x:c><x:c r="C1" s="0"><x:v>1.5E-3</x:v></x:c></x:row>' +
    "<!-- 주석 -->" +
    '<x:row><x:c r="A2"><x:v>10</x:v></x:c><x:c r="B2"><x:f t="shared" ref="B2:B3" si="0">A2*2</x:f><x:v>20</x:v></x:c><x:c r="C2" t="str"><x:f>"a&amp;b"&amp;A2</x:f><x:v>a&amp;b10</x:v></x:c></x:row>' +
    '<x:row r="3" ht="20" customHeight="1"><x:c r="A3"><x:v>30</x:v></x:c><x:c r="B3"><x:f t="shared" si="0"/><x:v>60</x:v></x:c><x:c r="C3" t="e"><x:v>#N/A</x:v></x:c></x:row>' +
    '<x:row r="5"/></x:sheetData><x:mergeCells count="1"><x:mergeCell ref="A6:B6"/></x:mergeCells></x:worksheet>';
  const bytes = makeXlsx({ sheets: [{ name: "S", xml: sheetXml }] });
  const wb = openWorkbook(bytes, "a.xlsx");
  const sheet = wb.worksheets[0];
  assert.equal(sheet.value(0, 0), "굵은 글 ");
  assert.equal(sheet.value(0, 1), true, "r 없는 칸은 앞 칸 다음");
  assert.equal(sheet.value(0, 2), 0.0015);
  assert.equal(sheet.value(1, 0), 10, "r 없는 행은 앞 행 다음");
  assert.equal(sheet.cell(2, 1).f, "A3*2");
  assert.equal(sheet.value(1, 2), "a&b10");
  assert.equal(sheet.value(2, 2).code, "#N/A");
  assert.equal(sheet.meta.rows.get(2).ht, 20);
  assert.deepEqual(sheet.meta.merges, [{ top: 5, left: 0, bottom: 5, right: 1 }]);
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), []);
  run(wb, "write_values", { start: "A3", values: [[31]] });
  const xml = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/worksheets/sheet1.xml"]);
  assert.ok(xml.includes('<x:c r="A1" t="inlineStr"><x:is><x:r><x:t>굵은 </x:t></x:r><x:r><x:t xml:space="preserve">글 </x:t></x:r></x:is></x:c>'), "고치지 않은 칸은 원래 글");
  assert.ok(xml.includes('<x:c r="C2" t="str"><x:f>"a&amp;b"&amp;A2</x:f><x:v>a&amp;b10</x:v></x:c>'));
  assert.match(xml, /<x:c r="B3"><x:f t="shared" si="0"\/><x:v>62<\/x:v><\/x:c>/, "영향을 받은 칸은 값만 바꾼다");
  assert.equal(openWorkbook(saveWorkbook(wb, "xlsx"), "a.xlsx").worksheets[0].value(2, 1), 62);
});

test("찾기 함수 색인: 같은 표를 보는 VLOOKUP·MATCH·SUMIF·COUNTIFS 수천 개도 빠르고 값이 같다", () => {
  const rows = 4000;
  let data = "";
  for (let r = 1; r <= rows; r += 1) data += `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>K${r % 500}</t></is></c><c r="B${r}"><v>${r}</v></c><c r="C${r}" t="inlineStr"><is><t>${r % 3 === 0 ? "3" : "가"}</t></is></c></row>`;
  let calc = "";
  for (let r = 1; r <= 3000; r += 1) {
    calc += `<row r="${r}"><c r="A${r}"><f>VLOOKUP("k${r % 700}",데이터!A:B,2,FALSE)</f></c><c r="B${r}"><f>MATCH("K${r % 500}",데이터!A:A,0)</f></c>` + `<c r="C${r}"><f>SUMIF(데이터!A:A,"K${r % 500}",데이터!B:B)</f></c><c r="D${r}"><f>COUNTIFS(데이터!A:A,"K${r % 500}",데이터!C:C,3)</f></c></row>`;
  }
  const bytes = makeXlsx({ sheets: [{ name: "데이터", xml: data }, { name: "계산", xml: calc }] });
  const started = performance.now();
  const wb = openWorkbook(bytes, "a.xlsx");
  const elapsed = performance.now() - started;
  const sheet = wb.sheet("계산");
  assert.equal(sheet.value(0, 0), 1, "VLOOKUP은 대소문자를 가리지 않는다");
  assert.equal(sheet.value(699, 0), 500, "K0은 500행에 처음 나온다");
  assert.equal(sheet.value(599, 0).code, "#N/A", "K600은 없다");
  assert.equal(sheet.value(1, 1), 2);
  // K2는 2, 502, 1002, … 3502 (8개)
  assert.equal(sheet.value(1, 2), [2, 502, 1002, 1502, 2002, 2502, 3002, 3502].reduce((a, b) => a + b, 0));
  // 그 가운데 3의 배수 행만 C가 "3" (글이지만 숫자 조건 3에 맞는다)
  assert.equal(sheet.value(1, 3), [2, 502, 1002, 1502, 2002, 2502, 3002, 3502].filter((r) => r % 3 === 0).length);
  assert.ok(elapsed < 8000, `${Math.round(elapsed)}ms`);
});

test("SUBTOTAL: 안쪽 SUBTOTAL은 빼고, 자동 필터로 거른 행은 늘, 숨긴 행은 101~111에서 뺀다", () => {
  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>` +
    '<row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>10</v></c></row><row r="3"><c r="A3"><v>100</v></c></row>' +
    '<row r="4"><c r="A4"><f>SUBTOTAL(9,A1:A3)</f></c></row>' +
    '<row r="5"><c r="A5"><f>SUBTOTAL(9,A1:A4)</f></c><c r="B5"><f>SUBTOTAL(109,A1:A4)</f></c><c r="C5"><f>SUM(A1:A4)</f></c></row>' +
    '<row r="7"><c r="D7"><v>0</v></c></row><row r="8"><c r="D8"><v>5</v></c></row><row r="9" hidden="1"><c r="D9"><v>50</v></c></row><row r="10"><c r="D10"><v>500</v></c></row>' +
    '<row r="11"><c r="D11"><f>SUBTOTAL(9,D8:D10)</f></c><c r="E11"><f>SUBTOTAL(3,D8:D10)</f></c></row>' +
    '</sheetData><autoFilter ref="D7:D10"/></worksheet>';
  const wb = openWorkbook(makeXlsx({ sheets: [{ name: "S", xml: sheetXml }] }), "a.xlsx");
  const sheet = wb.worksheets[0];
  assert.equal(sheet.value(3, 0), 111);
  assert.equal(sheet.value(4, 0), 111, "안쪽 SUBTOTAL은 빼고 센다");
  assert.equal(sheet.value(4, 1), 101, "109는 숨긴 행을 뺀다");
  assert.equal(sheet.value(4, 2), 222);
  assert.equal(sheet.value(10, 3), 505, "자동 필터로 거른 행은 9에서도 뺀다");
  assert.equal(sheet.value(10, 4), 2);
});

test("글의 줄 끝과 _xHHHH_: XML의 CRLF는 LF로, _x000D_는 CR로 읽고, 제어 문자는 _xHHHH_로 써서 엑셀이 여는 파일을 만든다", () => {
  const bytes = makeXlsx({
    sst: ["주소\r\n2층", "줄_x000D_\n바꿈", "글자 _x005F_x0041_ 그대로"],
    sheets: [{ name: "S", xml: '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1"><f>LEN(A1)</f><v>5</v></c></row>' }],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  const sheet = wb.worksheets[0];
  assert.equal(sheet.value(0, 0), "주소\n2층", "XML 줄 끝 규칙: CRLF는 LF");
  assert.equal(sheet.value(0, 3), 5);
  assert.equal(sheet.value(0, 1), "줄\r\n바꿈");
  assert.equal(sheet.value(0, 2), "글자 _x0041_ 그대로");
  // Word에서 붙여 넣은 줄바꿈(\x0B)·CR은 그대로 쓰면 XML이 깨진다
  run(wb, "write_values", { start: "A2", values: [["가\x0B나", "다\r\n라", "_x0041_"]] });
  run(wb, "write_formulas", { cells: [{ cell: "D2", formula: '="마"&CHAR(11)&"바"' }] });
  const files = unzipSync(saveWorkbook(wb, "xlsx"));
  const sst = strFromU8(files["xl/sharedStrings.xml"]);
  assert.match(sst, /가_x000B_나/);
  assert.match(sst, /다_x000D_\n라/);
  assert.match(sst, /_x005F_x0041_/);
  assert.match(strFromU8(files["xl/worksheets/sheet1.xml"]), /<v>마_x000B_바<\/v>/);
  const again = openWorkbook(saveWorkbook(wb, "xlsx"), "a.xlsx").worksheets[0];
  assert.deepEqual([again.value(1, 0), again.value(1, 1), again.value(1, 2), again.value(1, 3)], ["가\x0B나", "다\r\n라", "_x0041_", "마\x0B바"]);
});

test("행을 넣어 참조만 옮겨진 수식은, 이 앱이 모르는 함수를 써도 #NAME?이 아니라 파일 값을 보인다", () => {
  const bytes = makeXlsx({ sheets: [{ name: "S", xml: '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>FOOBAR(A1)</f><v>42</v></c></row>' }] });
  const wb = openWorkbook(bytes, "a.xlsx");
  run(wb, "insert_rows", { before_row: 1, count: 1 });
  assert.equal(wb.worksheets[0].cell(1, 1).f, "FOOBAR(A2)");
  assert.equal(wb.worksheets[0].value(1, 1), 42);
  run(wb, "write_formulas", { cells: [{ cell: "C2", formula: "=FOOBAR(A2)" }] });
  assert.equal(wb.worksheets[0].value(1, 2).code, "#NAME?", "새로 쓴 수식은 계산하지 못한다고 알린다");
});

test("한 칸 32,767자 한도: 넘는 글은 쓰지 않고 알린다, CSV로 연 긴 글은 저장할 때 잘라 엑셀이 여는 파일을 만든다", () => {
  const wb = openWorkbook(makeXlsx({ sheets: [{ name: "S", xml: "" }] }), "a.xlsx");
  assert.throws(() => run(wb, "write_values", { start: "A1", values: [["가".repeat(40000)]] }), /32,767자/);
  const csv = openWorkbook(new TextEncoder().encode(`a,${"나".repeat(40000)}\n`), "a.csv");
  const sst = strFromU8(unzipSync(saveWorkbook(csv, "xlsx"))["xl/sharedStrings.xml"]);
  assert.ok(sst.includes("나".repeat(32767)) && !sst.includes("나".repeat(32768)));
  assert.equal(csv.worksheets[0].value(0, 1).length, 40000, "CSV로 다시 저장하면 그대로");
});

test("파일에서 _xlfn. 을 달고 읽은 함수는 (이 앱이 모르는 함수라도) 참조를 옮겨 다시 쓸 때 접두사를 지킨다", () => {
  const bytes = makeXlsx({ sheets: [{ name: "S", xml: '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>_xlfn.FUTUREFN(A1)+_xlfn._xlws.SORT(A1:A3)</f><v>1</v></c></row>' }] });
  const wb = openWorkbook(bytes, "a.xlsx");
  assert.equal(wb.worksheets[0].cell(0, 1).f, "FUTUREFN(A1)+SORT(A1:A3)", "화면에는 접두사 없이");
  run(wb, "insert_rows", { before_row: 1, count: 1 });
  const xml = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<f>_xlfn\.FUTUREFN\(A2\)\+_xlfn\._xlws\.SORT\(A2:A4\)<\/f>/);
});

/** 다른 시트 목록을 쓰는 드롭다운(x14 데이터 유효성)·데이터 막대(x14 조건부 서식)·피벗 원본·하이퍼링크 위치가 든 파일 */
const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const extensionBook = () =>
  makeXlsx({
    sheets: [
      {
        name: "입력",
        xml:
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS} ${X14}><sheetData>` +
          '<row r="1"><c r="A1"><v>1</v></c></row><row r="4"><c r="E4"><v>0</v></c><c r="G4"><v>5</v></c></row></sheetData>' +
          '<conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="2"><formula>A1&gt;코드!$A$1</formula></cfRule></conditionalFormatting>' +
          '<hyperlinks><hyperlink ref="A1" location="코드!A2" display="코드로"/></hyperlinks>' +
          '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="2" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
          '<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>코드!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>E4</xm:sqref></x14:dataValidation>' +
          '<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>코드!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>F2</xm:sqref></x14:dataValidation>' +
          "</x14:dataValidations></ext>" +
          '<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
          '<x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule>' +
          "<xm:sqref>G2:G6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>" +
          '<ext uri="{7523E5D3-25F3-A5E0-1632-64F254C22452}"><mx:PLV xmlns:mx="http://schemas.microsoft.com/office/mac/excel/2008/main" Mode="0" OnePage="0" WScale="0"/></ext></extLst></worksheet>',
      },
      { name: "코드", xml: '<row r="1"><c r="A1"><v>3</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>가</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>나</t></is></c></row>' },
    ],
    workbookExtra: '<pivotCaches><pivotCache cacheId="1" r:id="rId80"/></pivotCaches>',
    parts: {
      "xl/pivotCache/pivotCacheDefinition1.xml":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="0"><cacheSource type="worksheet"><worksheetSource ref="A1:A3" sheet="코드"/></cacheSource><cacheFields count="1"><cacheField name="x" numFmtId="0"/></cacheFields></pivotCacheDefinition>',
    },
    types: ['<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>'],
  });
const withPivotRel = (bytes) => {
  const files = unzipSync(bytes);
  const rels = strFromU8(files["xl/_rels/workbook.xml.rels"]).replace(
    "</Relationships>",
    '<Relationship Id="rId80" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>'
  );
  files["xl/_rels/workbook.xml.rels"] = strToU8(rels);
  return zipSync(files);
};

test("행을 넣고 지우면 엑셀 2010 확장(드롭다운·데이터 막대)의 자리와 다른 시트를 가리키는 목록 수식도 옮긴다 (다른 확장은 그대로)", () => {
  const wb = openWorkbook(withPivotRel(extensionBook()), "a.xlsx");
  run(wb, "insert_rows", { sheet: "입력", before_row: 3, count: 2 });
  let xml = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<xm:f>코드!\$A\$2:\$A\$4<\/xm:f><\/x14:formula1><xm:sqref>E6<\/xm:sqref>/, "드롭다운은 E4 → E6");
  assert.match(xml, /<xm:sqref>F2<\/xm:sqref>/, "넣은 자리 위는 그대로");
  assert.match(xml, /<xm:sqref>G2:G8<\/xm:sqref>/, "데이터 막대는 G2:G6 → G2:G8");
  assert.match(xml, /<mx:PLV [^>]*\/>/, "모르는 확장은 그대로");
  // 목록이 있는 시트에 행을 넣으면 목록 수식이 따라간다
  run(wb, "insert_rows", { sheet: "코드", before_row: 1, count: 1 });
  xml = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<xm:f>코드!\$A\$3:\$A\$5<\/xm:f><\/x14:formula1><xm:sqref>E6<\/xm:sqref>/);
  assert.match(xml, /<formula>A1&gt;코드!\$A\$2<\/formula>/);
  // F2 드롭다운이 든 행을 지우면 그 규칙만 빠지고 묶음 수가 준다
  run(wb, "delete_rows", { sheet: "입력", from: 2, to: 2 });
  xml = strFromU8(unzipSync(saveWorkbook(wb, "xlsx"))["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<x14:dataValidations count="1"/);
  assert.doesNotMatch(xml, /<xm:sqref>F2<\/xm:sqref>/);
  assert.match(xml, /<xm:sqref>E5<\/xm:sqref>/);
});

test("시트 이름을 바꾸면 조건부 서식·드롭다운(x14)·하이퍼링크 위치·피벗 원본의 시트 이름도 바꾼다", () => {
  const wb = openWorkbook(withPivotRel(extensionBook()), "a.xlsx");
  run(wb, "rename_sheet", { sheet: "코드", name: "코드 목록" });
  const files = unzipSync(saveWorkbook(wb, "xlsx"));
  const xml = strFromU8(files["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<xm:f>'코드 목록'!\$A\$2:\$A\$4<\/xm:f>/);
  assert.match(xml, /<formula>A1&gt;'코드 목록'!\$A\$1<\/formula>/);
  assert.match(xml, /location="'코드 목록'!A2"/);
  assert.match(strFromU8(files["xl/pivotCache/pivotCacheDefinition1.xml"]), /sheet="코드 목록"/);
  // 되돌리면 모두 처음대로
  const again = openWorkbook(withPivotRel(extensionBook()), "a.xlsx");
  const { tx } = run(again, "rename_sheet", { sheet: "코드", name: "코드 목록" });
  again.revert(tx);
  const back = unzipSync(saveWorkbook(again, "xlsx"));
  assert.match(strFromU8(back["xl/worksheets/sheet1.xml"]), /<xm:f>코드!\$A\$2:\$A\$4<\/xm:f>/);
  assert.match(strFromU8(back["xl/pivotCache/pivotCacheDefinition1.xml"]), /sheet="코드"/);
});

test("시트를 지우면 그 시트만 쓰던 그림·메모와 관계 파일도 빼고, 새 시트가 옛 관계를 물려받지 않는다", () => {
  const bytes = makeXlsx({
    sheets: [
      { name: "남길", xml: '<row r="1"><c r="A1"><v>1</v></c></row>' },
      { name: "지울", xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>` },
    ],
    parts: {
      "xl/worksheets/_rels/sheet2.xml.rels":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>',
      "xl/drawings/drawing1.xml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
      "xl/comments1.xml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>가</author></authors><commentList/></comments>',
    },
    types: [
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
      '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
    ],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  run(wb, "delete_sheet", { sheet: "지울" });
  run(wb, "add_sheet", { name: "새 시트" });
  const files = unzipSync(saveWorkbook(wb, "xlsx"));
  assert.equal(files["xl/drawings/drawing1.xml"], undefined);
  assert.equal(files["xl/comments1.xml"], undefined);
  assert.equal(files["xl/worksheets/_rels/sheet2.xml.rels"], undefined, "새 시트(sheet2.xml)가 옛 관계를 물려받지 않는다");
  assert.doesNotMatch(strFromU8(files["[Content_Types].xml"]), /drawing1|comments1/);
  assert.ok(files["xl/worksheets/sheet2.xml"], "새 시트");
  // 되돌리면 파트가 돌아온다
  const again = openWorkbook(bytes, "a.xlsx");
  const { tx } = run(again, "delete_sheet", { sheet: "지울" });
  again.revert(tx);
  const back = unzipSync(saveWorkbook(again, "xlsx"));
  assert.ok(back["xl/drawings/drawing1.xml"] && back["xl/worksheets/_rels/sheet2.xml.rels"]);
});

test("표(Table) 참조를 계산한다: [#This Row]·[@열]·열 하나·열 범위·#Headers·#All·#Totals, 값을 고치면 계산 열과 합계가 따라온다", () => {
  const row = (r, cells) => `<row r="${r}">${cells}</row>`;
  const text = (ref, value) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
  const num = (ref, value) => `<c r="${ref}"><v>${value}</v></c>`;
  const formula = (ref, f, cached) => `<c r="${ref}"><f>${f}</f><v>${cached}</v></c>`;
  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>` +
    row(1, text("A1", "품목") + text("B1", "수량") + text("C1", "단가") + text("D1", "금액")) +
    row(2, text("A2", "강의") + num("B2", 2) + num("C2", 100) + formula("D2", "표1[[#This Row],[수량]]*표1[[#This Row],[단가]]", 200)) +
    row(3, text("A3", "자료") + num("B3", 3) + num("C3", 10) + formula("D3", "[@수량]*[@[단가]]", 30)) +
    row(4, text("A4", "합계") + formula("D4", "SUBTOTAL(109,표1[금액])", 230)) +
    row(6, formula("A6", "SUM(표1[[수량]:[단가]])", 115) + formula("B6", "COUNTA(표1[#Headers])", 4) + formula("C6", "ROWS(표1[#All])", 4) + formula("D6", "표1[[#Totals],[금액]]", 230) + formula("E6", "SUM(없는표[금액])", 9)) +
    '</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>';
  const bytes = makeXlsx({
    sheets: [{ name: "견적", xml: sheetXml }],
    parts: {
      "xl/worksheets/_rels/sheet1.xml.rels":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      "xl/tables/table1.xml":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="표1" displayName="표1" ref="A1:D4" totalsRowCount="1">' +
        '<autoFilter ref="A1:D3"/><tableColumns count="4"><tableColumn id="1" name="품목" totalsRowLabel="합계"/><tableColumn id="2" name="수량"/><tableColumn id="3" name="단가"/>' +
        '<tableColumn id="4" name="금액" totalsRowFunction="sum"><calculatedColumnFormula>표1[[#This Row],[수량]]*표1[[#This Row],[단가]]</calculatedColumnFormula></tableColumn></tableColumns></table>',
    },
    types: ['<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  const sheet = wb.worksheets[0];
  assert.deepEqual([sheet.value(5, 0), sheet.value(5, 1), sheet.value(5, 2), sheet.value(5, 3), sheet.value(5, 4)], [115, 4, 4, 230, 9], "없는 표를 가리키면 파일 값");
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), [], "값이 같으니 고치지 않은 파일은 그대로");
  run(wb, "write_values", { start: "B3", values: [[5]] });
  assert.equal(sheet.value(2, 3), 50, "[@수량]*[@[단가]]");
  assert.equal(sheet.value(3, 3), 250, "SUBTOTAL(109,표1[금액])");
  assert.equal(sheet.value(5, 0), 117);
  assert.equal(sheet.value(5, 3), 250, "#Totals");
  // 표 안에 행을 넣으면 표 범위가 늘고 참조가 따라온다
  run(wb, "insert_rows", { before_row: 3, count: 1 });
  run(wb, "write_values", { start: "A3", values: [["추가", 1, 1000]] });
  run(wb, "write_formulas", { cells: [{ cell: "D3", formula: "=[@수량]*[@단가]" }] });
  assert.equal(sheet.value(4, 3), 1250);
});

test("이름만 엑셀인 파일(한셀·HTML)은 무엇인지 알려 준다", () => {
  const hcell = new Uint8Array([..."HCellShareFileInfo"].flatMap((ch) => [ch.charCodeAt(0), 0]));
  assert.throws(() => openWorkbook(hcell, "a.xlsx"), /한셀/);
  assert.throws(() => openWorkbook(new TextEncoder().encode("<html><table><tr><td>1</td></tr></table></html>"), "a.xlsx"), /HTML/);
});
