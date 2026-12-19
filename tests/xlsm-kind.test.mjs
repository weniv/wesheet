// xlsx와 xlsm 사이로 확장자만 바꿔 저장해도 본문 형식이 확장자와 맞는다 (엑셀은 어긋난 파일을 열지 않는다)
import assert from "node:assert/strict";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { makeXlsx } from "./fixtures.mjs";
import { hasMacros, openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { createSheetDoc } from "../desktop/renderer/lib/sheetDoc.js";

const VBA = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const sheets = [{ name: "시트1", xml: '<row r="1"><c r="A1"><v>1</v></c></row>' }];

/** 매크로가 든 xlsm */
const macroBook = () => {
  const files = unzipSync(makeXlsx({ sheets }));
  files["[Content_Types].xml"] = strToU8(
    strFromU8(files["[Content_Types].xml"])
      .replace("spreadsheetml.sheet.main+xml", "ms-excel.sheet.macroEnabled.main+xml")
      .replace("<Default Extension=\"xml\"", '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="xml"')
  );
  files["xl/_rels/workbook.xml.rels"] = strToU8(strFromU8(files["xl/_rels/workbook.xml.rels"]).replace("</Relationships>", `<Relationship Id="rId80" Type="${VBA}" Target="vbaProject.bin"/></Relationships>`));
  files["xl/vbaProject.bin"] = new Uint8Array([1, 2, 3, 4]);
  return zipSync(files);
};
const mainType = (bytes) => /PartName="\/xl\/workbook\.xml" ContentType="([^"]+)"/.exec(strFromU8(unzipSync(bytes)["[Content_Types].xml"]))[1];

test("xlsm을 xlsx로 저장하면 매크로 형식과 vbaProject를 버리고 다시 열린다", () => {
  const wb = openWorkbook(macroBook(), "a.xlsm");
  assert.equal(wb.kind, "xlsm");
  assert.equal(hasMacros(wb), true);
  const bytes = saveWorkbook(wb, "xlsx");
  assert.match(mainType(bytes), /sheet\.main\+xml$/);
  const files = unzipSync(bytes);
  assert.equal(files["xl/vbaProject.bin"], undefined);
  assert.doesNotMatch(strFromU8(files["xl/_rels/workbook.xml.rels"]), /vbaProject/);
  assert.doesNotMatch(strFromU8(files["[Content_Types].xml"]), /vbaProject\.bin|macroEnabled/);
  const reopened = openWorkbook(bytes, "a.xlsx");
  assert.equal(reopened.kind, "xlsx");
  assert.equal(hasMacros(reopened), false);
  // 원래 통합 문서는 그대로라 xlsm으로 다시 저장하면 매크로가 살아 있다
  const again = saveWorkbook(wb, "xlsm");
  assert.match(mainType(again), /macroEnabled/);
  assert.ok(unzipSync(again)["xl/vbaProject.bin"]);
});

test("xlsm으로 저장하는 xlsx는 매크로 없는 xlsm 형식이 되고, 그대로면 바이트가 같다", () => {
  const source = makeXlsx({ sheets });
  const wb = openWorkbook(source, "a.xlsx");
  const asXlsm = saveWorkbook(wb, "xlsm");
  assert.match(mainType(asXlsm), /macroEnabled/);
  assert.equal(openWorkbook(asXlsm, "a.xlsm").kind, "xlsm");
  assert.deepEqual(saveWorkbook(wb, "xlsx"), wb.toBytes());
  const macro = openWorkbook(macroBook(), "a.xlsm");
  assert.deepEqual(saveWorkbook(macro, "xlsm"), macro.toBytes());
});

test("화면 문서도 저장 확장자를 따라 형식을 고른다", () => {
  const doc = createSheetDoc({ bytes: macroBook(), fileName: "a.xlsm" });
  assert.equal(doc.hasMacros(), true);
  assert.match(mainType(doc.toBytes("xlsx")), /sheet\.main\+xml$/);
  assert.match(mainType(doc.toBytes("xlsm")), /macroEnabled/);
});

test("2차 R3: 묻지 않는 저장(AI)은 xlsm→xlsx일 때 매크로 손실을 거절하는 말을 낸다", () => {
  const doc = createSheetDoc({ bytes: macroBook(), fileName: "a.xlsm" });
  assert.match(doc.macroLossNotice("xlsx"), /매크로.*사라져요/);
  assert.equal(doc.macroLossNotice("xlsm"), "");
  assert.equal(doc.macroLossNotice("csv"), "");
  assert.equal(createSheetDoc({ bytes: macroBook(), fileName: "a.xlsm" }).macroLossNotice("xlsx") !== "", true);
});
