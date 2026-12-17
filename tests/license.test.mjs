// 배포 패키지 라이선스 검사 (scripts/third-party-notices.mjs)와 엑셀 새 함수 접두사(_xlfn.)
import test from "node:test";
import assert from "node:assert/strict";
import { strFromU8, unzipSync } from "fflate";
import { checkLicense } from "../scripts/third-party-notices.mjs";
import { fromFileFormula, toFileFormula } from "../desktop/xlsx/formula/transform.js";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { openWorkbook } from "../desktop/xlsx/io.js";

test("라이선스: 허락하는 것과 막는 것", () => {
  for (const ok of ["MIT", "ISC", "Apache-2.0", "BSD-3-Clause", "(MIT OR Apache-2.0)", "MIT AND ISC"]) assert.equal(checkLicense(ok).ok, true, ok);
  for (const bad of ["GPL-3.0", "AGPL-3.0-only", "LGPL-2.1", "(MIT OR GPL-3.0)", "SSPL-1.0", "CC-BY-NC-4.0", "", undefined, "SEE LICENSE IN LICENSE", "MIT AND GPL-2.0"]) {
    assert.equal(checkLicense(bad).ok, false, String(bad));
  }
});

test("새 함수는 파일에 _xlfn. 을 붙여 쓰고, 읽을 때는 뗀다", () => {
  assert.equal(toFileFormula('IFS(A1>1,"a",TRUE,"b")'), '_xlfn.IFS(A1>1,"a",TRUE,"b")');
  assert.equal(toFileFormula("SUM(A1:A3)+XLOOKUP(1,B:B,C:C)"), "SUM(A1:A3)+_xlfn.XLOOKUP(1,B:B,C:C)");
  assert.equal(toFileFormula("FILTER(A1:A3,B1:B3>1)"), "_xlfn._xlws.FILTER(A1:A3,B1:B3>1)");
  assert.equal(toFileFormula('"IFS(" & A1'), '"IFS(" & A1', "글자 안은 그대로");
  assert.equal(fromFileFormula("_xlfn.TEXTJOIN(\",\",TRUE,A1:A3)"), 'TEXTJOIN(",",TRUE,A1:A3)');
  const wb = createBlankWorkbook();
  runCommand(wb, "write_values", { start: "A1", values: [[1], [2]] });
  runCommand(wb, "write_formulas", { cells: [{ cell: "B1", formula: "=VAR.P(A1:A2)" }] });
  const xml = strFromU8(unzipSync(wb.toBytes())["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /<f>_xlfn\.VAR\.P\(A1:A2\)<\/f>/);
  const again = openWorkbook(wb.toBytes(), "a.xlsx");
  assert.equal(again.worksheets[0].cell(0, 1).f, "VAR.P(A1:A2)");
  assert.equal(again.worksheets[0].value(0, 1), 0.25);
});
