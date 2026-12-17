// 자동 필터 (xlsx/filter.js): 켜기·끄기, 값 고르기, 엑셀이 만든 조건 다시 걸기, 표 필터, 열 넣기, 되돌리기, 바이트 그대로
import test from "node:test";
import assert from "node:assert/strict";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { recalculate } from "../desktop/xlsx/calc.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { shiftCells } from "../desktop/xlsx/structure.js";
import { clearRange, fillRange, pasteCells, sortRange, writeFormulas } from "../desktop/xlsx/ops.js";
import {
  clearFilters, columnChoices, criteriaFromChoices, filterAt, filterHosts, readFilter, reapplyFilters, removeAutoFilter, setAutoFilter, setColumnFilter, sortFilterRange, visibleRowSegments,
} from "../desktop/xlsx/filter.js";
import { NS, changedParts, makeXlsx } from "./fixtures.mjs";

const edit = (wb, change) => {
  wb.begin("t");
  const result = change();
  const tx = wb.commit();
  recalculate(wb);
  return { result, tx };
};
const hiddenRows = (sheet) => [...sheet.meta.rows.entries()].filter(([, meta]) => meta.hidden).map(([row]) => row + 1).sort((a, b) => a - b);
const part = (bytes, name) => strFromU8(unzipSync(bytes)[name]);

const sample = () => {
  const wb = createBlankWorkbook();
  runCommand(wb, "write_values", {
    start: "A1",
    values: [["이름", "부서", "점수"], ["김하늘", "교육", 90], ["이바다", "개발", 75], ["박들판", "교육", 82], ["최구름", "영업", 60], ["정바람", null, 70]],
  });
  recalculate(wb);
  return wb;
};

test("자동 필터: 칸 하나에서 켜면 둘러싼 표 전체, 값 고르기로 행을 숨기고 저장해도 남는다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  const { result } = edit(wb, () => setAutoFilter(wb, sheet, { top: 2, left: 1, bottom: 2, right: 1 }));
  assert.deepEqual(result.range, { top: 0, left: 0, bottom: 5, right: 2 });
  assert.deepEqual(filterHosts(wb, sheet).map((host) => host.id), ["sheet"]);
  assert.equal(filterAt(wb, sheet, 0, 1)?.id, "sheet");
  assert.equal(filterAt(wb, sheet, 7, 1), null);

  // 부서: 교육만 (빈 칸도 빼고)
  const choices = columnChoices(wb, sheet, "sheet", 1);
  assert.deepEqual(choices.items.map((item) => [item.text, item.count, item.checked]), [["개발", 1, true], ["교육", 2, true], ["영업", 1, true]]);
  assert.deepEqual(choices.blank, { count: 1, checked: true });
  const picked = choices.items.map((item) => ({ ...item, checked: item.text === "교육" }));
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, criteriaFromChoices(picked, { ...choices.blank, checked: false })));
  assert.deepEqual(hiddenRows(sheet), [3, 5, 6]);
  // 메뉴에 지금 조건이 체크로 보인다
  assert.deepEqual(columnChoices(wb, sheet, "sheet", 1).items.filter((item) => item.checked).map((item) => item.text), ["교육"]);

  const saved = saveWorkbook(wb, "xlsx");
  const xml = part(saved, "xl/worksheets/sheet1.xml");
  assert.match(xml, /<autoFilter ref="A1:C6"><filterColumn colId="1"><filters><filter val="교육"\/><\/filters><\/filterColumn><\/autoFilter>/);
  assert.match(xml, /<sheetPr[^>]*filterMode="1"/);
  assert.match(xml, /<row r="3"[^>]*hidden="1"/);
  assert.match(part(saved, "xl/workbook.xml"), /<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Sheet1!\$A\$1:\$C\$6<\/definedName>/);

  const again = openWorkbook(saved, "a.xlsx");
  const reread = readFilter(again, again.worksheets[0], filterHosts(again, again.worksheets[0])[0]);
  assert.deepEqual(reread.columns.get(1), { kind: "values", values: ["교육"], dates: [], blank: false, hiddenButton: false });
  assert.deepEqual(hiddenRows(again.worksheets[0]), [3, 5, 6]);
});

test("자동 필터: 두 열 조건은 함께 맞아야 보이고, 조건 지우기·필터 끄기는 행을 모두 보인다. 되돌리기도 된다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, () => setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 0, right: 0 }));
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육", "개발"], blank: false }));
  const { tx } = edit(wb, () => setColumnFilter(wb, sheet, "sheet", 2, { kind: "custom", items: [{ operator: "greaterThanOrEqual", val: "80" }] }));
  assert.deepEqual(hiddenRows(sheet), [3, 5, 6], "개발 75점은 점수 조건에 걸린다");
  wb.revert(tx);
  assert.deepEqual(hiddenRows(sheet), [5, 6], "되돌리면 앞 조건만");
  assert.equal(readFilter(wb, sheet, filterHosts(wb, sheet)[0]).columns.has(2), false);
  edit(wb, () => clearFilters(wb, sheet, "sheet"));
  assert.deepEqual(hiddenRows(sheet), []);
  assert.equal(readFilter(wb, sheet, filterHosts(wb, sheet)[0]).columns.size, 0);
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["영업"], blank: true }));
  assert.deepEqual(hiddenRows(sheet), [2, 3, 4]);
  edit(wb, () => removeAutoFilter(wb, sheet));
  assert.deepEqual(hiddenRows(sheet), []);
  assert.deepEqual(filterHosts(wb, sheet), []);
  const saved = saveWorkbook(wb, "xlsx");
  assert.doesNotMatch(part(saved, "xl/worksheets/sheet1.xml"), /autoFilter|filterMode/);
  assert.doesNotMatch(part(saved, "xl/workbook.xml"), /_FilterDatabase/);
  assert.throws(() => edit(wb, () => setAutoFilter(wb, sheet, { top: 10, left: 10, bottom: 10, right: 10 })), /빈 칸/);
});

test("자동 필터: 엑셀이 만든 조건(사용자 지정·상위 10·평균·날짜)을 다시 걸고, 아래에 더한 행까지 범위를 늘린다", () => {
  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>` +
    '<row r="1"><c r="A1" t="inlineStr"><is><t>품목</t></is></c><c r="B1" t="inlineStr"><is><t>수량</t></is></c><c r="C1" t="inlineStr"><is><t>날짜</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>사과</t></is></c><c r="B2"><v>5</v></c><c r="C2" s="1"><v>46300</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>배</t></is></c><c r="B3"><v>50</v></c><c r="C3" s="1"><v>46301</v></c></row>' +
    '<row r="4"><c r="A4" t="inlineStr"><is><t>사과즙</t></is></c><c r="B4"><v>20</v></c><c r="C4" s="1"><v>46331</v></c></row>' +
    '<row r="5"><c r="A5" t="inlineStr"><is><t>감</t></is></c><c r="B5"><v>8</v></c><c r="C5" s="1"><v>46300</v></c></row>' +
    "</sheetData>" +
    '<autoFilter ref="A1:C4"><filterColumn colId="0"><customFilters><customFilter val="사과*"/></customFilters></filterColumn></autoFilter></worksheet>';
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`;
  const bytes = makeXlsx({
    sheets: [{ name: "S", xml: sheetXml }],
    parts: { "xl/styles.xml": styles },
    types: ['<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'],
  });
  // styles 관계를 더한다
  const files = unzipSync(bytes);
  const rels = strFromU8(files["xl/_rels/workbook.xml.rels"]).replace("</Relationships>", '<Relationship Id="rId80" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  files["xl/_rels/workbook.xml.rels"] = strToU8(rels);
  const wb = openWorkbook(zipSync(files), "a.xlsx");
  const sheet = wb.worksheets[0];
  edit(wb, () => reapplyFilters(wb, sheet));
  assert.deepEqual(hiddenRows(sheet), [3, 5], "사과* 무늬, 범위가 5행까지 늘어난다");
  assert.equal(filterHosts(wb, sheet)[0].range.bottom, 4);
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 0, null));
  assert.deepEqual(hiddenRows(sheet), []);
  // 상위 2개
  const top = (xmlText) => {
    const root = wb.touchSheetXml(sheet).root;
    const node = root.children.find((item) => item.name === "autoFilter");
    node.children = [{ name: "filterColumn", attrs: { colId: "1" }, children: [xmlText] }];
  };
  edit(wb, () => {
    top({ name: "top10", attrs: { val: "2" }, children: [] });
    reapplyFilters(wb, sheet);
  });
  assert.deepEqual(hiddenRows(sheet), [2, 5], "50·20만");
  edit(wb, () => {
    top({ name: "dynamicFilter", attrs: { type: "belowAverage" }, children: [] });
    reapplyFilters(wb, sheet);
  });
  assert.deepEqual(hiddenRows(sheet), [3], "평균 20.75보다 작은 것");
  // 날짜: 2026년 10월 (46300=2026-10-05, 46331=2026-11-05)
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, null));
  const dates = columnChoices(wb, sheet, "sheet", 2);
  assert.deepEqual(dates.items.map((item) => item.text), ["2026-10-05", "2026-10-06", "2026-11-05"]);
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 2, criteriaFromChoices(dates.items.map((item) => ({ ...item, checked: item.date.month === 10 })), null)));
  assert.deepEqual(hiddenRows(sheet), [4]);
  assert.match(part(saveWorkbook(wb, "xlsx"), "xl/worksheets/sheet1.xml"), /<dateGroupItem year="2026" month="10" day="5" dateTimeGrouping="day"\/>/);
});

test("자동 필터: 정렬하면 다시 거르고, 열을 넣고 지우면 조건 열(colId)도 옮긴다. SUBTOTAL은 거른 행을 뺀다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, () => {
    writeFormulas(wb, sheet, [{ row: 7, col: 2, formula: "=SUBTOTAL(9,C2:C6)" }]);
    setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 5, right: 2 });
  });
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육"], blank: false }));
  assert.equal(sheet.value(7, 2), 172, "교육 90+82만 더한다");
  edit(wb, () => sortFilterRange(wb, sheet, "sheet", 2, true, sortRange));
  // 거른(숨은) 행은 제자리에 두고 보이는 행끼리만 정렬한다 (숨은 내용이 드러나거나 보이던 행이 숨지 않게)
  assert.deepEqual([1, 2, 3, 4, 5].map((row) => sheet.value(row, 2)), [90, 75, 82, 60, 70]);
  assert.deepEqual(hiddenRows(sheet), [3, 5, 6], "정렬한 뒤에도 교육 행만 보인다");
  edit(wb, () => sortFilterRange(wb, sheet, "sheet", 2, false, sortRange));
  assert.deepEqual([1, 3].map((row) => sheet.value(row, 2)), [82, 90], "보이는 행끼리 오름차순");
  edit(wb, () => shiftCells(wb, sheet, { axis: "col", at: 1, count: 1 }));
  const host = filterHosts(wb, sheet)[0];
  assert.deepEqual(host.range, { top: 0, left: 0, bottom: 5, right: 3 });
  assert.deepEqual([...readFilter(wb, sheet, host).columns.keys()], [2], "부서 열이 C로 옮겨 갔다");
  edit(wb, () => shiftCells(wb, sheet, { axis: "col", at: 2, count: -1 }));
  assert.equal(readFilter(wb, sheet, filterHosts(wb, sheet)[0]).columns.size, 0, "조건 열을 지우면 조건도 빠진다");
});

test("자동 필터: 표(Table)의 머리글 필터, 시트 필터는 표 안에서 켜지 않는다", () => {
  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>` +
    '<row r="1"><c r="A1" t="inlineStr"><is><t>품목</t></is></c><c r="B1" t="inlineStr"><is><t>수량</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>펜</t></is></c><c r="B2"><v>3</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>공책</t></is></c><c r="B3"><v>5</v></c></row>' +
    '</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>';
  const bytes = makeXlsx({
    sheets: [{ name: "S", xml: sheetXml }],
    parts: {
      "xl/worksheets/_rels/sheet1.xml.rels":
        '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      "xl/tables/table1.xml":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="표1" displayName="표1" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="품목"/><tableColumn id="2" name="수량"/></tableColumns></table>',
    },
    types: ['<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'],
  });
  const wb = openWorkbook(bytes, "a.xlsx");
  const sheet = wb.worksheets[0];
  const [host] = filterHosts(wb, sheet);
  assert.equal(host.kind, "table");
  assert.equal(host.name, "표1");
  assert.throws(() => edit(wb, () => setAutoFilter(wb, sheet, { top: 1, left: 0, bottom: 1, right: 0 })), /표 '표1' 안/);
  wb.tx = null;
  edit(wb, () => setColumnFilter(wb, sheet, host.id, 0, { kind: "values", values: ["공책"], blank: false }));
  assert.deepEqual(hiddenRows(sheet), [2]);
  const saved = saveWorkbook(wb, "xlsx");
  assert.match(part(saved, "xl/tables/table1.xml"), /<autoFilter ref="A1:B3"><filterColumn colId="0"><filters><filter val="공책"\/><\/filters><\/filterColumn><\/autoFilter>/);
  assert.doesNotMatch(part(saved, "xl/workbook.xml"), /_FilterDatabase/, "표 필터는 숨은 이름이 없다");
  assert.deepEqual(changedParts(bytes, saved), ["xl/tables/table1.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml"]);
});

test("자동 필터: 필터가 있는 파일을 고치지 않고 저장하면 바이트 그대로, 필터만 고치면 그 시트와 workbook만 바뀐다", () => {
  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetPr filterMode="1"/><sheetData>` +
    '<row r="1"><c r="A1" t="inlineStr"><is><t>부서</t></is></c></row><row r="2" hidden="1"><c r="A2" t="inlineStr"><is><t>교육</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>개발</t></is></c></row>' +
    '</sheetData><autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="개발"/></filters></filterColumn></autoFilter></worksheet>';
  const bytes = makeXlsx({ sheets: [{ name: "S", xml: sheetXml }, { name: "T", xml: '<row r="1"><c r="A1"><v>1</v></c></row>' }] });
  const wb = openWorkbook(bytes, "a.xlsx");
  assert.deepEqual(changedParts(bytes, saveWorkbook(wb, "xlsx")), []);
  const sheet = wb.worksheets[0];
  edit(wb, () => clearFilters(wb, sheet, "sheet"));
  const saved = saveWorkbook(wb, "xlsx");
  assert.deepEqual(changedParts(bytes, saved), ["xl/workbook.xml", "xl/worksheets/sheet1.xml"]);
  const xml = part(saved, "xl/worksheets/sheet1.xml");
  assert.doesNotMatch(xml, /hidden="1"|filterMode/);
  assert.match(xml, /<autoFilter ref="A1:A3"\/>/);
});

test("AI 명령 filter_rows: 켜고 값·크기 조건을 걸고, 요약에 알리고, 지우고 끈다", () => {
  const wb = sample();
  const run = (args) => runCommand(wb, "filter_rows", args, {});
  const on = run({ column: "B", values: ["교육"] });
  assert.match(on.text, /자동 필터를 켰어요 \(A1:C6\)\. B열 조건을 걸었어요: 3행을 걸러 숨겼어요/);
  assert.match(on.text, /B열 '교육'만 → 3행이 걸러져 숨어 있어요/);
  assert.equal(on.edited, true);
  const sheet = wb.worksheets[0];
  assert.deepEqual(hiddenRows(sheet), [3, 5, 6]);
  assert.match(runCommand(wb, "describe_sheet", {}, {}).text, /자동 필터 A1:C6: B열 '교육'만 → 3행/);
  const more = run({ column: "C", condition: { operator: ">=", value: 85 } });
  assert.match(more.text, /C열 ≥ 85/);
  assert.deepEqual(hiddenRows(sheet), [3, 4, 5, 6]);
  assert.throws(() => run({ column: "C", condition: { operator: "~", value: 1 } }), /operator/);
  assert.throws(() => run({ column: "Z", values: ["x"] }), /범위 밖/);
  run({ column: "B", values: null });
  assert.deepEqual(hiddenRows(sheet), [3, 4, 5, 6], "C열 85 이상 조건만 남는다");
  assert.match(run({ clear: true }).text, /조건을 모두 지웠어요/);
  assert.deepEqual(hiddenRows(sheet), []);
  assert.match(run({ off: true }).text, /자동 필터를 껐어요/);
  assert.deepEqual(filterHosts(wb, sheet), []);
});

test("자동 필터: 지우기·복사는 거른 행을 건너뛰고(사람이 숨긴 행은 그대로), 건너뛰고 복사한 수식은 원래 행 기준으로 옮긴다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, () => {
    writeFormulas(wb, sheet, [1, 2, 3, 4, 5].map((row) => ({ row, col: 3, formula: `=C${row + 1}*2` })));
    setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 5, right: 3 });
  });
  assert.deepEqual(visibleRowSegments(wb, sheet, { top: 0, left: 0, bottom: 5, right: 3 }), [{ top: 0, left: 0, bottom: 5, right: 3 }], "조건이 없으면 그대로");
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육"], blank: false }));
  const parts = visibleRowSegments(wb, sheet, { top: 1, left: 2, bottom: 5, right: 2 });
  assert.deepEqual(parts.map((part) => [part.top + 1, part.bottom + 1]), [[2, 2], [4, 4]]);
  // 보이는 칸만 지운다
  edit(wb, () => parts.forEach((part) => clearRange(wb, sheet, part, "values")));
  assert.deepEqual([1, 2, 3, 4, 5].map((row) => sheet.value(row, 2)), [null, 75, null, 60, 70]);
  // D2·D4(보이는 행)를 복사해 F10에 붙이면 각 수식이 원래 행 기준으로 옮겨진다
  edit(wb, () => pasteCells(wb, sheet, 9, 5, [[{ f: "C2*2", v: 0, s: 0 }], [{ f: "C4*2", v: 0, s: 0 }]], { origin: { row: 1, col: 3, rows: [1, 3] } }));
  assert.equal(sheet.cell(9, 5).f, "E10*2");
  assert.equal(sheet.cell(10, 5).f, "E11*2", "D4 → F11: 한 줄 아래, 두 열 오른쪽");
});

test("자동 필터: 아래로 채우기(Ctrl+D)는 거른 행을 건너뛴다", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, () => setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 5, right: 2 }));
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육"], blank: false }));
  const range = { top: 1, left: 2, bottom: 5, right: 2 };
  const visible = visibleRowSegments(wb, sheet, range);
  const skipRows = new Set([1, 2, 3, 4, 5].filter((row) => !visible.some((part) => row >= part.top && row <= part.bottom)));
  edit(wb, () => fillRange(wb, sheet, range, "down", { skipRows }));
  assert.deepEqual([1, 2, 3, 4, 5].map((row) => sheet.value(row, 2)), [90, 75, 90, 60, 70], "보이는 4행(박들판)에만 90");
});

const tableBook = (totals) => {
  const rows = [["품목", "수량"], ["펜", 3], ["공책", 5], ["자", 2]];
  if (totals) rows.push(["합계", 10]);
  const body = rows.map((row, r) => `<row r="${r + 1}"><c r="A${r + 1}" t="inlineStr"><is><t>${row[0]}</t></is></c>${typeof row[1] === "number" ? `<c r="B${r + 1}"><v>${row[1]}</v></c>` : `<c r="B${r + 1}" t="inlineStr"><is><t>${row[1]}</t></is></c>`}</row>`).join("");
  const last = rows.length;
  return makeXlsx({
    sheets: [{ name: "S", xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData>${body}</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>` }],
    parts: {
      "xl/worksheets/_rels/sheet1.xml.rels":
        '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      // 요약 행이 있는 파일 중에는 autoFilter 범위에 요약 행까지 적힌 것도 있다
      "xl/tables/table1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="표1" displayName="표1" ref="A1:B${last}"${totals ? ' totalsRowCount="1"' : ""}><autoFilter ref="A1:B${last}"/><tableColumns count="2"><tableColumn id="1" name="품목"/><tableColumn id="2" name="수량"/></tableColumns></table>`,
    },
    types: ['<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'],
  });
};

test("고침: 요약 행이 있는 표의 필터는 요약 행을 숨기거나 정렬하지 않고, 표 범위를 늘리지 않는다", () => {
  const bytes = tableBook(true);
  const wb = openWorkbook(bytes, "a.xlsx");
  const sheet = wb.worksheets[0];
  const [host] = filterHosts(wb, sheet);
  edit(wb, () => setColumnFilter(wb, sheet, host.id, 0, { kind: "values", values: ["공책"], blank: false }));
  assert.deepEqual(hiddenRows(sheet), [2, 4], "합계(5행)는 보인다");
  assert.equal(columnChoices(wb, sheet, host.id, 0).items.some((item) => item.text === "합계"), false, "값 목록에 합계가 없다");
  edit(wb, () => sortFilterRange(wb, sheet, host.id, 1, true, sortRange));
  assert.equal(sheet.value(4, 0), "합계", "정렬해도 합계는 제자리");
  assert.deepEqual([1, 2, 3].map((row) => sheet.value(row, 1)), [3, 5, 2], "거른 행은 제자리 (보이는 공책 한 줄만 정렬)");
  // 표 아래에 데이터를 더해도 표 범위·필터 범위는 그대로 (표 밖)
  const plain = openWorkbook(tableBook(false), "a.xlsx");
  runCommand(plain, "write_values", { sheet: "S", start: "A5", values: [["지우개", 1]] });
  const s2 = plain.worksheets[0];
  edit(plain, () => setColumnFilter(plain, s2, filterHosts(plain, s2)[0].id, 0, { kind: "values", values: ["펜"], blank: false }));
  assert.deepEqual(hiddenRows(s2), [3, 4]);
  assert.match(strFromU8(unzipSync(saveWorkbook(plain, "xlsx"))["xl/tables/table1.xml"]), /ref="A1:B4"><autoFilter ref="A1:B4">/);
});

test("고침: 열 전체를 골라 필터를 켜면 쓴 범위로 자르고, 필터를 꺼도 숨은 이름이 없으면 workbook.xml은 그대로", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  const { result } = edit(wb, () => setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 1048575, right: 2 }));
  assert.deepEqual(result.range, { top: 0, left: 0, bottom: 5, right: 2 });
  assert.match(runCommand(wb, "filter_rows", { off: true }, {}).text, /껐어요/);
  assert.match(runCommand(wb, "filter_rows", { range: "A:C", column: "B", values: ["교육"] }, {}).text, /A1:C6/);
  // 숨은 이름 없이 필터만 있는 파일
  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><autoFilter ref="A1:A3"/></worksheet>`;
  const bytes = makeXlsx({ sheets: [{ name: "S", xml: sheetXml }] });
  const touched = [];
  const again = openWorkbook(bytes, "a.xlsx");
  again.touchPart = (path) => {
    touched.push(path);
    return Object.getPrototypeOf(again).touchPart.call(again, path);
  };
  edit(again, () => removeAutoFilter(again, again.worksheets[0]));
  assert.deepEqual(touched, [], "workbook.xml을 고치려 들지 않는다");
});

test("고침: 값이 아주 많은 열에서 하나만 끄면 그 값만 숨고, 날짜는 표시 형식 단위(달)로 묶는다", () => {
  const wb = createBlankWorkbook();
  const sheet = wb.worksheets[0];
  runCommand(wb, "write_values", { start: "A1", values: [["번호"], ...Array.from({ length: 30 }, (_, i) => [`값${i}`])] });
  recalculate(wb);
  edit(wb, () => setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 0, right: 0 }));
  const choices = columnChoices(wb, sheet, "sheet", 0, { limit: 10 });
  assert.equal(choices.truncated, true);
  assert.equal(choices.items.length, 30, "목록은 모두");
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 0, criteriaFromChoices(choices.items.map((item) => ({ ...item, checked: item.text !== "값3" })), null)));
  assert.deepEqual(hiddenRows(sheet), [5], "값3 한 행만 숨는다");
  // 날짜: yyyy-mm 형식이면 같은 달의 다른 날도 함께
  const dated = createBlankWorkbook();
  const ds = dated.worksheets[0];
  runCommand(dated, "write_values", { start: "A1", values: [["날짜"], [{ date: "2026-10-01" }], [{ date: "2026-10-20" }], [{ date: "2026-11-02" }]] });
  runCommand(dated, "format_range", { range: "A2:A4", number_format: "yyyy-mm" });
  recalculate(dated);
  edit(dated, () => setAutoFilter(dated, ds, { top: 0, left: 0, bottom: 0, right: 0 }));
  const dc = columnChoices(dated, ds, "sheet", 0);
  assert.deepEqual(dc.items.map((item) => [item.text, item.count, item.date.grouping]), [["2026-10", 2, "month"], ["2026-11", 1, "month"]]);
  edit(dated, () => setColumnFilter(dated, ds, "sheet", 0, criteriaFromChoices(dc.items.map((item) => ({ ...item, checked: item.text === "2026-10" })), null)));
  assert.deepEqual(hiddenRows(ds), [4], "10월 20일은 숨지 않는다");
  assert.match(strFromU8(unzipSync(saveWorkbook(dated, "xlsx"))["xl/worksheets/sheet1.xml"]), /<dateGroupItem year="2026" month="10" dateTimeGrouping="month"\/>/);
});

test("고침: 걸러진 채 행 지우기는 보이는 행만, 정렬 뒤에는 다시 거른다 (AI delete_rows·sort_range)", () => {
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, () => setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 5, right: 2 }));
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육"], blank: false }));
  // 2~4행(김하늘·이바다·박들판) 가운데 보이는 2·4행만 지운다
  const removed = runCommand(wb, "delete_rows", { from: 2, to: 4 }, {});
  assert.match(removed.text, /2개를 지웠어요 \(자동 필터로 숨은 1행은 남겼어요\)/);
  assert.deepEqual([1, 2, 3].map((row) => sheet.value(row, 0)), ["이바다", "최구름", "정바람"]);
  assert.deepEqual(hiddenRows(sheet), [2, 3, 4], "남은 행은 모두 교육이 아니라 숨은 채");
  assert.equal(filterHosts(wb, sheet)[0].range.bottom, 3);
  // 정렬: 숨김은 행을 따라가지 않으니 다시 거른다
  const wb2 = sample();
  const s2 = wb2.worksheets[0];
  edit(wb2, () => setAutoFilter(wb2, s2, { top: 0, left: 0, bottom: 5, right: 2 }));
  edit(wb2, () => setColumnFilter(wb2, s2, "sheet", 1, { kind: "values", values: ["교육"], blank: false }));
  runCommand(wb2, "sort_range", { range: "A1:C6", by: [{ column: "C", order: "asc" }], has_header: true }, {});
  const visible = [1, 2, 3, 4, 5].filter((row) => !s2.rowHidden(row)).map((row) => s2.value(row, 1));
  assert.deepEqual(visible, ["교육", "교육"]);
});

test("고침: 걸러진 범위에 바깥 테두리를 그리면 보이는 첫 행~끝 행을 한 틀로 (조각마다 그리지 않는다)", async () => {
  const { formatRange } = await import("../desktop/xlsx/ops.js");
  const wb = sample();
  const sheet = wb.worksheets[0];
  edit(wb, () => setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 5, right: 2 }));
  edit(wb, () => setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육", "영업"], blank: false }));
  const range = { top: 1, left: 0, bottom: 4, right: 0 };
  const parts = visibleRowSegments(wb, sheet, range);
  assert.equal(parts.length, 2, "2행 / 4~5행");
  const frame = { ...range, top: parts[0].top, bottom: parts[parts.length - 1].bottom };
  edit(wb, () => parts.forEach((part) => formatRange(wb, sheet, part, { border: "outline" }, { frame })));
  const border = (row) => wb.styles.look(sheet.cell(row, 0).s).border;
  assert.ok(border(1).top && !border(1).bottom, "2행: 위만");
  assert.ok(!border(3).top && !border(3).bottom, "4행: 가운데라 위·아래 없음");
  assert.ok(border(4).bottom, "5행: 아래");
  assert.equal(sheet.cell(2, 0).s, 0, "숨은 3행은 그대로");
});
