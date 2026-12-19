// 탭 하나의 문서(desktop/renderer/lib/sheetDoc.js): 고친 표시(dirty)가 저장·실행 취소·다시 실행과 맞는지
import assert from "node:assert/strict";
import test from "node:test";
import { createSheetDoc } from "../desktop/renderer/lib/sheetDoc.js";
import { setCellInput } from "../desktop/xlsx/ops.js";

const put = (doc, text) => doc.edit("입력", (wb) => setCellInput(wb, wb.sheets[0], 0, 0, text));

test("저장하는 동안 새로 고친 내용은 저장된 것으로 치지 않는다", () => {
  const doc = createSheetDoc();
  put(doc, "1");
  const version = doc.version; // 바이트를 만든 순간
  put(doc, "2"); // 저장을 기다리는 동안의 편집
  doc.markSaved(version);
  assert.equal(doc.dirty, true);
  doc.markSaved();
  assert.equal(doc.dirty, false);
});

test("저장 뒤 실행 취소·다시 실행하면 저장한 상태와 같아 고친 표시가 없다", () => {
  const doc = createSheetDoc();
  put(doc, "1");
  doc.markSaved();
  assert.equal(doc.dirty, false);
  doc.undo();
  assert.equal(doc.dirty, true);
  doc.redo();
  assert.equal(doc.dirty, false);
  // 저장한 뒤 새로 고쳤다가 취소하면 저장한 상태로 돌아온다
  put(doc, "2");
  assert.equal(doc.dirty, true);
  doc.undo();
  assert.equal(doc.dirty, false);
});

test("처음 상태: 고치면 표시되고 모두 취소하면 사라진다", () => {
  const doc = createSheetDoc();
  assert.equal(doc.dirty, false);
  put(doc, "1");
  assert.equal(doc.dirty, true);
  doc.undo();
  assert.equal(doc.dirty, false);
  doc.redo();
  assert.equal(doc.dirty, true);
});

test("2차 R5: 세미콜론·탭 .csv를 csv로 저장해도 열 때의 구분자를 지키고, 새 문서·.tsv→csv는 쉼표다", () => {
  const enc = (s) => new TextEncoder().encode(s);
  const dec = (b) => new TextDecoder().decode(b);
  const semi = createSheetDoc({ bytes: enc("a;b\n1;2\n"), fileName: "x.csv" });
  assert.match(dec(semi.toBytes("csv")), /^a;b\r?\n1;2/);
  const tab = createSheetDoc({ bytes: enc("a\tb\n1\t2\n"), fileName: "x.csv" });
  assert.match(dec(tab.toBytes("csv")), /^a\tb\r?\n1\t2/);
  const tsv = createSheetDoc({ bytes: enc("a\tb\n1\t2\n"), fileName: "x.tsv" });
  assert.match(dec(tsv.toBytes("csv")), /^a,b\r?\n1,2/);
  assert.match(dec(tsv.toBytes("tsv")), /^a\tb\r?\n1\t2/);
  const fresh = createSheetDoc();
  put(fresh, "1");
  assert.match(dec(fresh.toBytes("csv")), /^1/);
});
