// CSV: 인코딩(UTF-8·BOM·CP949), 구분자 찾기, 따옴표·줄바꿈 칸, 값 바꾸기(데이터 보존), 수식 주입 막기, BOM 붙여 쓰기
import test from "node:test";
import assert from "node:assert/strict";
import { cp949Unencodable, csvCellValue, decodeCsvBytes, detectDelimiter, detectLineEnding, encodeCsv, encodeCsvAs, parseCsv, serializeCsv, serializeCsvField } from "../desktop/xlsx/csv.js";

test("인코딩: UTF-8, BOM, UTF-16, CP949", () => {
  const utf8 = new TextEncoder().encode("이름,나이\n홍길동,30\n");
  assert.deepEqual(decodeCsvBytes(utf8), { text: "이름,나이\n홍길동,30\n", encoding: "utf-8" });
  const bom = Uint8Array.from([0xef, 0xbb, 0xbf, ...utf8]);
  assert.deepEqual(decodeCsvBytes(bom), { text: "이름,나이\n홍길동,30\n", encoding: "utf-8-bom" });
  const utf16 = Uint8Array.from([0xff, 0xfe, 0x00, 0xac, 0x2c, 0x00, 0x31, 0x00]); // "가,1"
  assert.deepEqual(decodeCsvBytes(utf16), { text: "가,1", encoding: "utf-16le" });
  // CP949: 가 = B0 A1, 나 = B3 AA
  const cp949 = Uint8Array.from([0xb0, 0xa1, 0x2c, 0xb3, 0xaa, 0x0d, 0x0a, 0x31, 0x2c, 0x32]);
  assert.deepEqual(decodeCsvBytes(cp949), { text: "가,나\r\n1,2", encoding: "euc-kr" });
});

test("구분자 찾기", () => {
  assert.equal(detectDelimiter("a,b,c\n1,2,3\n"), ",");
  assert.equal(detectDelimiter("a\tb\tc\n1\t2\t3"), "\t");
  assert.equal(detectDelimiter("a;b;c\n1,5;2,5;3"), ";");
  assert.equal(detectDelimiter('"a,b";c;d\n1;2;3'), ";");
  assert.equal(detectDelimiter("한 칸만"), ",");
});

test("따옴표·이스케이프·칸 안 줄바꿈·CRLF", () => {
  const text = '이름,메모\r\n"홍길동","첫 줄\r\n둘째 줄"\r\n"김, 철수","따옴표 ""안"""\r\n,빈 이름\r\n\r\n';
  assert.deepEqual(parseCsv(text), [
    ["이름", "메모"],
    ["홍길동", "첫 줄\r\n둘째 줄"],
    ["김, 철수", '따옴표 "안"'],
    ["", "빈 이름"],
  ]);
  assert.deepEqual(parseCsv("﻿a\tb\n1\t2", { delimiter: "\t" }), [
    ["a", "b"],
    ["1", "2"],
  ]);
  assert.deepEqual(parseCsv("a,b\n1,"), [
    ["a", "b"],
    ["1", ""],
  ]);
});

test("칸 값: 숫자로 바꿔도 잃는 것이 없을 때만 숫자", () => {
  assert.deepEqual(csvCellValue("123"), { value: 123, kind: "number" });
  assert.deepEqual(csvCellValue("-12.5"), { value: -12.5, kind: "number" });
  assert.deepEqual(csvCellValue("1,234,567"), { value: 1234567, kind: "number" });
  assert.deepEqual(csvCellValue("0"), { value: 0, kind: "number" });
  assert.deepEqual(csvCellValue("0.5"), { value: 0.5, kind: "number" });
  assert.deepEqual(csvCellValue("TRUE"), { value: true, kind: "bool" });
  assert.deepEqual(csvCellValue("false"), { value: false, kind: "bool" });
  assert.deepEqual(csvCellValue(""), { value: null, kind: "empty" });
  for (const text of ["00123", "010-1234-5678", "01012345678", "06236", "1234567890123456", "4111111111111111111", "1e5", "2026-10-09", "2026/10/9", "10/9", "15%", "1,23", "₩1,000", "홍길동"]) {
    assert.deepEqual(csvCellValue(text), { value: text, kind: "text" }, text);
  }
  assert.deepEqual(csvCellValue("123456789012345"), { value: 123456789012345, kind: "number" });
});

test("쓰기: 필요한 칸만 따옴표, CRLF, 수식 주입 막기", () => {
  const text = serializeCsv([
    ["이름", "메모", "금액", "확인"],
    ["홍길동", "쉼표, 있음", 1234.5, true],
    ["김철수", '따옴표 "안"', -5, false],
    ["=1+1", "+82 10", "@SUM(A1)", null],
    ["-마이너스", "줄\n바꿈", 0.1 + 0.2, ""],
  ]);
  assert.equal(
    text,
    '이름,메모,금액,확인\r\n홍길동,"쉼표, 있음",1234.5,TRUE\r\n김철수,"따옴표 ""안""",-5,FALSE\r\n\'=1+1,\'+82 10,\'@SUM(A1),\r\n\'-마이너스,"줄\n바꿈",0.3,\r\n'
  );
  assert.equal(serializeCsv([["=cmd"]], { guardFormulas: false }), "=cmd\r\n");
  assert.equal(serializeCsv([["a\tb", "c"]], { delimiter: "\t" }), '"a\tb"\tc\r\n');
  // 다시 읽으면 같다 (막은 '는 남는다)
  assert.deepEqual(parseCsv(text)[1], ["홍길동", "쉼표, 있음", "1234.5", "TRUE"]);
});

test("BOM을 붙여 쓴다", () => {
  const bytes = encodeCsv("가,1\r\n");
  assert.deepEqual([...bytes.slice(0, 3)], [0xef, 0xbb, 0xbf]);
  assert.deepEqual(decodeCsvBytes(bytes), { text: "가,1\r\n", encoding: "utf-8-bom" });
});

test("따옴표 칸 표시, 줄 끝 모양, 끝 빈 줄", () => {
  const rows = parseCsv('"a","b,c",d\r\n"x""y"z,,\r\n', { quoted: true });
  assert.deepEqual(rows.map((row) => [...row]), [["a", "b,c", "d"], ['x"yz', "", ""]]);
  assert.deepEqual([...rows[0].quoted], [0, 1]);
  assert.equal(rows[1].quoted, undefined, "닫는 따옴표 뒤에 글이 더 있으면 따옴표 칸으로 보지 않는다");
  assert.deepEqual(detectLineEnding('a\n"b\r\nc"\n\n'), { lineEnding: "\n", finalNewline: true, trailer: "\n\n" });
  assert.deepEqual(detectLineEnding("a\r\nb"), { lineEnding: "\r\n", finalNewline: false, trailer: "" });
  assert.equal(serializeCsv([["a", { raw: '"1,0"' }], ["b", "c"]], { lineEnding: "\n", trailer: "\n\n" }), 'a,"1,0"\nb,c\n\n');
  assert.equal(serializeCsvField("-"), "-", "부호만 있는 글은 수식이 될 수 없다");
  assert.equal(serializeCsvField("-1+1"), "'-1+1");
});

test("인코딩대로 쓰기: CP949·UTF-16·UTF-8(BOM 없이), CP949로 못 쓰면 UTF-8 BOM", () => {
  assert.deepEqual([...encodeCsv("가,1", "euc-kr")], [0xb0, 0xa1, 0x2c, 0x31]);
  // 확장 한글(KS X 1001에 없는 음절, 0x8141–0xC652)도 읽고 쓴다: 똠 = 8C 63
  assert.deepEqual([...encodeCsv("똠방각하", "euc-kr").slice(0, 2)], [0x8c, 0x63]);
  assert.deepEqual(decodeCsvBytes(encodeCsv("똠방각하,햏", "euc-kr")), { text: "똠방각하,햏", encoding: "euc-kr" });
  assert.equal(cp949Unencodable("한글 ABC"), null);
  assert.equal(cp949Unencodable("이모지 😀"), "😀");
  assert.deepEqual(encodeCsvAs("😀", "euc-kr").encoding, "utf-8-bom");
  assert.deepEqual([...encodeCsv("가", "utf-16le")], [0xff, 0xfe, 0x00, 0xac]);
  assert.deepEqual([...encodeCsv("a", "utf-8")], [0x61]);
});

test("2차 R9: 소수점 쉼표가 든 세미콜론 표는 세미콜론으로, 보통 쉼표 표는 그대로 쉼표로 고른다", () => {
  assert.equal(detectDelimiter("a;1,5;2,5\nb;3,5;4,5"), ";");
  assert.equal(detectDelimiter("a,b,c\n1,2,3"), ",");
  assert.equal(detectDelimiter("a,1.5,2\nb,3,4"), ",");
});

test("2차 R10: UTF-16 BE(BOM FE FF) CSV도 읽고, 저장은 UTF-8 BOM으로 쓴다", () => {
  const be = Uint8Array.from([0xfe, 0xff, 0xac, 0x00, 0x00, 0x2c, 0x00, 0x31]); // "가,1"
  const decoded = decodeCsvBytes(be);
  assert.deepEqual(decoded, { text: "가,1", encoding: "utf-16be" });
  const saved = encodeCsvAs(decoded.text, decoded.encoding);
  assert.equal(saved.encoding, "utf-8-bom");
  assert.deepEqual(decodeCsvBytes(saved.bytes).text, "가,1");
});
