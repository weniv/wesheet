// 엑셀 날짜 일련번호 (1900·1904 체계, 1900-02-29, 시각 반올림, 날짜 글 읽기)
import test from "node:test";
import assert from "node:assert/strict";
import { dateToSerial, jsDateToSerial, parseDateText, partsToSerial, serialToJsDate, serialToParts } from "../desktop/xlsx/dates.js";

const ymd = (p) => [p.year, p.month, p.day];

test("1900 체계: 1900-02-29(로터스 버그)와 그 앞뒤", () => {
  assert.equal(dateToSerial(1900, 1, 1), 1);
  assert.equal(dateToSerial(1900, 2, 28), 59);
  assert.equal(dateToSerial(1900, 2, 29), 60);
  assert.equal(dateToSerial(1900, 3, 1), 61);
  assert.equal(dateToSerial(2026, 10, 9), 46304);
  assert.deepEqual(ymd(serialToParts(59)), [1900, 2, 28]);
  assert.deepEqual(ymd(serialToParts(60)), [1900, 2, 29]);
  assert.deepEqual(ymd(serialToParts(61)), [1900, 3, 1]);
  assert.deepEqual(ymd(serialToParts(46304)), [2026, 10, 9]);
  assert.deepEqual(ymd(serialToParts(0)), [1900, 1, 0]);
});

test("DATE처럼 넘치는 월·일을 넘긴다", () => {
  assert.equal(dateToSerial(2025, 13, 1), dateToSerial(2026, 1, 1));
  assert.equal(dateToSerial(2026, 3, 0), dateToSerial(2026, 2, 28));
  assert.equal(dateToSerial(2026, 0, 1), dateToSerial(2025, 12, 1));
  assert.equal(dateToSerial(1900, 3, 0), 60);
  assert.equal(dateToSerial(126, 10, 9), dateToSerial(2026, 10, 9));
});

test("1904 체계", () => {
  assert.equal(dateToSerial(1904, 1, 1, true), 0);
  assert.equal(dateToSerial(2026, 10, 9, true), 46304 - 1462);
  assert.deepEqual(ymd(serialToParts(0, true)), [1904, 1, 1]);
  assert.equal(serialToParts(0, true).weekday, 5);
});

test("요일과 시각, 반올림", () => {
  assert.equal(serialToParts(1).weekday, 0); // 엑셀은 1900-01-01을 일요일로 센다
  assert.equal(serialToParts(46304).weekday, 5); // 2026-10-09 금요일
  const noon = serialToParts(46304.5);
  assert.deepEqual([noon.hour, noon.minute, noon.second], [12, 0, 0]);
  const almost = serialToParts(0.999999);
  assert.deepEqual([almost.hour, almost.minute, almost.second, almost.ms], [23, 59, 59, 914]);
  const carry = serialToParts(46304.9999999999);
  assert.deepEqual([...ymd(carry), carry.hour], [2026, 10, 10, 0]);
  const t = serialToParts(46304 + (14 * 3600 + 30 * 60 + 15) / 86400);
  assert.deepEqual([t.hour, t.minute, t.second, t.ms], [14, 30, 15, 0]);
  assert.equal(partsToSerial({ year: 2026, month: 10, day: 9, hour: 12 }), 46304.5);
});

test("JS Date와 오간다 (로컬 시각)", () => {
  const date = new Date(2026, 9, 9, 14, 30, 0);
  const serial = jsDateToSerial(date);
  assert.ok(Math.abs(serial - (46304 + 14.5 / 24)) < 1e-9);
  assert.equal(serialToJsDate(serial).getTime(), date.getTime());
});

test("날짜 글 읽기", () => {
  for (const text of ["2026-10-09", "2026/10/9", "2026.10.9", "2026. 10. 9.", " 2026-10-09 "]) assert.equal(parseDateText(text), 46304, text);
  assert.equal(parseDateText("2026-10-09 14:30"), 46304 + 14.5 / 24);
  assert.equal(parseDateText("2026-10-09T14:30:00"), 46304 + 14.5 / 24);
  assert.equal(parseDateText("14:30"), 14.5 / 24);
  assert.equal(parseDateText("14:30:15"), (14 * 3600 + 30 * 60 + 15) / 86400);
  assert.equal(parseDateText("오후 2:30"), 14.5 / 24);
  assert.equal(parseDateText("오전 12:00"), 0);
  assert.equal(parseDateText("2:30 PM"), 14.5 / 24);
  for (const text of ["10/9/2026", "2026-13-01", "2026-02-30", "25:00", "hello", "", "2026-10-09 99:00"]) assert.equal(parseDateText(text), null, text);
  assert.equal(parseDateText("2024-02-29"), dateToSerial(2024, 2, 29));
});
