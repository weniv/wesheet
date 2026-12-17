// 셀 표시 형식: General, 숫자·통화·퍼센트·지수·분수, 날짜·시간, 구역·조건·색, 글자 값, 편집 칸 글
import test from "node:test";
import assert from "node:assert/strict";
import { BUILTIN_FORMATS, editText, formatCodeFor, formatKind, formatValue, isDateFormat, isPercentFormat, isTextFormat } from "../desktop/xlsx/numfmt.js";
import { dateToSerial } from "../desktop/xlsx/dates.js";

const show = (value, code, options) => formatValue(value, code, options).text;
const DAY = dateToSerial(2026, 10, 9);

test("General: 칸 너비에 맞춰 보이고 2진 소수 오차를 숨긴다", () => {
  assert.equal(show(0.1 + 0.2, "General"), "0.3");
  assert.equal(show(1 / 3, "General"), "0.333333333");
  assert.equal(show(2 / 3, "General"), "0.666666667");
  assert.equal(show(123456789012, "General"), "1.23457E+11");
  assert.equal(show(12345678901, "General"), "12345678901");
  assert.equal(show(1e20, "General"), "1E+20");
  assert.equal(show(-0.000012345, "General"), "-1.2345E-05");
  assert.equal(show(0.0001234, "General"), "0.0001234");
  assert.equal(show(1234.56789123, "General"), "1234.567891");
  assert.equal(show(-42, "General"), "-42");
  assert.equal(show(0, "General"), "0");
  assert.equal(show(0.5, ""), "0.5");
});

test("숫자·통화·퍼센트", () => {
  assert.equal(show(1234567.891, "#,##0"), "1,234,568");
  assert.equal(show(1234.5, "#,##0.00"), "1,234.50");
  assert.equal(show(0, "#,##0"), "0");
  assert.equal(show(-1234.5, "#,##0.00"), "-1,234.50");
  assert.equal(show(1.005, "0.00"), "1.01");
  assert.equal(show(0.155, "0%"), "16%");
  assert.equal(show(0.1234, "0.00%"), "12.34%");
  assert.equal(show(15000, "₩#,##0"), "₩15,000");
  assert.equal(show(-15000, "₩#,##0"), "-₩15,000");
  assert.equal(show(15000, "[$₩-412]#,##0"), "₩15,000");
  assert.equal(show(15000, '#,##0"원"'), "15,000원");
  assert.equal(show(1234567, "#,##0,"), "1,235");
  assert.equal(show(1234567, '0.0,,"백만"'), "1.2백만");
  assert.equal(show(1234567, "000-0000"), "123-4567");
  assert.equal(show(42, "00000"), "00042");
  assert.equal(show(1.5, "#.##"), "1.5");
  assert.equal(show(0.5, ".00"), ".50");
  assert.equal(show(-0.001, "0.00"), "0.00");
  assert.equal(show(5, BUILTIN_FORMATS[6]), "₩5");
  assert.equal(show(1234, BUILTIN_FORMATS[42]).trim(), "₩1,234");
  assert.equal(show(0, BUILTIN_FORMATS[42]).trim(), "₩-");
});

test("지수·분수", () => {
  assert.equal(show(12345, "0.00E+00"), "1.23E+04");
  assert.equal(show(0.00012345, "0.00E+00"), "1.23E-04");
  assert.equal(show(12345, "##0.0E+0"), "12.3E+3");
  assert.equal(show(99999, "0.0E+00"), "1.0E+05");
  assert.equal(show(1.5, "# ?/?"), "1 1/2");
  assert.equal(show(0.75, "?/?"), "3/4");
  assert.equal(show(2.333, "# ??/??"), "2  1/3 ");
  assert.equal(show(0.3, "# ?/8").trim(), "2/8");
  assert.equal(show(3, "# ?/?").trim(), "3");
});

test("구역·조건·색", () => {
  const red = formatValue(-5, "#,##0;[Red]-#,##0");
  assert.equal(red.text, "-5");
  assert.equal(red.color, "#FF0000");
  assert.equal(formatValue(5, "#,##0;[Red]-#,##0").color, null);
  assert.equal(show(-5, "0;(0)"), "(5)");
  assert.equal(show(0, '0;-0;"없음"'), "없음");
  assert.equal(show(0, "0;-0;;@"), "");
  assert.equal(formatValue(3, "[빨강]0;[파랑]-0").color, "#FF0000");
  assert.equal(formatValue(-3, "[빨강]0;[파랑]-0").color, "#0000FF");
  assert.equal(formatValue(3, "[Color10]0").color, "#008000");
  const big = formatValue(150, '[>100][Blue]"큼 "0;[<=100]"작음 "0');
  assert.equal(big.text, "큼 150");
  assert.equal(big.color, "#0000FF");
  assert.equal(show(50, '[>100]"큼 "0;[<=100]"작음 "0'), "작음 50");
  assert.equal(show(12, '[>=10]"큰 수";"작은 수"'), "큰 수");
  assert.equal(show(5, '[>=10]"큰 수";"작은 수"'), "작은 수");
});

test("날짜·시간", () => {
  const at = DAY + (14 * 3600 + 5 * 60 + 9) / 86400;
  assert.equal(show(DAY, "yyyy-mm-dd"), "2026-10-09");
  assert.equal(show(DAY, BUILTIN_FORMATS[14]), "2026-10-09");
  assert.equal(show(DAY, 'yyyy"년" m"월" d"일"'), "2026년 10월 9일");
  assert.equal(show(DAY, BUILTIN_FORMATS[27]), "2026년 10월 09일");
  assert.equal(show(DAY, "aaaa"), "금요일");
  // 따옴표 없는 / 는 날짜 구분 기호: 칸에서는 한국어 윈도우 기본값 - 로 보인다 (엑셀과 같다). TEXT 함수(formula)는 / 그대로
  assert.equal(show(DAY, "m/d(aaa)"), "10-9(금)");
  assert.equal(show(DAY, "m/d(aaa)", { formula: true }), "10/9(금)");
  assert.equal(show(DAY, String.raw`yyyy\/mm\/dd`), "2026/10/09", "\\/ 는 글자 그대로");
  assert.equal(show(DAY, 'yyyy"/"mm'), "2026/10");
  assert.equal(show(DAY, "dddd, mmmm d, yyyy"), "Friday, October 9, 2026");
  assert.equal(show(DAY, "d-mmm-yy"), "9-Oct-26");
  assert.equal(show(at, "오전/오후 h:mm"), "오후 2:05");
  assert.equal(show(at, "h:mm AM/PM"), "2:05 PM");
  assert.equal(show(at, "[$-412]AM/PM h:mm"), "오후 2:05");
  assert.equal(show(at, "yyyy-mm-dd hh:mm:ss"), "2026-10-09 14:05:09");
  assert.equal(show(at, "mm:ss"), "05:09");
  assert.equal(show(1.5 + 30 / 1440, "[h]:mm"), "36:30");
  assert.equal(show(0.5, "[mm]"), "720");
  assert.equal(show(0.999999, "hh:mm:ss"), "00:00:00");
  assert.equal(show(0.999999, "hh:mm:ss.000"), "23:59:59.914");
  assert.equal(show(DAY + 0.75, "yyyy-mm-dd"), "2026-10-09");
  assert.equal(show(60, "yyyy-mm-dd"), "1900-02-29");
  assert.equal(show(0, "yyyy-mm-dd", { date1904: true }), "1904-01-01");
  assert.equal(show(-1, "yyyy-mm-dd"), "##########");
});

test("글자·논리·오류 값", () => {
  assert.equal(show("안녕", "#,##0"), "안녕");
  assert.equal(show("홍길동", '@"님"'), "홍길동님");
  assert.equal(show("abc", '0;-0;0;"글: "@'), "글: abc");
  assert.equal(show(12, "@"), "12");
  assert.equal(show(true, "0.00"), "TRUE");
  assert.equal(show(null, "0"), "");
  assert.equal(show({ code: "#DIV/0!" }, "0.00"), "#DIV/0!");
});

test("형식 번호·갈래", () => {
  const custom = new Map([[164, '#,##0"원"']]);
  assert.equal(formatCodeFor(164, custom), '#,##0"원"');
  assert.equal(formatCodeFor(14, custom), "yyyy-mm-dd");
  assert.equal(formatCodeFor(999, custom), "General");
  assert.equal(formatKind("General"), "general");
  assert.equal(formatKind("#,##0"), "number");
  assert.equal(formatKind("0.0%"), "percent");
  assert.equal(formatKind('"₩"#,##0'), "currency");
  assert.equal(formatKind("[$₩-412]#,##0"), "currency");
  assert.equal(formatKind("yyyy-mm-dd"), "date");
  assert.equal(formatKind("h:mm"), "time");
  assert.equal(formatKind("mm:ss"), "time");
  assert.equal(formatKind("yyyy-mm-dd h:mm"), "datetime");
  assert.equal(formatKind("@"), "text");
  assert.equal(formatKind("0.00E+00"), "scientific");
  assert.equal(formatKind("# ?/?"), "fraction");
  assert.ok(isDateFormat(BUILTIN_FORMATS[22]));
  assert.ok(!isDateFormat("#,##0"));
  assert.ok(isPercentFormat("0%"));
  assert.ok(isTextFormat("@"));
});

test("편집 칸 글", () => {
  assert.equal(editText(DAY, "yyyy-mm-dd"), "2026-10-09");
  assert.equal(editText(DAY + 14.5 / 24, "yyyy-mm-dd h:mm"), "2026-10-09 14:30:00");
  assert.equal(editText(14.5 / 24, "h:mm"), "14:30:00");
  assert.equal(editText(0.15, "0%"), "15%");
  assert.equal(editText(0.1 + 0.2, "General"), "0.3");
  assert.equal(editText(1234567.891, "#,##0"), "1234567.891");
  assert.equal(editText(1e21, "General"), "1E+21");
  assert.equal(editText(false, "General"), "FALSE");
  assert.equal(editText("글", "General"), "글");
});

test("한국어 엑셀 형식: [DBNum1~4] 한자·전각·한글 숫자, [$-F800] 긴 날짜, [$-F400] 시간 (엑셀이 보인 글과 같다)", () => {
  const cases = [
    [4950000, "[DBNum4][$-412]General", "사백구십오만"],
    [19954000, "[DBNum4][$-412]General", "일천구백구십오만사천"],
    [0, "[DBNum4][$-412]General", "영"],
    [12.5, "[DBNum4][$-412]General", "일십이.오"],
    [-305, "[DBNum4][$-412]General", "-삼백오"],
    [10010, "[DBNum4][$-412]General", "일만일십"],
    [1e12, "[DBNum4][$-412]General", "일조"],
    [1234567, "[DBNum4]General", "일백이십삼만사천오백육십칠"],
    [4950000, "[DBNum1][$-412]General", "四百九十五万"],
    [110, "[DBNum1][$-412]General", "一百一十"],
    [100000000, "[DBNum1][$-412]General", "一億"],
    [0, "[DBNum1][$-412]General", "０"],
    [0.5, "[DBNum1][$-412]General", "０.五"],
    [1205, "[DBNum1][$-412]General", "一千二百五"],
    [4950000, "[DBNum2][$-412]General", "四百九拾伍萬"],
    [11, "[DBNum2][$-412]General", "壹拾壹"],
    [0, "[DBNum2][$-412]General", "零"],
    [1205, "[DBNum2][$-412]General", "壹阡貳百伍"],
    [12345678, '[DBNum2][$-412]General"원정"', "壹阡貳百參拾四萬伍阡六百七拾八원정"],
    [4950000, "[DBNum3][$-412]General", "４百９十５万"],
    [1234567, "[DBNum1][$-412]0", "一二三四五六七"],
    [1020304, "[DBNum2][$-412]0", "壹零貳零參零四"],
    [1020304, "[DBNum1][$-412]0", "一０二０三０四"],
    [1020304, "[DBNum3][$-412]#,##0", "１,０２０,３０４"],
    [4950000, '[DBNum4][$-412]#,##0"원"', "사,구오영,영영영원"],
    [-1234, "[DBNum1][$-412]#,##0", "-一,二三四"],
    [45901, '[DBNum1][$-412]yyyy"년" m"월" d"일"', "二０二五년 九월 一일"],
    [45901, '[DBNum4][$-412]yyyy"년" m"월" d"일"', "이영이오년 구월 일일"],
    [45901.7094, "[$-F400]h:mm:ss AM/PM", "오후 5:01:32"],
    [45901, "[$-F800]dddd, mmmm dd, yyyy", "2025년 9월 1일 월요일"],
  ];
  for (const [value, code, expected] of cases) assert.equal(show(value, code), expected, `${value} ${code}`);
});

test("회계 형식의 * : 채울 자리(fillAt)를 알려 화면이 ₩는 왼쪽, 금액은 오른쪽에 붙인다 (TEXT 함수는 그냥 이어 붙인다)", () => {
  const money = formatValue(50000000, BUILTIN_FORMATS[42]);
  assert.equal(money.text, " ₩50,000,000 ");
  assert.equal(money.text.slice(0, money.fillAt), " ₩");
  assert.equal(formatValue(-1234, BUILTIN_FORMATS[41]).text.slice(formatValue(-1234, BUILTIN_FORMATS[41]).fillAt), "1,234 ");
  assert.equal(formatValue(5, "0").fillAt, undefined);
  assert.equal(formatValue(50000000, BUILTIN_FORMATS[42], { formula: true }).fillAt, undefined);
});
