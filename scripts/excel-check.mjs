// (개발용, 엑셀이 설치된 Windows) 이 앱이 저장한 xlsx를 실제 엑셀로 열어 본다.
//   node scripts/excel-check.mjs [파일.xlsx …]   (파일을 안 주면 시험 파일을 만들어 쓴다)
// 1) 엑셀이 복구 없이 여는지  2) 엑셀이 다시 계산한 값이 이 앱의 계산과 같은지  를 확인한다.
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createGuideWorkbook } from "../desktop/xlsx/guide.js";
import { createBlankWorkbook } from "../desktop/xlsx/blank.js";
import { openWorkbook, saveWorkbook } from "../desktop/xlsx/io.js";
import { runCommand } from "../desktop/xlsx/commands.js";
import { FormulaError } from "../desktop/xlsx/formula/evaluate.js";
import { parseA1, rangeToA1 } from "../desktop/xlsx/formula/refs.js";
import { filterHosts, readFilter, setAutoFilter, setColumnFilter } from "../desktop/xlsx/filter.js";
import { recalculate } from "../desktop/xlsx/calc.js";
import { autoFill } from "../desktop/xlsx/ops.js";

const root = fileURLToPath(new URL("../", import.meta.url));
const temp = fs.mkdtempSync(path.join(os.tmpdir(), "wesheet-excel-"));

/** 함수 여럿을 엑셀과 견주는 시험 파일 */
const functionsWorkbook = () => {
  const wb = createBlankWorkbook({ sheetName: "자료" });
  const run = (name, args) => runCommand(wb, name, args);
  run("write_values", {
    start: "A1",
    values: [
      ["이름", "부서", "점수", "입사일", "급여", "메모"],
      ["김하늘", "교육", 90, { date: "2021-03-02" }, 3500000, "  공백 앞뒤  "],
      ["이바다", "개발", 75, { date: "2019-11-30" }, 4200000, "Hello World"],
      ["박들판", "교육", 82, { date: "2024-02-29" }, 2800000, "가나다"],
      ["최구름", "영업", 0, { date: "2020-07-15" }, 3100000, null],
      ["정바람", "개발", 95, { date: "2023-12-31" }, 5000000, "abc-def"],
    ],
  });
  const formulas = [
    "=SUM(C2:C6)", "=AVERAGE(C2:C6)", "=COUNT(C2:F6)", "=COUNTA(A2:F6)", "=COUNTBLANK(F2:F6)", '=COUNTIF(B2:B6,"교육")', '=COUNTIFS(B2:B6,"개발",C2:C6,">80")',
    '=SUMIF(B2:B6,"교육",E2:E6)', '=SUMIFS(E2:E6,B2:B6,"<>영업",C2:C6,">=80")', '=AVERAGEIF(B2:B6,"개발",C2:C6)', "=MAX(C2:C6)", "=MIN(E2:E6)", "=MEDIAN(C2:C6)",
    "=LARGE(C2:C6,2)", "=SMALL(E2:E6,2)", "=RANK(C3,C2:C6)", "=STDEV(C2:C6)", "=VAR.P(C2:C6)", "=ROUND(AVERAGE(E2:E6)/3,-2)", "=ROUNDUP(2.341,2)", "=ROUNDDOWN(-2.349,1)",
    "=INT(-3.5)", "=MOD(-7,3)", "=POWER(2,10)", "=SQRT(2)", "=ABS(-4)", "=CEILING(4.2,0.5)", "=FLOOR(4.7,2)", "=SUMPRODUCT((B2:B6=\"교육\")*C2:C6)", "=PRODUCT(1,2,3,4)",
    '=IF(C2>=90,"우수","보통")', '=IFS(C3>=90,"A",C3>=70,"B",TRUE,"C")', "=IFERROR(1/0,\"없음\")", "=AND(C2>50,C3>50)", "=OR(C5>50,C4>50)", "=NOT(TRUE)",
    '=CHOOSE(2,"가","나","다")', '=SWITCH(B3,"개발","D","교육","E","?")', "=LEN(F2)", "=TRIM(F2)", "=UPPER(F3)", "=LOWER(F3)", "=PROPER(\"hello world\")",
    "=LEFT(F3,5)", "=RIGHT(F3,5)", "=MID(F3,7,3)", '=FIND("o",F3)', '=SEARCH("W",F3)', '=SUBSTITUTE(F6,"-","+")', '=REPLACE(F6,1,3,"XYZ")', "=REPT(\"*\",3)",
    '=CONCATENATE(A2,"/",B2)', '=TEXTJOIN(",",TRUE,B2:B6)', '=TEXT(E2,"#,##0")', '=TEXT(D2,"yyyy-mm-dd")', '=TEXT(0.256,"0.0%")', '=VALUE("1,234")', '=EXACT("a","A")',
    '=VLOOKUP("박들판",A2:E6,5,FALSE)', "=VLOOKUP(80,C2:C6,1,TRUE)", '=HLOOKUP("점수",A1:F6,3,FALSE)', '=INDEX(A2:A6,MATCH(95,C2:C6,0))', '=MATCH("영업",B2:B6,0)',
    '=XLOOKUP("정바람",A2:A6,E2:E6)', '=XLOOKUP("없음",A2:A6,E2:E6,"없어요")', "=ROW(C4)", "=COLUMNS(A1:F1)", "=ROWS(A1:A6)",
    "=YEAR(D2)", "=MONTH(D4)", "=DAY(D4)", "=DATE(2024,2,29)+1", "=EOMONTH(D2,1)", "=EDATE(D4,12)", '=DATEDIF(D3,D6,"Y")', '=DATEDIF(D3,D6,"YM")', "=WEEKDAY(D2)",
    "=WEEKDAY(D2,2)", "=NETWORKDAYS(D3,D3+30)", "=WORKDAY(D2,10)", "=DAYS(D6,D3)", "=YEARFRAC(D3,D6)", "=HOUR(0.75)", "=TIME(14,30,0)", '=DATEVALUE("2026-10-09")',
    "=ISBLANK(F5)", "=ISNUMBER(C2)", "=ISTEXT(A2)", "=ISERROR(1/0)", "=ISNA(NA())", "=ISEVEN(4)", "=PMT(0.05/12,36,-10000000)", "=FV(0.03,10,-100)", "=NPV(0.1,100,200,300)",
    "=PV(0.05,10,-1000)", "=RATE(36,-300000,10000000)", "=GCD(24,36)", "=LCM(4,6)", "=FACT(5)", "=EXP(1)", "=LN(10)", "=LOG(1000)", "=LOG10(0.01)", "=SIGN(-2)", "=PI()",
    "=1/3+1/3+1/3", "=0.1+0.2", '="합계: "&SUM(C2:C6)', "=-2^2", "=2^-1", "=10%*50", "=3=3", '="a"<"B"', "=TRUE+1", "=QUOTIENT(17,5)", "=MROUND(17,5)", "=EVEN(3)", "=ODD(4)",
    "=SUBTOTAL(9,C2:C6)", "=SUBTOTAL(101,C2:C6)", "=MODE(1,2,2,3)", "=RANK.EQ(75,C2:C6,1)", "=FIXED(1234.567,1)", "=NUMBERVALUE(\"1.234,5\",\",\",\".\")", "=CODE(\"A\")", "=CHAR(65)",
    "=UNICODE(\"가\")", "=T(A2)", "=N(TRUE)", "=CLEAN(\"a\"&CHAR(10)&\"b\")", "=ADDRESS(2,3)", "=XMATCH(82,C2:C6)", "=MINIFS(E2:E6,B2:B6,\"교육\")", "=MAXIFS(C2:C6,B2:B6,\"개발\")",
    // 실제 파일에서 쓰는 함수 (다음 판에서 더함)
    "=SLOPE(E2:E6,C2:C6)", "=INTERCEPT(E2:E6,C2:C6)", "=CORREL(C2:C6,E2:E6)", "=RSQ(E2:E6,C2:C6)", "=FORECAST(85,E2:E6,C2:C6)", "=SUMXMY2(C2:C6,E2:E6/50000)", "=SUMSQ(C2:C6)",
    "=PERCENTILE(C2:C6,0.4)", "=QUARTILE(E2:E6,1)", "=PERCENTILE.EXC(C2:C6,0.5)", "=PERCENTRANK(C2:C6,82)", "=GEOMEAN(E2:E6)", "=AVEDEV(C2:C6)", "=TRIMMEAN(C2:C6,0.4)",
    "=NORM.S.DIST(1,TRUE)", "=NORM.INV(0.9,60,10)", "=NUMBERSTRING(E2,1)", "=NUMBERSTRING(E3,2)", "=NUMBERSTRING(1203,3)", "=DATESTRING(D2)", "=CODE(\"가\")", "=CHAR(45217)",
    "=LENB(A2)", "=LEFTB(A3,3)", "=MIDB(A4,3,2)", '=INDIRECT("C3")', '=SUM(INDIRECT("C2:C"&ROWS(C2:C6)+1))', "=SUM(OFFSET(C2,1,0,3,1))", "=AGGREGATE(9,6,C2:C6)", "=AGGREGATE(14,6,E2:E6,2)",
    "=DAYS360(D3,D6)", "=NETWORKDAYS.INTL(D3,D3+30,11)", "=WORKDAY.INTL(D2,10,\"0000011\")", "=ISOWEEKNUM(D4)", "=IRR({-1000,300,400,500})", "=SLN(3000000,300000,5)", "=EFFECT(0.05,12)",
    '=TEXTBEFORE(F6,"-")', '=TEXTAFTER(F3," ")', "=SIN(PI()/6)", "=ATAN2(1,1)", "=COMBIN(5,2)", "=TYPE(A2)", "=ERROR.TYPE(1/0)", "=ISFORMULA(H1)",
  ];
  run("write_formulas", { cells: formulas.map((formula, index) => ({ cell: `H${index + 1}`, formula })) });
  return wb;
};

/** 행 넣기·정렬·시트 이름 바꾸기를 거친 파일 */
const editedWorkbook = () => {
  const wb = createGuideWorkbook();
  const run = (name, args) => runCommand(wb, name, args);
  run("insert_rows", { sheet: "예시", before_row: 3, count: 2, values: [["한빛", "개발", 77, 81, 92], ["두리", "영업", 64, 70, 88]] });
  run("write_formulas", { sheet: "예시", range: "F3:G4", formula: "=SUM(C3:E3)" });
  run("sort_range", { sheet: "예시", range: "A1:G7", by: [{ column: "F", order: "desc" }], has_header: true });
  run("rename_sheet", { sheet: "예시", name: "분기 실적" });
  run("add_sheet", { name: "요약" });
  run("write_formulas", { sheet: "요약", cells: [{ cell: "A1", formula: "=SUM('분기 실적'!F2:F7)" }, { cell: "A2", formula: "=COUNTIF('분기 실적'!B2:B7,\"교육\")" }] });
  run("insert_columns", { sheet: "분기 실적", before_column: "B", count: 1 });
  run("format_range", { sheet: "분기 실적", range: "A1:H1", fill_color: "#F2F2F2", border: "all", number_format: "number" });
  run("merge_cells", { sheet: "요약", range: "C1:D2" });
  run("freeze_panes", { sheet: "요약", cell: "B2" });
  return wb;
};

/** 자동 필터를 켜고 거른 파일 (SUBTOTAL이 거른 행을 빼는지 엑셀과 견준다). 끌어서 채운 수식·날짜·목록도 함께 */
const filterWorkbook = () => {
  const wb = createBlankWorkbook({ sheetName: "명단" });
  const run = (name, args) => runCommand(wb, name, args);
  run("write_values", {
    start: "A1",
    values: [["이름", "부서", "점수", "입사일"], ["김하늘", "교육", 90, { date: "2021-03-02" }], ["이바다", "개발", 75, { date: "2019-11-30" }], ["박들판", "교육", 82, { date: "2024-02-29" }], ["최구름", "영업", 60, { date: "2020-07-15" }], ["정바람", null, 95, { date: "2023-12-31" }]],
  });
  run("write_formulas", { cells: [{ cell: "C8", formula: "=SUBTOTAL(9,C2:C6)" }, { cell: "C9", formula: "=SUBTOTAL(103,A2:A6)" }, { cell: "C10", formula: "=SUM(C2:C6)" }] });
  run("write_formulas", { cells: [{ cell: "E2", formula: "=C2*2+ROW()" }] });
  run("write_values", { start: "F2", values: [["1사분기"]] });
  recalculate(wb);
  const sheet = wb.worksheets[0];
  wb.begin("fill");
  autoFill(wb, sheet, { top: 1, left: 4, bottom: 1, right: 5 }, { top: 1, left: 4, bottom: 5, right: 5 });
  wb.commit();
  recalculate(wb);
  wb.begin("filter");
  setAutoFilter(wb, sheet, { top: 0, left: 0, bottom: 0, right: 0 });
  setColumnFilter(wb, sheet, "sheet", 1, { kind: "values", values: ["교육", "개발"], blank: false });
  setColumnFilter(wb, sheet, "sheet", 3, { kind: "values", values: [], dates: [{ year: 2021, grouping: "year" }, { year: 2024, grouping: "year" }, { year: 2019, month: 11, day: 30, grouping: "day" }], blank: false });
  wb.commit();
  recalculate(wb);
  return wb;
};

/** 엑셀 COM이 오류 칸의 Value2로 돌려주는 수 → 오류 값 */
const EXCEL_ERRORS = { "-2146826288": "#NULL!", "-2146826281": "#DIV/0!", "-2146826273": "#VALUE!", "-2146826265": "#REF!", "-2146826259": "#NAME?", "-2146826252": "#NUM!", "-2146826246": "#N/A" };

const same = (ours, theirs) => {
  // 오류는 종류까지 같아야 한다 (예전에는 오류끼리면 모두 같다고 봤다)
  const theirError = typeof theirs === "number" && theirs < -2000000000 ? EXCEL_ERRORS[String(theirs)] || "#?" : typeof theirs === "string" && /^#[A-Z/0!?]+$/.test(theirs) ? theirs : null;
  if (ours instanceof FormulaError || theirError) return ours instanceof FormulaError && ours.code === theirError;
  if (typeof ours === "number" && typeof theirs === "number") return Math.abs(ours - theirs) <= Math.max(1e-9, Math.abs(theirs) * 1e-9);
  if (typeof ours === "boolean") return theirs === ours;
  return String(ours ?? "") === String(theirs ?? "");
};

const check = (file) => {
  const output = execFileSync("powershell", ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", path.join(root, "scripts/excel-check.ps1"), "-Path", file], { encoding: "utf8" });
  const result = JSON.parse(output.trim().split(/\r?\n/).pop());
  const name = path.basename(file);
  if (!result.ok) return { name, ok: false, problems: [`엑셀이 열지 못했어요: ${result.error}`] };
  const problems = [];
  if (result.repaired) problems.push(`엑셀이 파일을 복구했어요:\n${result.repairLog}`);
  const wb = openWorkbook(fs.readFileSync(file), name);
  let compared = 0;
  for (const sheetResult of result.sheets) {
    const sheet = wb.sheet(sheetResult.name);
    if (!sheet) {
      problems.push(`시트 '${sheetResult.name}'이(가) 이 앱에 없어요`);
      continue;
    }
    // 숨긴 행·자동 필터를 엑셀도 같게 읽는지
    const ourHidden = [...sheet.meta.rows].filter(([, meta]) => meta.hidden).map(([row]) => row + 1).sort((a, b) => a - b);
    const theirHidden = [].concat(sheetResult.hidden || []);
    if (ourHidden.join(",") !== theirHidden.join(",")) problems.push(`${sheetResult.name}: 숨긴 행 이 앱 [${ourHidden}] / 엑셀 [${theirHidden}]`);
    const host = filterHosts(wb, sheet).find((item) => item.kind === "sheet");
    if (host) {
      const on = [...readFilter(wb, sheet, host).columns].filter(([, item]) => item.kind !== "none").map(([col]) => col - host.range.left + 1);
      const theirs = sheetResult.filter;
      if (!theirs) problems.push(`${sheetResult.name}: 엑셀이 자동 필터를 읽지 못했어요`);
      else if (theirs.range !== rangeToA1(host.range) || [].concat(theirs.on || []).join(",") !== on.join(",")) problems.push(`${sheetResult.name}: 자동 필터 이 앱 ${rangeToA1(host.range)} [${on}] / 엑셀 ${theirs.range} [${[].concat(theirs.on || [])}]`);
    }
    for (const [address, entry] of Object.entries(sheetResult.cells)) {
      const cell = parseA1(address);
      const ours = sheet.value(cell.row, cell.col);
      if (!entry.formula && typeof entry.value !== "number") {
        if (!same(ours, entry.value)) problems.push(`${sheetResult.name}!${address}: 값 이 앱 ${JSON.stringify(ours)} / 엑셀 ${JSON.stringify(entry.value)}`);
        continue;
      }
      compared += entry.formula ? 1 : 0;
      if (!same(ours, entry.value)) problems.push(`${sheetResult.name}!${address} ${entry.formula || ""}: 이 앱 ${ours instanceof FormulaError ? ours.code : JSON.stringify(ours)} / 엑셀 ${JSON.stringify(entry.value)} (${entry.text})`);
    }
  }
  return { name, ok: !problems.length, compared, problems };
};

const files = process.argv.slice(2).map((item) => path.resolve(item));
if (!files.length) {
  for (const [name, wb] of [["함수.xlsx", functionsWorkbook()], ["편집.xlsx", editedWorkbook()], ["사용 안내.xlsx", createGuideWorkbook()], ["필터.xlsx", filterWorkbook()]]) {
    const file = path.join(temp, name);
    fs.writeFileSync(file, saveWorkbook(wb, "xlsx"));
    files.push(file);
  }
}
let failed = 0;
for (const file of files) {
  const report = check(file);
  console.log(`${report.ok ? "✓" : "✗"} ${report.name}${report.compared !== undefined ? ` (수식 ${report.compared}개 비교)` : ""}`);
  for (const problem of report.problems) console.log(`   ${problem}`);
  if (!report.ok) failed += 1;
}
console.log(`시험 파일: ${temp}`);
process.exitCode = failed ? 1 : 0;
