// 수식 칠 때 함수 이름 자동 완성·인수 도움말 (renderer/lib/formulaHelp.js)
import test from "node:test";
import assert from "node:assert/strict";
import { SIGNATURES, acceptFunction, formulaContext, isKnownFunction, signatureParts, suggestFunctions } from "../desktop/renderer/lib/formulaHelp.js";

test("함수 이름 앞부분: 자주 쓰는 함수 먼저, 참조·시트 이름·따옴표 안은 아님", () => {
  assert.deepEqual(formulaContext("=su", 3), { prefix: "su", start: 1, fn: null, arg: 0 });
  assert.deepEqual(suggestFunctions("su").slice(0, 6), ["SUBSTITUTE", "SUBTOTAL", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT"], "인수 설명이 있는(자주 쓰는) 함수 먼저");
  assert.equal(suggestFunctions("sum")[0], "SUM", "친 이름 그대로인 것이 먼저");
  assert.equal(formulaContext("=A1", 3).prefix, "", "칸 참조는 함수 이름이 아니다");
  assert.equal(formulaContext("=Sheet1!A", 9).prefix, "");
  assert.equal(formulaContext('="su', 4), null, "따옴표 안");
  assert.equal(formulaContext("su", 2), null, "수식이 아니면");
  assert.deepEqual(suggestFunctions("SUM").includes("SUM"), true);
  assert.deepEqual(suggestFunctions("XLOOKUP"), [], "다 친 이름 하나뿐이면 목록이 없다");
});

test("인수 도움말: 감싼 함수와 몇 번째 인수 (안쪽 괄호·따옴표 안 쉼표는 세지 않는다)", () => {
  assert.deepEqual(formulaContext('=SUMIF(A1:A5,">3",B', 20).fn, "SUMIF");
  assert.equal(formulaContext('=SUMIF(A1:A5,">3",B', 20).arg, 2);
  assert.equal(formulaContext("=IF(SUM(A1,A2)>3,", 17).fn, "IF");
  assert.equal(formulaContext("=IF(SUM(A1,A2)>3,", 17).arg, 1);
  assert.equal(formulaContext('=IF(A1=",",', 11).arg, 1, "따옴표 안 쉼표");
  assert.deepEqual(signatureParts("VLOOKUP", 2).map((part) => part.current), [false, false, true, false]);
  assert.equal(signatureParts("SUM", 5).find((part) => part.current).text, "[수2]", "되풀이 인수");
  assert.equal(signatureParts("BAHTTEXT", 0), null, "설명이 없는 함수");
});

test("고르면 'NAME('으로 바꾸고 커서는 괄호 뒤", () => {
  assert.deepEqual(acceptFunction("=su", 3, 1, "SUM"), { text: "=SUM(", caret: 5 });
  assert.deepEqual(acceptFunction("=1+vl(A1)", 5, 3, "VLOOKUP"), { text: "=1+VLOOKUP(A1)", caret: 11 });
  for (const name of Object.keys(SIGNATURES)) assert.ok(isKnownFunction(name), `${name}은 계산기가 아는 함수`);
});

test("닫지 않은 괄호는 넣을 때 닫는다 (따옴표 안 괄호는 세지 않는다)", async () => {
  const { closeParens } = await import("../desktop/renderer/lib/formulaHelp.js");
  assert.equal(closeParens("=SUM(B2:B6"), "=SUM(B2:B6)");
  assert.equal(closeParens("=IF(A1>0,ROUND(A1,0"), "=IF(A1>0,ROUND(A1,0))");
  assert.equal(closeParens('=A1&"("'), '=A1&"("');
  assert.equal(closeParens("(괄호"), "(괄호", "수식이 아니면 그대로");
});
