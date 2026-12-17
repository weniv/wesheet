// 수식을 치는 중 칸 가리키기 (renderer/lib/pointRef.js)
import test from "node:test";
import assert from "node:assert/strict";
import { canPoint, insertPoint } from "../desktop/renderer/lib/pointRef.js";

test("가리키기: 넣을 수 있는 자리, 넣고 바꾸고 범위로 늘리기", () => {
  assert.equal(canPoint("=", 1), true);
  assert.equal(canPoint("=SUM(", 5), true);
  assert.equal(canPoint("=A1+ ", 5), true, "연산자 뒤 빈칸");
  assert.equal(canPoint("=A1", 3), false, "참조 바로 뒤는 아님 (누르면 편집을 끝낸다)");
  assert.equal(canPoint("합계", 2), false, "수식이 아니면 아님");
  assert.equal(canPoint('="a,', 4), false, "따옴표 안");
  let state = insertPoint({ text: "=SUM()", caret: 5, point: null }, { anchor: { row: 1, col: 1 }, cell: { row: 1, col: 1 } });
  assert.deepEqual(state, { text: "=SUM(B2)", point: { start: 5, end: 7, anchor: { row: 1, col: 1 }, cell: { row: 1, col: 1 } } });
  assert.equal(canPoint(state.text, 7, state.point), true, "방금 넣은 참조 끝이면 바꿀 수 있다");
  state = insertPoint({ text: state.text, caret: 7, point: state.point }, { anchor: { row: 1, col: 1 }, cell: { row: 4, col: 2 } });
  assert.equal(state.text, "=SUM(B2:C5)");
  state = insertPoint({ text: state.text, caret: state.point.end, point: state.point }, { anchor: { row: 0, col: 0 }, cell: { row: 0, col: 0 } });
  assert.equal(state.text, "=SUM(A1)");
});

test("F4: 커서 자리 참조의 $ 고정을 돌린다 (범위는 두 끝을 함께, 함수 이름·따옴표 안은 그대로)", async () => {
  const { cycleReference } = await import("../desktop/renderer/lib/pointRef.js");
  let state = cycleReference("=B2", 3);
  assert.deepEqual(state, { text: "=$B$2", caret: 5 });
  state = cycleReference(state.text, state.caret);
  assert.equal(state.text, "=B$2");
  state = cycleReference(state.text, state.caret);
  assert.equal(state.text, "=$B2");
  state = cycleReference(state.text, state.caret);
  assert.equal(state.text, "=B2");
  assert.equal(cycleReference("=SUM(A1:B3)+C1", 8).text, "=SUM($A$1:$B$3)+C1", "범위 안 커서");
  assert.equal(cycleReference("=SUM(A1:B3)+C1", 14).text, "=SUM(A1:B3)+$C$1");
  assert.equal(cycleReference("='표 1'!A1", 9).text, "='표 1'!$A$1", "시트 이름은 그대로");
  assert.equal(cycleReference("=LOG10(5)", 6), null, "함수 이름은 참조가 아니다");
  assert.equal(cycleReference('="A1"', 4), null, "따옴표 안");
  assert.equal(cycleReference("A1", 2), null, "수식이 아니면 없음");
});
