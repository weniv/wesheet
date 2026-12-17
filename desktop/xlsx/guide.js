// 처음 켤 때 여는 사용 안내 파일. '사용 안내' 시트와 수식이 든 '예시' 시트를 엔진으로 만든다.
import { createBlankWorkbook } from "./blank.js";
import { addSheet, fillFormula, formatRange, setColumnWidth, setFreeze, writeFormulas, writeValues } from "./ops.js";
import { recalculate } from "./calc.js";

const GUIDE = [
  ["wesheet 사용 안내"],
  [""],
  ["무엇을 하나요", "xlsx·csv 시트를 열고 고쳐요. Claude·ChatGPT에 연결하면 AI가 시트를 고치는 모습을 이 화면에서 바로 볼 수 있어요."],
  ["파일", "xlsx·xlsm(매크로는 실행하지 않고 그대로 둬요)·csv·tsv를 열어요. 옛 .xls는 엑셀에서 .xlsx로 저장한 뒤 열어 주세요."],
  ["고치지 않은 곳은 그대로", "저장할 때 고친 칸만 새로 쓰고, 차트·피벗·조건부 서식 같은 나머지는 원래 파일 그대로 둬요."],
  ["칸에 쓰기", "칸을 고르고 바로 치거나, 두 번 누르거나 F2로 고쳐요. =로 시작하면 수식이에요. 010·00123처럼 앞이 0인 숫자는 글자로 지켜요."],
  ["채우기", "고른 칸 오른쪽 아래의 작은 네모를 끌면 1, 2, 3…·날짜·요일·\"항목1\" 같은 값이 이어지고, 수식은 칸마다 옮겨져요. 두 번 누르면 옆 열 끝까지 채워요."],
  ["단축키", "Ctrl+Z 되돌리기 · Ctrl+C/V 복사·붙여넣기 · Ctrl+D 아래로 채우기 · Ctrl+B 굵게 · Ctrl+방향키 데이터 끝으로 · Ctrl+F 찾기"],
  ["AI 연결", "메뉴 AI → Claude Desktop에 연결…(터미널에서 쓰는 Claude Code는 Claude Code에 연결…) 에서 AI가 볼 폴더를 고르면 돼요. AI → Claude Code 열기를 누르면 새 터미널 창에 Claude Code가 이 파일의 폴더에서 열려요. 고친 칸은 잠시 파랗게 보이고, Ctrl+Z로 되돌려요. 저장은 내가 할 때만 돼요."],
  ["AI에게 부탁해 보기", "\"지금 보는 시트에 합계 행을 넣어 줘\", \"점수 열을 큰 순서로 정렬해 줘\", \"부서별 인원 표를 새 시트에 만들어 줘\""],
  ["개인정보", "AI가 읽은 시트 내용은 Claude·ChatGPT로 보내져요. 개인정보가 든 시트는 AI가 볼 폴더에 두지 않는 것이 좋아요."],
];

/** @returns {import("./workbook.js").Workbook} */
export const createGuideWorkbook = ({ appVersion = "" } = {}) => {
  const wb = createBlankWorkbook({ sheetName: "사용 안내", title: "wesheet 사용 안내", appVersion });
  wb.begin("guide");
  const guide = wb.worksheets[0];
  writeValues(wb, guide, 0, 0, GUIDE);
  formatRange(wb, guide, { top: 0, left: 0, bottom: 0, right: 0 }, { bold: true, size: 16 });
  formatRange(wb, guide, { top: 2, left: 0, bottom: GUIDE.length - 1, right: 0 }, { bold: true, vertical: "top" });
  formatRange(wb, guide, { top: 2, left: 1, bottom: GUIDE.length - 1, right: 1 }, { wrap: true, vertical: "top" });
  setColumnWidth(wb, guide, 0, 0, 24);
  setColumnWidth(wb, guide, 1, 1, 90);

  const sample = addSheet(wb, "예시");
  writeValues(wb, sample, 0, 0, [
    ["이름", "부서", "1분기", "2분기", "3분기", "합계", "평균"],
    ["김하늘", "교육", 120, 135, 150],
    ["이바다", "개발", 98, 110, 125],
    ["박들판", "영업", 143, 128, 160],
    ["최구름", "교육", 87, 102, 118],
  ]);
  fillFormula(wb, sample, { top: 1, left: 5, bottom: 4, right: 5 }, "=SUM(C2:E2)");
  fillFormula(wb, sample, { top: 1, left: 6, bottom: 4, right: 6 }, "=ROUND(AVERAGE(C2:E2),1)");
  writeValues(wb, sample, 5, 0, [["합계"]]);
  fillFormula(wb, sample, { top: 5, left: 2, bottom: 5, right: 5 }, "=SUM(C2:C5)");
  writeValues(wb, sample, 7, 0, [["교육 부서 합계"]]);
  writeFormulas(wb, sample, [{ row: 7, col: 5, formula: '=SUMIF(B2:B5,"교육",F2:F5)' }]);
  formatRange(wb, sample, { top: 0, left: 0, bottom: 0, right: 6 }, { bold: true, fill: "#EEF2F7", border: "bottom", horizontal: "center" });
  formatRange(wb, sample, { top: 5, left: 0, bottom: 5, right: 6 }, { bold: true, border: "top" });
  formatRange(wb, sample, { top: 1, left: 2, bottom: 7, right: 5 }, { numFmt: "#,##0" });
  setFreeze(wb, sample, 1, 0);
  wb.commit();
  recalculate(wb);
  return wb;
};
