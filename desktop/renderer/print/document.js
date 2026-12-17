import { pageSlices } from "./pages.js";

const PX = 96 / 25.4, PT = 72 / 25.4;
const MARGIN = 12 * PX, BODY_HEIGHT = (297 - 24) * PX;

/** 같은 표·그림을 행 경계에서 잘라, 미리보기와 인쇄에 같은 쪽들을 쓴다. */
export const sheetPages = (source) => {
  if (!source) throw new Error("인쇄할 시트가 없어요.");
  const rect = source.getBoundingClientRect();
  const scale = Number(getComputedStyle(source).zoom) || 1;
  const rows = [...source.querySelectorAll("table > tbody > tr")];
  const boundaries = [];
  let mergedUntil = 0;
  rows.forEach((row, index) => {
    for (const cell of row.cells) mergedUntil = Math.max(mergedUntil, index + cell.rowSpan);
    if (index + 1 >= mergedUntil) boundaries.push(row.getBoundingClientRect().bottom - rect.top);
  });
  const totalHeight = Math.max(rect.height, source.scrollHeight * scale);
  const template = source.cloneNode(true);
  template.style.position = "absolute";
  template.style.left = "0";
  // CSS zoom은 표의 행 높이·테두리 계산에도 관여한다. transform으로 바꾸면
  // 원본과 행 높이가 달라져 쪽 아래 행들이 잘릴 수 있으므로 같은 zoom을 유지한다.
  template.style.zoom = String(scale);
  template.style.display = "block";
  return pageSlices(totalHeight, BODY_HEIGHT, boundaries).map((slice) => ({
    width: 210 * PT, height: 297 * PT,
    create: () => {
      const clip = document.createElement("div");
      clip.style.cssText = `position:absolute;left:${MARGIN}px;top:${MARGIN}px;width:${(210 - 24) * PX}px;height:${slice.height}px;overflow:hidden`;
      const content = template.cloneNode(true);
      content.style.top = `${-slice.top / scale}px`;
      clip.append(content);
      return clip;
    },
  }));
};
