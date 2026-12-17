// 표 화면의 크기 계산: 열 너비·행 높이(픽셀)의 누적 위치, 위치 → 행·열 찾기, 칸 모양 → CSS.
import { MAX_COLS, MAX_ROWS, ptToPx, widthToPx } from "../../xlsx/workbook.js";

export const HEADER_W = 48;
export const HEADER_H = 24;
export { MAX_COLS, MAX_ROWS };

/** 축(행 또는 열) 하나: starts[i] = i번째의 시작 위치, starts[count] = 끝 */
export const buildAxis = (count, sizeOf) => {
  const starts = new Float64Array(count + 1);
  for (let i = 0; i < count; i += 1) starts[i + 1] = starts[i] + sizeOf(i);
  return starts;
};

/** 위치가 들어 있는 칸 번호 (마지막을 넘으면 마지막) */
export const indexAt = (starts, position) => {
  let lo = 0;
  let hi = starts.length - 2;
  if (position <= 0) return 0;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (starts[mid] <= position) lo = mid;
    else hi = mid - 1;
  }
  return lo;
};

/**
 * 시트의 열·행 축 (확대 비율 적용).
 * @param {Map<number, number>} autoRows 높이를 정하지 않은 행의 내용에 맞춘 높이(px, 100% 기준) — 엑셀처럼 큰 글자·줄 바꿈 칸에 맞춰 늘린다
 */
export const sheetAxes = (sheet, rows, cols, zoom, autoRows = new Map()) => {
  const scale = zoom / 100;
  return {
    colStarts: buildAxis(cols, (col) => (sheet.colHidden(col) ? 0 : Math.max(2, widthToPx(sheet.colWidth(col)) * scale))),
    rowStarts: buildAxis(rows, (row) => (sheet.rowHidden(row) ? 0 : Math.max(2, Math.max(ptToPx(sheet.rowHeight(row)), autoRows.get(row) || 0) * scale))),
  };
};

let measureContext = null;
const textWidth = (text, font) => {
  measureContext ||= document.createElement("canvas").getContext("2d");
  measureContext.font = font;
  return measureContext.measureText(text).width;
};

/**
 * 높이를 직접 정하지 않은 행(customHeight 없음)의 내용 높이(px): 기본보다 큰 글자, 줄 바꿈 칸의 줄 수.
 * @param {(cell) => { text: string, look: object }} show 칸 → 보이는 글과 모양
 */
export const autoRowHeights = (sheet, show) => {
  const heights = new Map();
  for (const cell of sheet.cells.values()) {
    if (!cell.s) continue;
    const meta = sheet.meta.rows.get(cell.row);
    if (meta?.attrs?.customHeight === "1" || meta?.attrs?.customHeight === "true") continue;
    const { text, look } = show(cell);
    if (!text || !look) continue;
    const fontPx = (look.font.size * 96) / 72;
    const lineHeight = fontPx * 1.25;
    let lines = 1;
    if (look.align.wrap) {
      const merge = sheet.mergeAt(cell.row, cell.col);
      let width = 0;
      for (let col = cell.col; col <= (merge ? merge.right : cell.col); col += 1) width += widthToPx(sheet.colWidth(col));
      const font = `${look.font.bold ? "700 " : ""}${fontPx}px "${look.font.name}", "Malgun Gothic", "Pretendard", sans-serif`;
      lines = text.split("\n").reduce((sum, line) => sum + Math.max(1, Math.ceil(textWidth(line, font) / Math.max(10, width - 8))), 0);
    } else if (look.font.size <= 11) continue;
    const height = Math.ceil(lines * lineHeight + 5);
    if (height > (heights.get(cell.row) || 0)) heights.set(cell.row, Math.min(height, 546));
  }
  return heights;
};

const BORDER = {
  thin: "1px solid",
  hair: "1px solid",
  dotted: "1px dotted",
  dashed: "1px dashed",
  dashDot: "1px dashed",
  dashDotDot: "1px dashed",
  mediumDashed: "2px dashed",
  mediumDashDot: "2px dashed",
  mediumDashDotDot: "2px dashed",
  slantDashDot: "2px dashed",
  medium: "2px solid",
  thick: "3px solid",
  double: "3px double",
};

/** 칸 모양(styles.look) → CSS */
export const lookStyle = (look, zoom, kind) => {
  const style = {};
  const font = look.font;
  style.fontFamily = `"${font.name}", "Malgun Gothic", "Pretendard", sans-serif`;
  style.fontSize = `${((font.size * 96) / 72) * (zoom / 100)}px`;
  if (font.bold) style.fontWeight = 700;
  if (font.italic) style.fontStyle = "italic";
  const lines = [font.underline && "underline", font.strike && "line-through"].filter(Boolean);
  if (lines.length) style.textDecoration = lines.join(" ");
  if (font.color) style.color = font.color;
  if (look.fill) style.background = look.fill;
  const horizontal = look.align.horizontal === "general" ? (kind === "number" ? "right" : kind === "boolean" || kind === "error" ? "center" : "left") : look.align.horizontal;
  style.justifyContent = horizontal === "right" ? "flex-end" : horizontal === "center" || horizontal === "centerContinuous" ? "center" : "flex-start";
  style.textAlign = horizontal === "right" ? "right" : horizontal === "center" || horizontal === "centerContinuous" ? "center" : "left";
  style.alignItems = look.align.vertical === "top" ? "flex-start" : look.align.vertical === "center" ? "center" : "flex-end";
  if (look.align.wrap) style.whiteSpace = "pre-wrap";
  if (look.align.indent) style.paddingLeft = `${3 + look.align.indent * 9 * (zoom / 100)}px`;
  for (const side of ["left", "right", "top", "bottom"]) {
    const line = look.border[side];
    if (!line) continue;
    style[`border${side[0].toUpperCase()}${side.slice(1)}`] = `${BORDER[line.style] || "1px solid"} ${line.color || "#000"}`;
  }
  return { style, horizontal };
};
