// 인쇄·PDF용 화면: 지금 시트의 쓰인 범위를 표 하나로 그린다 (화면의 가상 스크롤 표는 인쇄에 맞지 않는다).
// 엑셀처럼 눈금선은 빼고 칸 테두리만 그린다. 열 너비·행 높이는 화면 표와 같게 고정하고(그래야 도장 같은 그림이 제자리에 얹힌다),
// 쪽 너비보다 넓으면 통째로 줄인다.
import { cellKey } from "../../xlsx/workbook.js";
import { displayOf } from "../../xlsx/read.js";
import { sheetPictures } from "../../xlsx/drawings.js";
import { autoRowHeights, lookStyle, sheetAxes } from "../grid/geometry.js";
import { PictureBox, pictureRect } from "../lib/pictures.jsx";
import { sheetCharts } from "../../xlsx/charts.js";
import { ChartBox } from "../lib/charts.jsx";
import { chartsheetChart } from "../../xlsx/charts.js";
import { anchorRect, cellPointAt } from "../../xlsx/objects.js";
import { conditionalStyles } from "../../xlsx/condformat.js";
import { CfIcon, conditionalText, withConditional } from "../lib/cfIcons.jsx";

// A4 세로(210mm)에서 좌우 여백(12mm × 2, app.css의 @page)을 뺀 너비(px, 96dpi)
const PAGE_WIDTH = Math.floor(((210 - 24) / 25.4) * 96);

const PrintView = ({ wb, sheet, chartSheet = null }) => {
  // 차트 시트를 보는 중이면 그 차트를 쪽 너비로 인쇄한다
  if (chartSheet) {
    let found = null;
    try {
      found = chartsheetChart(wb, chartSheet);
    } catch {
      found = null;
    }
    if (!found?.chart) return <div className="print-view print-empty">차트를 읽지 못했어요</div>;
    return (
      <div className="print-view" style={{ position: "relative", width: PAGE_WIDTH, height: Math.round(PAGE_WIDTH * 0.7) }}>
        <ChartBox chart={found.chart} name={chartSheet.name} rect={{ left: 0, top: 0, width: PAGE_WIDTH, height: Math.round(PAGE_WIDTH * 0.7) }} />
      </div>
    );
  }
  const pictures = sheetPictures(wb, sheet);
  const charts = sheetCharts(wb, sheet);
  let used = sheet.usedRange({ withStyles: false });
  // 도장처럼 글 없는 칸에 얹힌 그림·차트도 인쇄 범위에 넣는다
  for (const picture of [...pictures, ...charts]) {
    // 끝 칸: 두 칸 고정점은 to, 그 밖(왼쪽 위 칸 + 크기)은 크기로 잰다
    const rect = picture.to ? null : anchorRect(sheet, picture);
    const corner = picture.to || (rect ? cellPointAt(sheet, rect.x + rect.width, rect.y + rect.height) : null);
    if (!corner) continue;
    used = used
      ? { ...used, bottom: Math.max(used.bottom, corner.row), right: Math.max(used.right, corner.col) }
      : { top: 0, left: 0, bottom: corner.row, right: corner.col };
  }
  if (!used) return <div className="print-view print-empty">빈 시트</div>;
  const covered = new Set();
  for (const merge of sheet.meta.merges) {
    for (let r = merge.top; r <= merge.bottom; r += 1) for (let c = merge.left; c <= merge.right; c += 1) if (r !== merge.top || c !== merge.left) covered.add(cellKey(r, c));
  }
  const cols = [];
  for (let col = 0; col <= used.right; col += 1) if (!sheet.colHidden(col)) cols.push(col);
  const rows = [];
  for (let row = 0; row <= used.bottom; row += 1) if (!sheet.rowHidden(row)) rows.push(row);
  const autoRows = autoRowHeights(sheet, (cell) => {
    const shown = displayOf(wb, sheet, cell.row, cell.col);
    return { text: shown.text, look: shown.look };
  });
  const { colStarts, rowStarts } = sheetAxes(sheet, used.bottom + 2, used.right + 2, 100, autoRows);
  // 조건부 서식 (채우기·글자 색·아이콘). 데이터 막대는 인쇄에서 빼고 값만 보인다
  let cfStyles = new Map();
  try {
    cfStyles = conditionalStyles(wb, sheet, { limit: { bottom: used.bottom, right: used.right } });
  } catch {
    cfStyles = new Map();
  }
  const size = (starts, index) => starts[index + 1] - starts[index];
  const tableWidth = cols.reduce((sum, col) => sum + size(colStarts, col), 0);
  const zoom = tableWidth > PAGE_WIDTH ? PAGE_WIDTH / tableWidth : undefined;
  return (
    <div className="print-view" style={{ width: tableWidth, zoom }}>
      {[...pictures.map((item, index) => ({ kind: "picture", item, index })), ...charts.map((item, index) => ({ kind: "chart", item, index }))]
        .sort((a, b) => (a.item.order || 0) - (b.item.order || 0))
        .map(({ kind, item, index }) =>
          kind === "chart" ? (
            <ChartBox key={`chart${index}`} chart={item.chart} name={item.name} rect={pictureRect(item, colStarts, rowStarts, 100)} />
          ) : (
            <PictureBox key={`pic${index}`} wb={wb} picture={item} rect={pictureRect(item, colStarts, rowStarts, 100)} />
          )
        )}
      <table style={{ width: tableWidth }}>
        <colgroup>
          {cols.map((col) => (
            <col key={col} style={{ width: size(colStarts, col) }} />
          ))}
        </colgroup>
        <tbody>
          {rows.map((row) => (
            <tr key={row} style={{ height: size(rowStarts, row) }}>
              {cols.map((col) => {
                if (covered.has(cellKey(row, col))) return null;
                const merge = sheet.mergeAt(row, col);
                const cf = cfStyles.get(cellKey(row, col));
                const shown = conditionalText(displayOf(wb, sheet, row, col), cf, wb.date1904);
                const looked = shown.look ? lookStyle(shown.look, 100, shown.kind === "string" ? "text" : shown.kind) : { style: {} };
                const { horizontal } = looked;
                const style = withConditional(looked.style, cf);
                // 칸(flex) 맞춤 값은 표 칸에서 쓰지 않는다
                const { justifyContent: _justify, alignItems, ...rest } = style;
                // 왼쪽 맞춤 글은 오른쪽 빈 칸으로 넘쳐 보인다 (화면 표·엑셀과 같다)
                const next = sheet.cells.get(cellKey(row, col + 1));
                const spill = !merge && shown.kind === "string" && horizontal === "left" && !rest.whiteSpace && (!next || (next.f === null && (next.v === null || next.v === "")));
                return (
                  <td
                    key={col}
                    colSpan={merge ? merge.right - merge.left + 1 : undefined}
                    rowSpan={merge ? merge.bottom - merge.top + 1 : undefined}
                    style={{ ...rest, color: cf?.font?.color || shown.color || rest.color, overflow: spill ? "visible" : undefined, verticalAlign: alignItems === "flex-start" ? "top" : alignItems === "center" ? "middle" : "bottom" }}
                  >
                    {cf?.icon && <CfIcon shape={cf.icon.shape} color={cf.icon.color} size={12} />}
                    {shown.text}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
};

export default PrintView;
