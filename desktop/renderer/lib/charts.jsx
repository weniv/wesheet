// 시트 차트를 SVG로 그린다 (xlsx/charts.js가 읽은 모양). 칸을 누르는 데 방해되지 않게 마우스는 통과시킨다.
// 엑셀과 똑같이 그리기보다, 같은 데이터·색·종류를 알아보기 쉽게 보이는 것을 목표로 한다.
import { useLayoutEffect, useRef, useState } from "react";
import { chartsheetChart, niceScale } from "../../xlsx/charts.js";
import { formatValue } from "../../xlsx/numfmt.js";

const FONT = '"Pretendard", "Malgun Gothic", sans-serif';
const TEXT = "#404040";
const GRID = "#D9D9D9";
const ACCENTS = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363", "#997300"];

const label = (value, format) => {
  if (value === null || value === undefined) return "";
  try {
    return formatValue(value, format || "General").text;
  } catch {
    return String(value);
  }
};

/** 글을 대략 잰다 (한글은 넓게) */
const textWidth = (text, size) => [...String(text)].reduce((sum, ch) => sum + (/[ㄱ-힝]/.test(ch) ? size : size * 0.58), 0);
const clip = (text, width, size) => {
  let out = String(text);
  if (textWidth(out, size) <= width) return out;
  while (out.length > 1 && textWidth(`${out}…`, size) > width) out = out.slice(0, -1);
  return `${out}…`;
};

/** 낱말 사이에서 줄을 바꿔 width 안에 넣는다. maxLines로 모자라거나 한 낱말이 더 길면 null */
export const wrapLabel = (text, width, size, maxLines = 2) => {
  const lines = [];
  for (const word of String(text).split(/\s+/).filter(Boolean)) {
    if (textWidth(word, size) > width) return null;
    const joined = lines.length ? `${lines[lines.length - 1]} ${word}` : word;
    if (lines.length && textWidth(joined, size) <= width) lines[lines.length - 1] = joined;
    else lines.push(word);
  }
  return lines.length <= maxLines ? (lines.length ? lines : [""]) : null;
};

const pointColor = (plot, series, index, seriesIndex) => {
  const own = series.points.find((item) => item.index === index)?.color;
  if (own) return own;
  if (plot.varyColors && (plot.series.length === 1 || plot.type === "pie" || plot.type === "doughnut")) return ACCENTS[index % ACCENTS.length];
  return series.color || ACCENTS[seriesIndex % ACCENTS.length];
};

/** 막대·꺾은선·영역 (범주 축이 있는 차트) */
const CategoryPlot = ({ plots, box, categories, valueFormat }) => {
  const horizontal = plots.some((plot) => plot.type === "bar" && plot.barDir === "bar");
  const count = Math.max(1, categories.length);
  // 값 범위 (누적은 합으로)
  let low = Infinity;
  let high = -Infinity;
  let percent = false;
  for (const plot of plots) {
    if (plot.grouping === "percentStacked") {
      percent = true;
      low = Math.min(low, 0);
      high = Math.max(high, 1);
      continue;
    }
    if (plot.grouping === "stacked") {
      for (let i = 0; i < count; i += 1) {
        let up = 0;
        let down = 0;
        for (const series of plot.series) {
          const value = series.values[i] ?? 0;
          if (value >= 0) up += value;
          else down += value;
        }
        high = Math.max(high, up);
        low = Math.min(low, down);
      }
      continue;
    }
    for (const series of plot.series) for (const value of series.values) if (value !== null && Number.isFinite(value)) [low, high] = [Math.min(low, value), Math.max(high, value)];
  }
  if (!Number.isFinite(low)) [low, high] = [0, 1];
  const axis = plots.flatMap((plot) => plot.axes).find((item) => item.kind === "valAx") || {};
  const scale = niceScale(axis.min ?? low, axis.max ?? high, { includeZero: axis.min === null || axis.min === undefined || axis.min <= 0 });
  if (axis.min !== null && axis.min !== undefined) scale.min = axis.min;
  if (axis.max !== null && axis.max !== undefined) scale.max = axis.max;
  const format = percent ? "0%" : axis.format || valueFormat;
  const ticks = [];
  for (let value = scale.min; value <= scale.max + scale.step / 1000; value += scale.step) ticks.push(Number(value.toPrecision(12)));
  // 축 글자 자리
  const tickWidth = Math.max(...ticks.map((value) => textWidth(label(value, format), 9))) + 6;
  const catAxis = plots.flatMap((plot) => plot.axes).find((item) => item.kind === "catAx" || item.kind === "dateAx") || {};
  const valueDeleted = axis.deleted;
  const catDeleted = catAxis.deleted;
  // 항목 이름이 한 줄에 다 안 들어가면 엑셀처럼 두 줄로 나눈다. 두 줄로도 안 되면 예전처럼 건너뛴다
  const slotWidth = (box.width - 6 - (valueDeleted ? 4 : tickWidth)) / count;
  const tight = !horizontal && !catDeleted && categories.some((item) => textWidth(item, 9) + 4 > slotWidth);
  const wrapped = tight ? categories.map((item) => wrapLabel(item, slotWidth - 4, 9)) : null;
  const catLines = wrapped && wrapped.every(Boolean) ? wrapped : null;
  const area = horizontal
    ? { left: box.left + (catDeleted ? 4 : Math.min(box.width * 0.3, Math.max(...categories.map((item) => textWidth(item, 9))) + 8)), top: box.top + 4, right: box.left + box.width - 6, bottom: box.top + box.height - (valueDeleted ? 4 : 16) }
    : { left: box.left + (valueDeleted ? 4 : tickWidth), top: box.top + 6, right: box.left + box.width - 6, bottom: box.top + box.height - (catDeleted ? 4 : catLines ? 29 : 18) };
  const span = scale.max - scale.min || 1;
  const valuePos = (value) => {
    const ratio = (Math.max(scale.min, Math.min(scale.max, value)) - scale.min) / span;
    return horizontal ? area.left + ratio * (area.right - area.left) : area.bottom - ratio * (area.bottom - area.top);
  };
  const slot = ((horizontal ? area.bottom - area.top : area.right - area.left) || 1) / count;
  // 가로 막대는 첫 범주가 아래 (엑셀 기본)
  const slotStart = (index) => (horizontal ? area.bottom - (index + 1) * slot : area.left + index * slot);
  const items = [];
  // 눈금선과 값 글자
  ticks.forEach((value, i) => {
    const at = valuePos(value);
    if (axis.gridlines !== false) items.push(horizontal ? <line key={`g${i}`} x1={at} x2={at} y1={area.top} y2={area.bottom} stroke={GRID} strokeWidth="0.8" /> : <line key={`g${i}`} x1={area.left} x2={area.right} y1={at} y2={at} stroke={GRID} strokeWidth="0.8" />);
    if (!valueDeleted) {
      items.push(
        horizontal ? (
          <text key={`t${i}`} x={at} y={area.bottom + 11} fontSize="9" textAnchor="middle" fill={TEXT}>
            {label(value, format)}
          </text>
        ) : (
          <text key={`t${i}`} x={area.left - 4} y={at + 3} fontSize="9" textAnchor="end" fill={TEXT}>
            {label(value, format)}
          </text>
        )
      );
    }
  });
  // 범주 글자 (겹치면 건너뛴다)
  if (!catDeleted) {
    const every = catLines ? 1 : Math.max(1, Math.ceil(categories.reduce((max, item) => Math.max(max, horizontal ? 12 : textWidth(item, 9) + 4), 0) / slot));
    categories.forEach((item, i) => {
      if (i % every) return;
      items.push(
        horizontal ? (
          <text key={`c${i}`} x={area.left - 4} y={slotStart(i) + slot / 2 + 3} fontSize="9" textAnchor="end" fill={TEXT}>
            {clip(item, area.left - box.left - 6, 9)}
          </text>
        ) : (
          <text key={`c${i}`} x={slotStart(i) + slot / 2} y={area.bottom + 12} fontSize="9" textAnchor="middle" fill={TEXT}>
            {catLines ? catLines[i].map((line, row) => <tspan key={row} x={slotStart(i) + slot / 2} dy={row ? 11 : 0}>{line}</tspan>) : clip(item, slot * every - 2, 9)}
          </text>
        )
      );
    });
  }
  const zero = valuePos(Math.max(scale.min, Math.min(scale.max, 0)));
  items.push(horizontal ? <line key="axis" x1={zero} x2={zero} y1={area.top} y2={area.bottom} stroke="#BFBFBF" /> : <line key="axis" x1={area.left} x2={area.right} y1={zero} y2={zero} stroke="#BFBFBF" />);

  let seriesIndex = 0;
  for (const plot of plots) {
    const n = plot.series.length;
    if (plot.type === "bar") {
      const stacked = plot.grouping === "stacked" || plot.grouping === "percentStacked";
      const gap = plot.gapWidth / 100;
      const groups = stacked ? 1 : n;
      const barSize = slot / (groups + gap);
      for (let i = 0; i < count; i += 1) {
        let up = 0;
        let down = 0;
        const total = plot.series.reduce((sum, series) => sum + Math.abs(series.values[i] ?? 0), 0) || 1;
        plot.series.forEach((series, s) => {
          const raw = series.values[i];
          if (raw === null || raw === undefined) return;
          const value = plot.grouping === "percentStacked" ? raw / total : raw;
          let from = 0;
          let to = value;
          if (stacked) {
            if (value >= 0) [from, to] = [up, up + value];
            else [from, to] = [down, down + value];
            if (value >= 0) up += value;
            else down += value;
          }
          const offset = slotStart(i) + (slot - barSize * groups) / 2 + (stacked ? 0 : s * barSize);
          const a = valuePos(from);
          const b = valuePos(to);
          const color = pointColor(plot, series, i, seriesIndex + s);
          items.push(
            horizontal ? (
              <rect key={`b${seriesIndex + s}-${i}`} x={Math.min(a, b)} y={offset} width={Math.abs(b - a)} height={Math.max(1, barSize * 0.98)} fill={series.noFill ? "none" : color} stroke={series.noLine ? "none" : undefined} />
            ) : (
              <rect key={`b${seriesIndex + s}-${i}`} x={offset} y={Math.min(a, b)} width={Math.max(1, barSize * 0.98)} height={Math.abs(b - a)} fill={series.noFill ? "none" : color} />
            )
          );
          if (series.showValues) {
            items.push(
              <text key={`v${seriesIndex + s}-${i}`} x={horizontal ? Math.max(a, b) + 3 : offset + barSize / 2} y={horizontal ? offset + barSize / 2 + 3 : Math.min(a, b) - 3} fontSize="8.5" textAnchor={horizontal ? "start" : "middle"} fill={TEXT}>
                {label(raw, series.format)}
              </text>
            );
          }
        });
      }
    } else {
      // 꺾은선·영역
      const stacked = plot.grouping === "stacked" || plot.grouping === "percentStacked";
      const base = new Array(count).fill(0);
      plot.series.forEach((series, s) => {
        const totals = Array.from({ length: count }, (_, i) => plot.series.reduce((sum, item) => sum + Math.abs(item.values[i] ?? 0), 0) || 1);
        const points = [];
        for (let i = 0; i < count; i += 1) {
          const raw = series.values[i];
          if (raw === null || raw === undefined) {
            points.push(null);
            continue;
          }
          const value = plot.grouping === "percentStacked" ? raw / totals[i] : raw;
          const top = stacked ? base[i] + value : value;
          points.push({ x: slotStart(i) + slot / 2, y: valuePos(top), base: valuePos(stacked ? base[i] : Math.max(scale.min, Math.min(scale.max, 0))), raw });
          if (stacked) base[i] += value;
        }
        const color = series.lineColor || ACCENTS[(seriesIndex + s) % ACCENTS.length];
        const present = points.filter(Boolean);
        if (plot.type === "area" && present.length) {
          const outline = [...present.map((p) => `${p.x},${p.y}`), ...[...present].reverse().map((p) => `${p.x},${p.base}`)].join(" ");
          items.push(<polygon key={`a${seriesIndex + s}`} points={outline} fill={series.color || color} fillOpacity={stacked ? 1 : 0.75} />);
        } else if (present.length) {
          if (!series.noLine) items.push(<polyline key={`l${seriesIndex + s}`} points={present.map((p) => `${p.x},${p.y}`).join(" ")} fill="none" stroke={color} strokeWidth={series.lineWidth || 2} strokeLinejoin="round" />);
          if (series.marker !== "none") present.forEach((p, i) => items.push(<circle key={`m${seriesIndex + s}-${i}`} cx={p.x} cy={p.y} r="2.6" fill={color} />));
        }
        if (series.showValues) present.forEach((p, i) => items.push(<text key={`lv${seriesIndex + s}-${i}`} x={p.x} y={p.y - 5} fontSize="8.5" textAnchor="middle" fill={TEXT}>{label(p.raw, series.format)}</text>));
      });
    }
    seriesIndex += n;
  }
  return <g>{items}</g>;
};

/** 원형·도넛 */
const PiePlot = ({ plot, box }) => {
  const series = plot.series[0];
  if (!series) return null;
  const values = series.values.map((value) => (value && value > 0 ? value : 0));
  const total = values.reduce((sum, value) => sum + value, 0);
  const cx = box.left + box.width / 2;
  const cy = box.top + box.height / 2;
  const r = Math.max(4, Math.min(box.width, box.height) / 2 - 4);
  const inner = plot.type === "doughnut" ? (r * Math.max(10, Math.min(90, plot.holeSize))) / 100 : 0;
  let angle = ((plot.firstSliceAng || 0) * Math.PI) / 180;
  const items = [];
  if (!total) return <circle cx={cx} cy={cy} r={r} fill="none" stroke={GRID} />;
  values.forEach((value, i) => {
    if (!value) return;
    const sweep = (value / total) * Math.PI * 2;
    const start = angle;
    const end = angle + sweep;
    angle = end;
    const color = pointColor({ ...plot, varyColors: plot.varyColors !== false }, series, i, 0);
    const point = (a, radius) => [cx + radius * Math.sin(a), cy - radius * Math.cos(a)];
    const large = sweep > Math.PI ? 1 : 0;
    const [x1, y1] = point(start, r);
    const [x2, y2] = point(end, r);
    let d;
    if (sweep >= Math.PI * 2 - 1e-6) {
      d = inner ? `M${cx},${cy - r}A${r},${r} 0 1 1 ${cx - 0.01},${cy - r}ZM${cx},${cy - inner}A${inner},${inner} 0 1 0 ${cx + 0.01},${cy - inner}Z` : `M${cx},${cy - r}A${r},${r} 0 1 1 ${cx - 0.01},${cy - r}Z`;
    } else if (inner) {
      const [x3, y3] = point(end, inner);
      const [x4, y4] = point(start, inner);
      d = `M${x1},${y1}A${r},${r} 0 ${large} 1 ${x2},${y2}L${x3},${y3}A${inner},${inner} 0 ${large} 0 ${x4},${y4}Z`;
    } else d = `M${cx},${cy}L${x1},${y1}A${r},${r} 0 ${large} 1 ${x2},${y2}Z`;
    items.push(<path key={`p${i}`} d={d} fill={color} stroke="#fff" strokeWidth="1" fillRule="evenodd" />);
    if (series.showPercent || series.showValues) {
      const [lx, ly] = point(start + sweep / 2, inner ? (r + inner) / 2 : r * 0.62);
      items.push(
        <text key={`pl${i}`} x={lx} y={ly + 3} fontSize="9" textAnchor="middle" fill="#fff" fontWeight="600">
          {series.showPercent ? `${Math.round((value / total) * 100)}%` : label(series.values[i], series.format)}
        </text>
      );
    }
  });
  return <g>{items}</g>;
};

/** 분산형 (XY) */
const ScatterPlot = ({ plot, box }) => {
  const all = plot.series.flatMap((series) => series.values.map((value, i) => ({ x: series.xValues?.[i] ?? i + 1, y: value }))).filter((p) => Number.isFinite(p.x) && Number.isFinite(p.y));
  if (!all.length) return null;
  const xs = niceScale(Math.min(...all.map((p) => p.x)), Math.max(...all.map((p) => p.x)), { includeZero: false });
  const ys = niceScale(Math.min(...all.map((p) => p.y)), Math.max(...all.map((p) => p.y)));
  const area = { left: box.left + 34, top: box.top + 6, right: box.left + box.width - 8, bottom: box.top + box.height - 16 };
  const px = (x) => area.left + ((x - xs.min) / (xs.max - xs.min || 1)) * (area.right - area.left);
  const py = (y) => area.bottom - ((y - ys.min) / (ys.max - ys.min || 1)) * (area.bottom - area.top);
  const items = [];
  for (let y = ys.min; y <= ys.max + ys.step / 1000; y += ys.step) {
    items.push(<line key={`gy${y}`} x1={area.left} x2={area.right} y1={py(y)} y2={py(y)} stroke={GRID} strokeWidth="0.8" />);
    items.push(<text key={`ty${y}`} x={area.left - 4} y={py(y) + 3} fontSize="9" textAnchor="end" fill={TEXT}>{label(Number(y.toPrecision(12)), "General")}</text>);
  }
  for (let x = xs.min; x <= xs.max + xs.step / 1000; x += xs.step) items.push(<text key={`tx${x}`} x={px(x)} y={area.bottom + 12} fontSize="9" textAnchor="middle" fill={TEXT}>{label(Number(x.toPrecision(12)), "General")}</text>);
  items.push(<line key="ax" x1={area.left} x2={area.right} y1={area.bottom} y2={area.bottom} stroke="#BFBFBF" />);
  plot.series.forEach((series, s) => {
    const points = series.values.map((value, i) => ({ x: series.xValues?.[i] ?? i + 1, y: value })).filter((p) => Number.isFinite(p.x) && Number.isFinite(p.y));
    const color = series.lineColor || ACCENTS[s % ACCENTS.length];
    if (!series.noLine && plot.scatterStyle !== "marker" && points.length > 1) items.push(<polyline key={`sl${s}`} points={points.map((p) => `${px(p.x)},${py(p.y)}`).join(" ")} fill="none" stroke={color} strokeWidth={series.lineWidth || 1.5} />);
    if (series.marker !== "none") points.forEach((p, i) => items.push(<circle key={`sm${s}-${i}`} cx={px(p.x)} cy={py(p.y)} r="2.8" fill={series.color || color} />));
  });
  return <g>{items}</g>;
};

/** 방사형 */
const RadarPlot = ({ plot, box, categories }) => {
  const count = Math.max(3, categories.length);
  const values = plot.series.flatMap((series) => series.values).filter((value) => Number.isFinite(value));
  const scale = niceScale(0, Math.max(0, ...values));
  const cx = box.left + box.width / 2;
  const cy = box.top + box.height / 2 + 4;
  const r = Math.max(4, Math.min(box.width, box.height) / 2 - 18);
  const at = (i, value) => {
    const angle = (i / count) * Math.PI * 2;
    const radius = (value / (scale.max || 1)) * r;
    return [cx + radius * Math.sin(angle), cy - radius * Math.cos(angle)];
  };
  const items = [];
  for (let v = scale.step; v <= scale.max + scale.step / 1000; v += scale.step) items.push(<polygon key={`rg${v}`} points={Array.from({ length: count }, (_, i) => at(i, v).join(",")).join(" ")} fill="none" stroke={GRID} strokeWidth="0.8" />);
  categories.forEach((item, i) => {
    const [x, y] = at(i, scale.max * 1.12);
    items.push(<text key={`rc${i}`} x={x} y={y + 3} fontSize="9" textAnchor="middle" fill={TEXT}>{clip(item, 60, 9)}</text>);
  });
  plot.series.forEach((series, s) => {
    const color = series.lineColor || ACCENTS[s % ACCENTS.length];
    const points = Array.from({ length: count }, (_, i) => at(i, series.values[i] ?? 0).join(",")).join(" ");
    items.push(<polygon key={`rs${s}`} points={points} fill="none" stroke={color} strokeWidth="2" />);
  });
  return <g>{items}</g>;
};

/** 범례 항목: 원형은 범주마다, 나머지는 계열마다 */
const legendEntries = (chart, categories) => {
  const pie = chart.plots.find((plot) => plot.type === "pie" || plot.type === "doughnut");
  if (pie && chart.plots.length === 1 && pie.series[0]) return categories.map((item, i) => ({ name: item, color: pointColor({ ...pie, varyColors: pie.varyColors !== false }, pie.series[0], i, 0) }));
  let index = 0;
  return chart.plots.flatMap((plot) =>
    plot.series.map((series) => {
      const entry = { name: series.name, color: plot.type === "line" || plot.type === "scatter" || plot.type === "radar" ? series.lineColor : pointColor(plot, series, -1, index), line: plot.type === "line" || plot.type === "scatter" || plot.type === "radar" };
      index += 1;
      return entry;
    })
  );
};

/** 차트 하나 (rect: 시트 위 자리 px) */
export const ChartBox = ({ chart, rect, name }) => {
  if (!chart || rect.width <= 4 || rect.height <= 4) return null;
  const width = rect.width;
  const height = rect.height;
  const pad = 8;
  const titleSize = Math.min(14, Math.max(10, height / 18));
  const firstWithCats = chart.plots.flatMap((plot) => plot.series).find((series) => series.categories?.length);
  const length = Math.max(0, ...chart.plots.flatMap((plot) => plot.series.map((series) => series.values.length)));
  const categories = firstWithCats ? firstWithCats.categories.slice(0, Math.max(length, firstWithCats.categories.length)) : Array.from({ length }, (_, i) => String(i + 1));
  const entries = chart.legend ? legendEntries(chart, categories) : [];
  const side = chart.legend && (chart.legend.position === "r" || chart.legend.position === "l");
  const legendWidth = side ? Math.min(width * 0.3, Math.max(...entries.map((item) => textWidth(item.name, 9))) + 22) : 0;
  const legendRows = !side && entries.length ? Math.max(1, Math.ceil(entries.reduce((sum, item) => sum + textWidth(item.name, 9) + 22, 0) / (width - pad * 2))) : 0;
  const top = pad + (chart.title ? titleSize + 8 : 0) + (chart.legend?.position === "t" ? legendRows * 14 : 0);
  const box = {
    left: pad + (chart.legend?.position === "l" ? legendWidth : 0),
    top,
    width: width - pad * 2 - legendWidth,
    height: height - top - pad - (chart.legend?.position === "b" || (!side && chart.legend && chart.legend.position !== "t") ? legendRows * 14 + 4 : 0),
  };
  const plots = chart.plots;
  const categoryPlots = plots.filter((plot) => ["bar", "line", "area"].includes(plot.type));
  const valueFormat = categoryPlots.flatMap((plot) => plot.series).find((series) => series.format && series.format !== "General")?.format || "General";
  const legendItems = [];
  if (chart.legend && entries.length) {
    if (side) {
      const x = chart.legend.position === "l" ? pad : width - pad - legendWidth + 6;
      const startY = top + Math.max(0, (box.height - entries.length * 14) / 2);
      entries.forEach((item, i) => {
        const y = startY + i * 14;
        legendItems.push(item.line ? <line key={`k${i}`} x1={x} x2={x + 12} y1={y + 5} y2={y + 5} stroke={item.color} strokeWidth="2" /> : <rect key={`k${i}`} x={x} y={y} width="9" height="9" fill={item.color} />);
        legendItems.push(<text key={`n${i}`} x={x + 15} y={y + 8} fontSize="9" fill={TEXT}>{clip(item.name, legendWidth - 22, 9)}</text>);
      });
    } else {
      let x = pad;
      let row = 0;
      const baseY = chart.legend.position === "t" ? pad + (chart.title ? titleSize + 8 : 0) : height - pad - legendRows * 14 + 2;
      const rowWidth = entries.reduce((sum, item) => sum + textWidth(item.name, 9) + 22, 0) / legendRows;
      x = Math.max(pad, (width - rowWidth) / 2);
      entries.forEach((item, i) => {
        const w = textWidth(item.name, 9) + 22;
        if (x + w > width - pad && x > pad) {
          row += 1;
          x = pad;
        }
        const y = baseY + row * 14;
        legendItems.push(item.line ? <line key={`k${i}`} x1={x} x2={x + 12} y1={y + 5} y2={y + 5} stroke={item.color} strokeWidth="2" /> : <rect key={`k${i}`} x={x} y={y} width="9" height="9" fill={item.color} />);
        legendItems.push(<text key={`n${i}`} x={x + 15} y={y + 8} fontSize="9" fill={TEXT}>{item.name}</text>);
        x += w;
      });
    }
  }
  let body = null;
  if (categoryPlots.length) body = <CategoryPlot plots={categoryPlots} box={box} categories={categories} valueFormat={valueFormat} />;
  else if (plots[0]?.type === "pie" || plots[0]?.type === "doughnut") body = <PiePlot plot={plots[0]} box={box} />;
  else if (plots[0]?.type === "scatter") body = <ScatterPlot plot={plots[0]} box={box} />;
  else if (plots[0]?.type === "radar") body = <RadarPlot plot={plots[0]} box={box} categories={categories} />;
  else body = (
    <text x={width / 2} y={height / 2} fontSize="11" textAnchor="middle" fill={TEXT}>
      이 앱이 그리지 못하는 차트예요 ({chart.unsupported.join(", ") || "알 수 없음"}) — 파일에는 그대로 남아요
    </text>
  );
  return (
    <div className="sheet-chart" style={{ left: rect.left, top: rect.top, width, height }} title={name}>
      <svg width={width} height={height} viewBox={`0 0 ${width} ${height}`} fontFamily={FONT} role="img" aria-label={chart.title || name || "차트"}>
        <rect x="0.5" y="0.5" width={width - 1} height={height - 1} fill="#fff" stroke="#D9D9D9" />
        {chart.title && (
          <text x={width / 2} y={pad + titleSize} fontSize={titleSize} textAnchor="middle" fill="#262626" fontWeight="600">
            {clip(chart.title.replace(/\n/g, " "), width - pad * 2, titleSize)}
          </text>
        )}
        {body}
        {legendItems}
      </svg>
    </div>
  );
};

/** 차트 시트: 차트 하나를 화면 가득 (보기만) */
export const ChartSheetView = ({ wb, sheet, serial }) => {
  const ref = useRef(null);
  const [size, setSize] = useState({ width: 800, height: 500 });
  useLayoutEffect(() => {
    const el = ref.current;
    const observer = new ResizeObserver(() => setSize({ width: el.clientWidth, height: el.clientHeight }));
    observer.observe(el);
    setSize({ width: el.clientWidth, height: el.clientHeight });
    return () => observer.disconnect();
  }, []);
  let found = null;
  try {
    found = chartsheetChart(wb, sheet);
  } catch {
    found = null;
  }
  const width = Math.max(200, size.width - 48);
  const height = Math.max(150, size.height - 48);
  return (
    <div className="chart-sheet" ref={ref} data-serial={serial}>
      {found?.chart ? (
        <div className="chart-sheet-frame" style={{ width, height }}>
          <ChartBox chart={found.chart} name={sheet.name} rect={{ left: 0, top: 0, width, height }} />
        </div>
      ) : (
        <p className="chart-sheet-empty">이 차트 시트의 차트를 읽지 못했어요. 파일에는 그대로 남아요.</p>
      )}
    </div>
  );
};
