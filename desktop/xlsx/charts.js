// 차트 보기: 시트 그림판(drawing)에 얹힌 차트(xl/charts/chartN.xml, DrawingML Chart)를 읽어 그릴 수 있는 모양으로 바꾼다.
// 화면은 읽기만 한다. 차트 파트는 고치지 않으므로 저장할 때 바이트 그대로 나가고, 행·열을 넣으면 structure.js가 자리와 데이터 범위를 옮긴다.
//
// 계열 값은 차트에 적힌 범위(c:f)를 지금 통합 문서에서 다시 읽는다 (값을 고치면 차트가 따라온다). 범위를 못 읽으면 파일에 저장된 값(cache)을 쓴다.
// 그리는 종류: 세로·가로 막대(묶은·누적·100% 누적), 꺾은선, 영역, 원형·도넛, 분산형(XY), 방사형. 모르는 종류는 이름만 보인다.
import { cellKey } from "./workbook.js";
import { kid, kids, relKind } from "./parts.js";
import { localName } from "./xml.js";
import { parseSheetRef } from "./formula/refs.js";
import { formatValue } from "./numfmt.js";
import { FormulaError } from "./formula/evaluate.js";

const num = (value, fallback = 0) => {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
};
const text = (node) => (node?.children || []).filter((item) => typeof item === "string").join("");
const attr = (node, name) => {
  for (const [key, value] of Object.entries(node?.attrs || {})) if (localName(key) === name) return value;
  return undefined;
};
const val = (node, fallback) => (node ? (node.attrs.val ?? fallback) : fallback);
const flag = (node, fallback = false) => (node ? node.attrs.val !== "0" && node.attrs.val !== "false" : fallback);
const isElement = (node) => !!node && typeof node === "object" && node.name !== undefined && Array.isArray(node.children);

const cellPoint = (node) => (node ? { col: num(text(kid(node, "col"))), colOff: num(text(kid(node, "colOff"))), row: num(text(kid(node, "row"))), rowOff: num(text(kid(node, "rowOff"))) } : null);

/** mc:AlternateContent는 Fallback을 먼저 본다 (drawings.js와 같다) */
const contentOf = (node) => {
  const out = [];
  for (const item of node?.children || []) {
    if (!isElement(item)) continue;
    if (localName(item.name) === "AlternateContent") out.push(...contentOf(kid(item, "Choice") || kid(item, "Fallback")));
    else out.push(item);
  }
  return out;
};

/** 엑셀 기본 테마의 강조색 (테마를 못 읽을 때) */
const DEFAULT_ACCENTS = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"];

const hexToRgb = (hex) => [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16));
const rgbToHex = (rgb) => `#${rgb.map((value) => Math.max(0, Math.min(255, Math.round(value))).toString(16).padStart(2, "0")).join("").toUpperCase()}`;

/** lumMod·lumOff(밝기 바꾸기)를 대략 맞춘다 */
const adjust = (hex, node) => {
  let [r, g, b] = hexToRgb(hex);
  for (const item of node.children.filter(isElement)) {
    const name = localName(item.name);
    const amount = num(item.attrs.val) / 100000;
    if (name === "lumMod") [r, g, b] = [r * amount, g * amount, b * amount];
    else if (name === "lumOff") [r, g, b] = [r + 255 * amount, g + 255 * amount, b + 255 * amount];
    else if (name === "tint") [r, g, b] = [r + (255 - r) * (1 - amount), g + (255 - g) * (1 - amount), b + (255 - b) * (1 - amount)];
    else if (name === "shade") [r, g, b] = [r * amount, g * amount, b * amount];
  }
  return rgbToHex([r, g, b]);
};

/** a:solidFill 안의 색 → "#RRGGBB" (없으면 null) */
const fillColor = (fill, theme) => {
  if (!fill) return null;
  const color = fill.children.find(isElement);
  if (!color) return null;
  const name = localName(color.name);
  let hex = null;
  if (name === "srgbClr") hex = `#${String(color.attrs.val || "000000").slice(-6).toUpperCase()}`;
  else if (name === "sysClr") hex = `#${String(color.attrs.lastClr || "000000").slice(-6).toUpperCase()}`;
  else if (name === "schemeClr") {
    const scheme = color.attrs.val || "accent1";
    const index = { lt1: 0, bg1: 0, dk1: 1, tx1: 1, lt2: 2, bg2: 2, dk2: 3, tx2: 3, accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11 }[scheme];
    const raw = index !== undefined ? theme[index] : null;
    hex = raw ? `#${String(raw).replace("#", "")}` : "#4472C4";
  } else if (name === "prstClr") hex = { black: "#000000", white: "#FFFFFF", red: "#FF0000", blue: "#0000FF", green: "#008000", yellow: "#FFFF00" }[color.attrs.val] || "#808080";
  return hex ? adjust(hex, color) : null;
};

/** 모양(spPr)의 채우기·선 색 */
const shapeColors = (spPr, theme) => {
  if (!spPr) return { fill: null, line: null, noFill: false, noLine: false };
  const ln = kid(spPr, "ln");
  return {
    fill: fillColor(kid(spPr, "solidFill"), theme) || fillColor(kid(kid(spPr, "gradFill"), "gsLst") ? kid(kid(kid(spPr, "gradFill"), "gsLst"), "gs") : null, theme),
    line: fillColor(kid(ln, "solidFill"), theme),
    noFill: !!kid(spPr, "noFill"),
    noLine: !!kid(ln, "noFill"),
    lineWidth: ln?.attrs.w ? num(ln.attrs.w) / 12700 : null,
  };
};

/** 서식 있는 글(c:tx/c:rich) → 글 */
const richText = (node) => {
  const out = [];
  const visit = (item) => {
    if (!isElement(item)) return;
    const name = localName(item.name);
    if (name === "t") out.push(text(item));
    else if (name === "p" && out.length) out.push("\n");
    item.children.forEach(visit);
  };
  visit(node);
  return out.join("").replace(/^\n+/, "");
};

/** 범위 글(시트!$A$1:$A$5) → 지금 통합 문서의 값들 (못 읽으면 null) */
const readRef = (wb, formula) => {
  const ref = String(formula || "").trim().replace(/^\(|\)$/g, "");
  if (!ref || ref.includes(",")) return null;
  const parsed = parseSheetRef(ref);
  if (!parsed || !parsed.sheet) return null;
  const sheet = wb.sheet(parsed.sheet);
  if (!sheet?.isWorksheet) return null;
  const { top, left, bottom, right } = parsed.range;
  if ((bottom - top + 1) * (right - left + 1) > 100000) return null;
  const out = [];
  for (let row = top; row <= bottom; row += 1) {
    for (let col = left; col <= right; col += 1) {
      const value = sheet.value(row, col);
      const cell = sheet.cells.get(cellKey(row, col));
      out.push({ value: value instanceof FormulaError ? null : value, format: cell ? wb.styles.look(cell.s).numFmt : "General", hidden: sheet.rowHidden(row) || sheet.colHidden(col) });
    }
  }
  return out;
};

/** 저장된 값 (c:numCache·c:strCache) */
const readCache = (cache) => {
  if (!cache) return null;
  const count = num(val(kid(cache, "ptCount"), 0));
  const formatCode = text(kid(cache, "formatCode")) || "General";
  const out = Array.from({ length: count }, () => ({ value: null, format: formatCode }));
  for (const pt of kids(cache, "pt")) {
    const index = num(pt.attrs.idx);
    const raw = text(kid(pt, "v"));
    const number = Number(raw);
    if (index < out.length) out[index] = { value: raw !== "" && Number.isFinite(number) && localName(cache.name) === "numCache" ? number : raw, format: pt.attrs.formatCode || formatCode };
  }
  return out;
};

/** c:val·c:cat·c:tx 같은 데이터 원천 → 값 목록 */
const readSource = (wb, node, plotHidden) => {
  if (!node) return null;
  const refNode = kid(node, "numRef") || kid(node, "strRef") || kid(node, "multiLvlStrRef");
  if (refNode) {
    const live = localName(refNode.name) === "multiLvlStrRef" ? null : readRef(wb, text(kid(refNode, "f")));
    if (live) return plotHidden ? live : live.filter((item) => !item.hidden);
    const cache = kid(refNode, "numCache") || kid(refNode, "strCache");
    if (cache) return readCache(cache);
    const multi = kid(refNode, "multiLvlStrCache");
    if (multi) {
      const levels = kids(multi, "lvl").map((level) => readCache({ ...level, name: "strCache", children: [kid(multi, "ptCount"), ...level.children].filter(Boolean) }));
      return levels[0] || null;
    }
    return null;
  }
  const lit = kid(node, "numLit") || kid(node, "strLit");
  if (lit) return readCache({ ...lit, name: localName(lit.name) === "numLit" ? "numCache" : "strCache" });
  const value = kid(node, "v");
  return value ? [{ value: text(value), format: "General" }] : null;
};

const PLOT_TYPES = {
  barChart: "bar",
  bar3DChart: "bar",
  lineChart: "line",
  line3DChart: "line",
  stockChart: "line",
  areaChart: "area",
  area3DChart: "area",
  pieChart: "pie",
  pie3DChart: "pie",
  ofPieChart: "pie",
  doughnutChart: "doughnut",
  scatterChart: "scatter",
  bubbleChart: "scatter",
  radarChart: "radar",
};

/**
 * 차트 파트 하나 → 그릴 모양.
 * @returns {{ title: string|null, plots: object[], legend: { position: string }|null, axes: object, unsupported: string[] }}
 */
export const readChart = (wb, path) => {
  const root = wb.pkg.xml(path)?.root;
  const chartNode = kid(root, "chart");
  if (!chartNode) return null;
  const themeColors = wb.styles?.themeColors || null;
  const palette = themeColors ? themeColors : ["FFFFFF", "000000", "E7E6E6", "44546A", ...DEFAULT_ACCENTS.map((item) => item.slice(1))];
  const plotArea = kid(chartNode, "plotArea");
  const plotHidden = flag(kid(chartNode, "plotVisOnly"), true) === false;
  const plots = [];
  const unsupported = [];
  let seriesIndex = 0;
  const axisInfo = new Map();
  for (const axis of (plotArea?.children || []).filter(isElement)) {
    const name = localName(axis.name);
    if (!["catAx", "valAx", "dateAx", "serAx"].includes(name)) continue;
    const id = val(kid(axis, "axId"));
    const numFmt = kid(axis, "numFmt");
    const scaling = kid(axis, "scaling");
    axisInfo.set(id, {
      kind: name,
      position: val(kid(axis, "axPos"), "b"),
      deleted: flag(kid(axis, "delete")),
      title: kid(axis, "title") ? richText(kid(kid(axis, "title"), "tx")) || null : null,
      format: numFmt && numFmt.attrs.sourceLinked !== "1" ? numFmt.attrs.formatCode : null,
      min: kid(scaling, "min") ? num(val(kid(scaling, "min"))) : null,
      max: kid(scaling, "max") ? num(val(kid(scaling, "max"))) : null,
      reverse: val(kid(scaling, "orientation"), "minMax") === "maxMin",
      gridlines: !!kid(axis, "majorGridlines"),
      crossAx: val(kid(axis, "crossAx")),
    });
  }
  for (const node of (plotArea?.children || []).filter(isElement)) {
    const name = localName(node.name);
    if (!name.endsWith("Chart")) continue;
    const type = PLOT_TYPES[name];
    if (!type) {
      unsupported.push(name);
      continue;
    }
    const varyColors = flag(kid(node, "varyColors"), false);
    const series = kids(node, "ser").map((ser) => {
      const index = num(val(kid(ser, "idx"), seriesIndex));
      seriesIndex += 1;
      const colors = shapeColors(kid(ser, "spPr"), palette);
      const accent = `#${String(palette[4 + (index % 6)] || "4472C4").replace("#", "")}`;
      const nameSource = readSource(wb, kid(ser, "tx"), true);
      const values = readSource(wb, kid(ser, "val") || kid(ser, "yVal"), plotHidden) || [];
      const categories = readSource(wb, kid(ser, "cat") || kid(ser, "xVal"), plotHidden);
      const marker = kid(ser, "marker");
      const points = kids(ser, "dPt").map((dPt) => ({ index: num(val(kid(dPt, "idx"))), color: shapeColors(kid(dPt, "spPr"), palette).fill }));
      const labels = kid(ser, "dLbls") || kid(node, "dLbls");
      return {
        name: nameSource?.[0]?.value != null ? String(nameSource[0].value) : `계열${index + 1}`,
        values: values.map((item) => (typeof item.value === "number" ? item.value : item.value === null || item.value === "" ? null : Number.isFinite(Number(item.value)) ? Number(item.value) : null)),
        format: values.find((item) => item.format && item.format !== "General")?.format || "General",
        categories: categories ? categories.map((item) => (item.value === null ? "" : typeof item.value === "number" ? formatValue(item.value, item.format, { date1904: wb.date1904 }).text : String(item.value))) : null,
        xValues: localName((kid(ser, "xVal") || {}).name || "") === "xVal" && categories ? categories.map((item) => (typeof item.value === "number" ? item.value : Number(item.value))) : null,
        color: colors.fill || colors.line || accent,
        lineColor: colors.line || colors.fill || accent,
        noFill: colors.noFill,
        noLine: colors.noLine,
        lineWidth: colors.lineWidth,
        marker: marker ? val(kid(marker, "symbol"), "auto") : type === "line" || type === "scatter" || type === "radar" ? "auto" : "none",
        smooth: flag(kid(ser, "smooth")),
        points,
        showValues: labels ? flag(kid(labels, "showVal")) : false,
        showPercent: labels ? flag(kid(labels, "showPercent")) : false,
      };
    });
    const axisIds = kids(node, "axId").map((item) => val(item));
    plots.push({
      type,
      chart: name,
      barDir: val(kid(node, "barDir"), "col"),
      grouping: val(kid(node, "grouping"), type === "bar" ? "clustered" : "standard"),
      varyColors,
      holeSize: num(val(kid(node, "holeSize"), 50)),
      firstSliceAng: num(val(kid(node, "firstSliceAng"), 0)),
      scatterStyle: val(kid(node, "scatterStyle"), "lineMarker"),
      gapWidth: num(val(kid(node, "gapWidth"), 150)),
      overlap: num(val(kid(node, "overlap"), 0)),
      series,
      axes: axisIds.map((id) => axisInfo.get(id)).filter(Boolean),
    });
  }
  const titleNode = kid(chartNode, "title");
  const autoDeleted = flag(kid(chartNode, "autoTitleDeleted"));
  let title = null;
  if (titleNode) title = richText(kid(titleNode, "tx")) || (plots[0]?.series.length === 1 ? plots[0].series[0].name : "차트 제목");
  else if (!autoDeleted && plots.length === 1 && plots[0].series.length === 1 && ["pie", "doughnut"].includes(plots[0].type)) title = plots[0].series[0].name;
  const legendNode = kid(chartNode, "legend");
  return {
    title,
    plots,
    legend: legendNode ? { position: val(kid(legendNode, "legendPos"), "r") } : null,
    unsupported,
  };
};

/**
 * 시트에 얹힌 차트 목록 (자리는 그림과 같은 고정점: lib/pictures.jsx pictureRect로 잰다).
 * @returns {Array<{ anchor, from, to, pos, ext, part: null, name: string, path: string, chart: object }>}
 */
export const sheetCharts = (wb, sheet) => {
  if (!sheet?.path || !sheet.isWorksheet) return [];
  const out = [];
  for (const rel of wb.pkg.rels(sheet.path)) {
    if (relKind(rel.type) !== "drawing" || !rel.path || !wb.pkg.has(rel.path)) continue;
    let root;
    try {
      root = wb.pkg.xml(rel.path)?.root;
    } catch {
      continue;
    }
    if (!root) continue;
    const rels = wb.pkg.rels(rel.path);
    let order = 0;
    for (const anchorNode of contentOf(root)) {
      order += 1;
      const kind = localName(anchorNode.name);
      if (kind !== "twoCellAnchor" && kind !== "oneCellAnchor" && kind !== "absoluteAnchor") continue;
      const extNode = kid(anchorNode, "ext");
      const posNode = kid(anchorNode, "pos");
      const anchor = {
        order,
        anchor: kind === "twoCellAnchor" ? "two" : kind === "oneCellAnchor" ? "one" : "absolute",
        from: cellPoint(kid(anchorNode, "from")),
        to: cellPoint(kid(anchorNode, "to")),
        pos: posNode ? { x: num(posNode.attrs.x), y: num(posNode.attrs.y) } : null,
        ext: extNode ? { cx: num(extNode.attrs.cx), cy: num(extNode.attrs.cy) } : null,
        part: null,
      };
      if (anchor.anchor === "two" && (!anchor.from || !anchor.to)) continue;
      if (anchor.anchor === "one" && (!anchor.from || !anchor.ext)) continue;
      if (anchor.anchor === "absolute" && (!anchor.pos || !anchor.ext)) continue;
      for (const frame of contentOf(anchorNode)) {
        if (localName(frame.name) !== "graphicFrame") continue;
        const data = kid(kid(frame, "graphic"), "graphicData");
        const chartRef = kid(data, "chart");
        const id = attr(chartRef, "id");
        const target = id ? rels.find((item) => item.id === id) : null;
        if (!target?.path || relKind(target.type) !== "chart" || !wb.pkg.has(target.path)) continue;
        const cNvPr = kid(kid(frame, "nvGraphicFramePr"), "cNvPr");
        if (cNvPr?.attrs.hidden === "1") continue;
        let chart = null;
        try {
          chart = readChart(wb, target.path);
        } catch {
          chart = null;
        }
        if (chart) out.push({ ...anchor, name: cNvPr?.attrs.name || "차트", path: target.path, chart });
      }
    }
  }
  return out;
};

/** 차트 시트(chartsheet)의 차트 (없으면 null) */
export const chartsheetChart = (wb, sheet) => {
  if (!sheet?.path || sheet.kind !== "chartsheet") return null;
  for (const rel of wb.pkg.rels(sheet.path)) {
    if (relKind(rel.type) !== "drawing" || !rel.path) continue;
    for (const anchorNode of contentOf(wb.pkg.xml(rel.path)?.root)) {
      for (const frame of contentOf(anchorNode)) {
        if (localName(frame.name) !== "graphicFrame") continue;
        const id = attr(kid(kid(kid(frame, "graphic"), "graphicData"), "chart"), "id");
        const target = id ? wb.pkg.rels(rel.path).find((item) => item.id === id) : null;
        if (target?.path && wb.pkg.has(target.path)) return { name: sheet.name, path: target.path, chart: readChart(wb, target.path) };
      }
    }
  }
  return null;
};

/** 축 눈금을 보기 좋은 수로 (최소·최대·간격) */
export const niceScale = (min, max, { ticks = 5, includeZero = true } = {}) => {
  let low = includeZero ? Math.min(0, min) : min;
  let high = includeZero ? Math.max(0, max) : max;
  if (!Number.isFinite(low) || !Number.isFinite(high)) return { min: 0, max: 1, step: 0.2 };
  if (low === high) {
    if (low === 0) return { min: 0, max: 1, step: 0.2 };
    high = low > 0 ? low * 1.2 : 0;
    low = low > 0 ? 0 : low * 1.2;
  }
  const raw = (high - low) / ticks;
  const power = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((base) => base * power).find((item) => item >= raw) || 10 * power;
  const niceMin = Math.floor(low / step) * step;
  const niceMax = Math.ceil(high / step) * step;
  return { min: Number(niceMin.toPrecision(12)), max: Number(niceMax.toPrecision(12)), step: Number(step.toPrecision(12)) };
};
