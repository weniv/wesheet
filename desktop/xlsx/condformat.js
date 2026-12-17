// 조건부 서식 보기: 시트 XML의 <conditionalFormatting>을 읽어 칸마다 덧입힐 모양을 계산한다 (화면·인쇄용, 파일은 고치지 않는다).
//
// 규칙(cfRule) 종류: cellIs(크기 비교), expression(수식), top10, aboveAverage, duplicateValues·uniqueValues,
// containsText·notContainsText·beginsWith·endsWith, containsBlanks·notContainsBlanks·containsErrors·notContainsErrors,
// timePeriod(오늘·이번 달 등), colorScale(색조), dataBar(데이터 막대), iconSet(아이콘).
// 엑셀처럼 priority 차례로 보고, 먼저 맞은 규칙의 모양이 이긴다(겹치지 않는 모양은 함께 입는다). stopIfTrue면 그 칸은 더 보지 않는다.
// 조건부 서식은 시트 XML에 그대로 남아 저장할 때 바이트 그대로 다시 쓰인다(행·열을 넣으면 structure.js가 범위·수식을 옮긴다).
import { cellKey } from "./workbook.js";
import { kid, kids } from "./parts.js";
import { localName } from "./xml.js";
import { parseRangeA1 } from "./formula/refs.js";
import { fromFileFormula, translateFormula } from "./formula/transform.js";
import { FormulaError } from "./formula/evaluate.js";
import { jsDateToSerial, serialToParts } from "./dates.js";

/** 한 규칙이 볼 칸 수 상한 (아주 큰 범위가 화면을 멈추지 않게) */
const MAX_CELLS_PER_RULE = 300000;

const isElement = (node) => !!node && typeof node === "object" && node.name !== undefined && Array.isArray(node.children);
const textOf = (node) => (node?.children || []).filter((item) => typeof item === "string").join("");
const isBlank = (value) => value === null || value === undefined || value === "";
const truthy = (value) => (value instanceof FormulaError ? false : typeof value === "number" ? value !== 0 : typeof value === "boolean" ? value : typeof value === "string" ? value.toUpperCase() === "TRUE" : false);

const colorOf = (styles, node) => (node ? styles.color(node) : null);

/** x14 확장에 있는 데이터 막대 설정 (id → { minLength, maxLength, gradient, negative, axis }) */
const readX14DataBars = (root, styles) => {
  const found = new Map();
  const visit = (node) => {
    if (!isElement(node)) return;
    if (localName(node.name) === "cfRule" && node.attrs.id && node.attrs.type === "dataBar") {
      const bar = node.children.find((item) => isElement(item) && localName(item.name) === "dataBar");
      if (bar) {
        const child = (name) => bar.children.find((item) => isElement(item) && localName(item.name) === name);
        found.set(node.attrs.id, {
          minLength: bar.attrs.minLength !== undefined ? Number(bar.attrs.minLength) : 0,
          maxLength: bar.attrs.maxLength !== undefined ? Number(bar.attrs.maxLength) : 100,
          gradient: bar.attrs.gradient !== "0",
          negative: bar.attrs.negativeBarColorSameAsPositive === "1" ? null : colorOf(styles, child("negativeFillColor")) || "#FF0000",
          sameColor: bar.attrs.negativeBarColorSameAsPositive === "1",
          axis: bar.attrs.axisPosition || "automatic",
          cfvos: bar.children.filter((item) => isElement(item) && localName(item.name) === "cfvo").map((item) => ({ type: item.attrs.type || "min", val: textOf(item.children.find((x) => isElement(x) && localName(x.name) === "f")) || item.attrs.val, gte: true })),
        });
      }
    }
    node.children.forEach(visit);
  };
  visit(kid(root, "extLst"));
  return found;
};

const readCfvo = (node) => ({ type: node.attrs.type || "min", val: node.attrs.val, gte: node.attrs.gte !== "0" && node.attrs.gte !== "false" });

/**
 * 시트의 조건부 서식 규칙 (priority 차례).
 * @returns {Array<{ ranges, type, priority, stopIfTrue, dxf, operator, formulas: string[], text, rank, percent, bottom, aboveAverage, equalAverage, stdDev, timePeriod, scale, bar, icons }>}
 */
export const readConditionalFormats = (wb, sheet) => {
  const root = sheet.xml?.root;
  if (!root) return [];
  const styles = wb.styles;
  const x14 = readX14DataBars(root, styles);
  const rules = [];
  for (const block of kids(root, "conditionalFormatting")) {
    const ranges = String(block.attrs.sqref || "")
      .split(/\s+/)
      .map((part) => parseRangeA1(part))
      .filter(Boolean);
    if (!ranges.length) continue;
    for (const rule of kids(block, "cfRule")) {
      const attrs = rule.attrs;
      const item = {
        ranges,
        type: attrs.type || "",
        priority: Number(attrs.priority) || 0,
        stopIfTrue: attrs.stopIfTrue === "1" || attrs.stopIfTrue === "true",
        dxf: attrs.dxfId !== undefined ? styles.dxf(attrs.dxfId) : null,
        operator: attrs.operator || "",
        // 파일의 수식 글(_xlfn. 접두사 등)을 이 앱의 수식 글로
        formulas: kids(rule, "formula").map((node) => fromFileFormula(textOf(node))),
        text: attrs.text ?? "",
        rank: Number(attrs.rank) || 10,
        percent: attrs.percent === "1" || attrs.percent === "true",
        bottom: attrs.bottom === "1" || attrs.bottom === "true",
        aboveAverage: attrs.aboveAverage !== "0" && attrs.aboveAverage !== "false",
        equalAverage: attrs.equalAverage === "1" || attrs.equalAverage === "true",
        stdDev: Number(attrs.stdDev) || 0,
        timePeriod: attrs.timePeriod || "",
      };
      const scale = kid(rule, "colorScale");
      if (scale) item.scale = { cfvos: kids(scale, "cfvo").map(readCfvo), colors: kids(scale, "color").map((node) => colorOf(styles, node) || "#FFFFFF") };
      const bar = kid(rule, "dataBar");
      if (bar) {
        const extId = rule.children
          .filter(isElement)
          .flatMap((node) => (localName(node.name) === "extLst" ? node.children.filter(isElement) : []))
          .map((ext) => textOf(ext.children.find((node) => isElement(node) && localName(node.name) === "id")))
          .find(Boolean);
        const extra = extId ? x14.get(extId) : null;
        item.bar = {
          cfvos: extra?.cfvos?.length ? extra.cfvos : kids(bar, "cfvo").map(readCfvo),
          color: colorOf(styles, kid(bar, "color")) || "#638EC6",
          showValue: bar.attrs.showValue !== "0",
          // 엑셀 2007 막대는 칸의 10~90%, 2010 확장이 있으면 그 설정(기본 0~100%)
          minLength: extra ? extra.minLength : bar.attrs.minLength !== undefined ? Number(bar.attrs.minLength) : 10,
          maxLength: extra ? extra.maxLength : bar.attrs.maxLength !== undefined ? Number(bar.attrs.maxLength) : 90,
          gradient: extra ? extra.gradient : true,
          negative: extra ? (extra.sameColor ? null : extra.negative) : null,
          axis: extra ? extra.axis !== "none" : false,
          auto: !!extra,
        };
      }
      const icons = kid(rule, "iconSet");
      if (icons) {
        item.icons = {
          set: icons.attrs.iconSet || "3TrafficLights1",
          cfvos: kids(icons, "cfvo").map(readCfvo),
          reverse: icons.attrs.reverse === "1" || icons.attrs.reverse === "true",
          showValue: icons.attrs.showValue !== "0",
        };
      }
      rules.push(item);
    }
  }
  return rules.sort((a, b) => a.priority - b.priority);
};

/** 규칙이 볼 칸들 (범위 ∩ 그릴 만한 곳) */
const cellsOf = (rule, limit) => {
  const out = [];
  for (const range of rule.ranges) {
    const bottom = Math.min(range.bottom, limit.bottom);
    const right = Math.min(range.right, limit.right);
    for (let row = range.top; row <= bottom; row += 1) {
      for (let col = range.left; col <= right; col += 1) {
        out.push([row, col]);
        if (out.length >= MAX_CELLS_PER_RULE) return out;
      }
    }
  }
  return out;
};

const compare = (a, b) => {
  const x = isBlank(a) ? 0 : a;
  const y = isBlank(b) ? 0 : b;
  if (typeof x === "number" && typeof y === "number") return x - y;
  if (typeof x === "number") return -1;
  if (typeof y === "number") return 1;
  return String(x).localeCompare(String(y), "ko", { sensitivity: "base" });
};

const percentile = (sorted, p) => {
  if (!sorted.length) return 0;
  const rank = (sorted.length - 1) * Math.max(0, Math.min(1, p));
  const low = Math.floor(rank);
  return sorted[low] + (sorted[Math.min(low + 1, sorted.length - 1)] - sorted[low]) * (rank - low);
};

const mix = (a, b, t) => {
  const pa = [1, 3, 5].map((at) => parseInt(a.slice(at, at + 2), 16));
  const pb = [1, 3, 5].map((at) => parseInt(b.slice(at, at + 2), 16));
  return `#${pa.map((value, i) => Math.round(value + (pb[i] - value) * t).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
};

/** 아이콘 모음: 낮은 값 → 높은 값 차례의 { shape, color } (lib/cfIcons.jsx가 그린다) */
const GREEN = "#2E9E4F";
const YELLOW = "#E7B416";
const RED = "#D23C3C";
const GRAY = "#8D9299";
// 신호등은 엑셀(2013 뒤)이 그리는 차분한 색
const LIGHT_GREEN = "#5BA38B";
const LIGHT_YELLOW = "#EBC27D";
const LIGHT_RED = "#D9542F";
export const ICON_SETS = {
  "3Arrows": [["down", RED], ["side", YELLOW], ["up", GREEN]],
  "3ArrowsGray": [["down", GRAY], ["side", GRAY], ["up", GRAY]],
  "3Flags": [["flag", RED], ["flag", YELLOW], ["flag", GREEN]],
  "3TrafficLights1": [["circle", LIGHT_RED], ["circle", LIGHT_YELLOW], ["circle", LIGHT_GREEN]],
  "3TrafficLights2": [["light", LIGHT_RED], ["light", LIGHT_YELLOW], ["light", LIGHT_GREEN]],
  "3Signs": [["diamond", RED], ["triangle", YELLOW], ["circle", GREEN]],
  "3Symbols": [["cross-circle", RED], ["bang-circle", YELLOW], ["check-circle", GREEN]],
  "3Symbols2": [["cross", RED], ["bang", YELLOW], ["check", GREEN]],
  "3Stars": [["star0", YELLOW], ["star1", YELLOW], ["star2", YELLOW]],
  "3Triangles": [["tri-down", RED], ["dash", YELLOW], ["tri-up", GREEN]],
  "4Arrows": [["down", RED], ["down-side", YELLOW], ["up-side", YELLOW], ["up", GREEN]],
  "4ArrowsGray": [["down", GRAY], ["down-side", GRAY], ["up-side", GRAY], ["up", GRAY]],
  "4RedToBlack": [["circle", "#333333"], ["circle", "#8C8C8C"], ["circle", "#E6A0A0"], ["circle", RED]],
  "4Rating": [["bars1", "#2E6FF2"], ["bars2", "#2E6FF2"], ["bars3", "#2E6FF2"], ["bars4", "#2E6FF2"]],
  "4TrafficLights": [["circle", "#333333"], ["circle", LIGHT_RED], ["circle", LIGHT_YELLOW], ["circle", LIGHT_GREEN]],
  "5Arrows": [["down", RED], ["down-side", YELLOW], ["side", YELLOW], ["up-side", YELLOW], ["up", GREEN]],
  "5ArrowsGray": [["down", GRAY], ["down-side", GRAY], ["side", GRAY], ["up-side", GRAY], ["up", GRAY]],
  "5Rating": [["bars0", "#2E6FF2"], ["bars1", "#2E6FF2"], ["bars2", "#2E6FF2"], ["bars3", "#2E6FF2"], ["bars4", "#2E6FF2"]],
  "5Quarters": [["quarter0", "#47494D"], ["quarter1", "#47494D"], ["quarter2", "#47494D"], ["quarter3", "#47494D"], ["quarter4", "#47494D"]],
  "5Boxes": [["boxes0", "#2E6FF2"], ["boxes1", "#2E6FF2"], ["boxes2", "#2E6FF2"], ["boxes3", "#2E6FF2"], ["boxes4", "#2E6FF2"]],
};

/** 오늘 기준 날짜 구간 [시작, 끝) (일련번호) */
const periodRange = (period, now, date1904) => {
  const today = Math.floor(jsDateToSerial(now, date1904));
  const weekday = serialToParts(today, date1904).weekday;
  const monthStart = (offset) => {
    const parts = serialToParts(today, date1904);
    const total = parts.year * 12 + parts.month - 1 + offset;
    return Math.floor(jsDateToSerial(new Date(Math.floor(total / 12), ((total % 12) + 12) % 12, 1), date1904));
  };
  switch (period) {
    case "today":
      return [today, today + 1];
    case "yesterday":
      return [today - 1, today];
    case "tomorrow":
      return [today + 1, today + 2];
    case "last7Days":
      return [today - 6, today + 1];
    case "thisWeek":
      return [today - weekday, today - weekday + 7];
    case "lastWeek":
      return [today - weekday - 7, today - weekday];
    case "nextWeek":
      return [today - weekday + 7, today - weekday + 14];
    case "thisMonth":
      return [monthStart(0), monthStart(1)];
    case "lastMonth":
      return [monthStart(-1), monthStart(0)];
    case "nextMonth":
      return [monthStart(1), monthStart(2)];
    default:
      return null;
  }
};

/**
 * 칸마다 덧입힐 모양.
 * @param {{ limit?: { bottom: number, right: number }, now?: Date }} options limit: 볼 곳의 끝 (기본: 쓰인 범위와 첫 화면)
 * @returns {Map<number, { fill?, font?, border?, numFmt?, bar?: { start, end, color, gradient, negative }, icon?: { shape, color }, hideValue? }>}
 */
export const conditionalStyles = (wb, sheet, { limit = null, now = new Date() } = {}) => {
  const result = new Map();
  const rules = readConditionalFormats(wb, sheet);
  if (!rules.length) return result;
  const used = sheet.usedRange({ withStyles: true });
  const area = limit || { bottom: Math.max(200, (used?.bottom ?? 0) + 1), right: Math.max(30, (used?.right ?? 0) + 1) };
  // 최소·최대·평균·순위·중복은 규칙 범위 전체(값이 있는 곳까지)로 센다 — 그리는 곳(area)만 세면 스크롤·인쇄에 따라 색이 달라진다
  const valued = sheet.usedRange();
  const statsArea = { bottom: valued?.bottom ?? -1, right: valued?.right ?? -1 };
  const stopped = new Set();
  const evaluate = (row, col, text) => (wb.evaluate ? wb.evaluate(sheet, row, col, text) : new FormulaError("#NAME?"));
  const valueAt = (row, col) => sheet.value(row, col);
  const entry = (key) => {
    let found = result.get(key);
    if (!found) result.set(key, (found = {}));
    return found;
  };
  const applyDxf = (key, dxf) => {
    if (!dxf) return;
    const target = entry(key);
    if (dxf.fill && target.fill === undefined) target.fill = dxf.fill;
    if (dxf.numFmt && target.numFmt === undefined) target.numFmt = dxf.numFmt;
    for (const name of ["bold", "italic", "strike", "underline", "color"]) {
      if (dxf.font?.[name] === undefined) continue;
      target.font = target.font || {};
      if (target.font[name] === undefined) target.font[name] = dxf.font[name];
    }
    for (const side of ["left", "right", "top", "bottom"]) {
      if (!dxf.border?.[side]) continue;
      target.border = target.border || {};
      if (target.border[side] === undefined) target.border[side] = dxf.border[side];
    }
  };

  for (const rule of rules) {
    const cells = cellsOf(rule, area);
    if (!cells.length) continue;
    const anchor = rule.ranges[0];
    let statsCells = null;
    const allCells = () => (statsCells ||= cellsOf(rule, statsArea));
    const numbers = () => {
      if (!rule._numbers) rule._numbers = allCells().map(([row, col]) => valueAt(row, col)).filter((value) => typeof value === "number" && Number.isFinite(value));
      return rule._numbers;
    };
    const cfvoValue = (cfvo, sorted) => {
      const min = sorted[0] ?? 0;
      const max = sorted[sorted.length - 1] ?? 0;
      switch (cfvo.type) {
        case "min":
          return min;
        case "max":
          return max;
        case "autoMin":
          return Math.min(0, min);
        case "autoMax":
          return Math.max(0, max);
        case "percent":
          return min + ((max - min) * Number(cfvo.val || 0)) / 100;
        case "percentile":
          return percentile(sorted, Number(cfvo.val || 0) / 100);
        case "num":
        case "formula": {
          const number = Number(cfvo.val);
          if (cfvo.val !== undefined && cfvo.val !== "" && Number.isFinite(number)) return number;
          const value = evaluate(anchor.top, anchor.left, cfvo.val || "0");
          return typeof value === "number" ? value : 0;
        }
        default:
          return min;
      }
    };

    // 칸 하나가 조건에 맞는지 (모양 규칙)
    let test = null;
    switch (rule.type) {
      case "cellIs": {
        test = (row, col, value) => {
          const operands = rule.formulas.map((text) => evaluate(row, col, translateFormula(text, row - anchor.top, col - anchor.left)));
          if (operands.some((item) => item instanceof FormulaError) || value instanceof FormulaError) return false;
          const [a, b] = operands;
          switch (rule.operator) {
            case "lessThan":
              return compare(value, a) < 0;
            case "lessThanOrEqual":
              return compare(value, a) <= 0;
            case "greaterThan":
              return compare(value, a) > 0;
            case "greaterThanOrEqual":
              return compare(value, a) >= 0;
            case "equal":
              return compare(value, a) === 0;
            case "notEqual":
              return compare(value, a) !== 0;
            case "between":
            case "notBetween": {
              const low = compare(a, b) <= 0 ? a : b;
              const high = low === a ? b : a;
              const inside = compare(value, low) >= 0 && compare(value, high) <= 0;
              return rule.operator === "between" ? inside : !inside;
            }
            default:
              return false;
          }
        };
        break;
      }
      case "expression":
        test = (row, col) => rule.formulas.length > 0 && truthy(evaluate(row, col, translateFormula(rule.formulas[0], row - anchor.top, col - anchor.left)));
        break;
      case "top10": {
        const sorted = [...numbers()].sort((a, b) => (rule.bottom ? a - b : b - a));
        const count = rule.percent ? Math.max(1, Math.floor((sorted.length * rule.rank) / 100)) : rule.rank;
        const edge = sorted[Math.min(sorted.length, count) - 1];
        test = (row, col, value) => typeof value === "number" && edge !== undefined && (rule.bottom ? value <= edge : value >= edge);
        break;
      }
      case "aboveAverage": {
        const list = numbers();
        const average = list.length ? list.reduce((sum, value) => sum + value, 0) / list.length : 0;
        const deviation = list.length > 1 ? Math.sqrt(list.reduce((sum, value) => sum + (value - average) ** 2, 0) / list.length) : 0;
        const line = average + (rule.aboveAverage ? 1 : -1) * rule.stdDev * deviation;
        test = (row, col, value) => {
          if (typeof value !== "number") return false;
          if (rule.aboveAverage) return rule.equalAverage ? value >= line : value > line;
          return rule.equalAverage ? value <= line : value < line;
        };
        break;
      }
      case "duplicateValues":
      case "uniqueValues": {
        const counts = new Map();
        const keyOf = (value) => (typeof value === "string" ? `s:${value.toLowerCase()}` : `${typeof value}:${value}`);
        for (const [row, col] of allCells()) {
          const value = valueAt(row, col);
          if (isBlank(value) || value instanceof FormulaError) continue;
          counts.set(keyOf(value), (counts.get(keyOf(value)) || 0) + 1);
        }
        test = (row, col, value) => !isBlank(value) && !(value instanceof FormulaError) && (rule.type === "duplicateValues" ? counts.get(keyOf(value)) > 1 : counts.get(keyOf(value)) === 1);
        break;
      }
      case "containsText":
      case "notContainsText":
      case "beginsWith":
      case "endsWith": {
        const needle = String(rule.text).toLowerCase();
        test = (row, col, value) => {
          if (value instanceof FormulaError) return false;
          const text = isBlank(value) ? "" : String(value).toLowerCase();
          if (rule.type === "containsText") return text.includes(needle);
          if (rule.type === "notContainsText") return !text.includes(needle);
          if (rule.type === "beginsWith") return text.startsWith(needle);
          return text.endsWith(needle);
        };
        break;
      }
      case "containsBlanks":
        test = (row, col, value) => isBlank(value) || (typeof value === "string" && !value.trim());
        break;
      case "notContainsBlanks":
        test = (row, col, value) => !(isBlank(value) || (typeof value === "string" && !value.trim()));
        break;
      case "containsErrors":
        test = (row, col, value) => value instanceof FormulaError;
        break;
      case "notContainsErrors":
        test = (row, col, value) => !(value instanceof FormulaError);
        break;
      case "timePeriod": {
        const span = periodRange(rule.timePeriod, now, wb.date1904);
        test = (row, col, value) => !!span && typeof value === "number" && value >= span[0] && value < span[1];
        break;
      }
      default:
        break;
    }

    if (test) {
      for (const [row, col] of cells) {
        const key = cellKey(row, col);
        if (stopped.has(key)) continue;
        if (!test(row, col, valueAt(row, col))) continue;
        applyDxf(key, rule.dxf);
        if (rule.stopIfTrue) stopped.add(key);
      }
      continue;
    }

    // 색조·데이터 막대·아이콘: 숫자 칸만
    const sorted = [...numbers()].sort((a, b) => a - b);
    if (!sorted.length) continue;
    if (rule.scale && rule.scale.cfvos.length >= 2) {
      const points = rule.scale.cfvos.map((cfvo) => cfvoValue(cfvo, sorted));
      const { colors } = rule.scale;
      for (const [row, col] of cells) {
        const key = cellKey(row, col);
        const value = valueAt(row, col);
        if (stopped.has(key) || typeof value !== "number") continue;
        let color;
        if (value <= points[0]) color = colors[0];
        else if (value >= points[points.length - 1]) color = colors[colors.length - 1];
        else {
          let at = 0;
          while (at < points.length - 2 && value > points[at + 1]) at += 1;
          const span = points[at + 1] - points[at];
          color = mix(colors[at], colors[at + 1] || colors[at], span ? (value - points[at]) / span : 0);
        }
        const target = entry(key);
        if (target.fill === undefined) target.fill = color;
      }
    } else if (rule.bar) {
      const bar = rule.bar;
      const low = cfvoValue(bar.cfvos[0] || { type: bar.auto ? "autoMin" : "min" }, sorted);
      const high = cfvoValue(bar.cfvos[1] || { type: bar.auto ? "autoMax" : "max" }, sorted);
      const span = high - low;
      const hasNegative = bar.auto && bar.axis && low < 0;
      // 음수가 있으면(2010 막대) 0을 축으로 두 쪽으로 그린다
      const axis = hasNegative ? (span ? -low / span : 0) : 0;
      for (const [row, col] of cells) {
        const key = cellKey(row, col);
        const value = valueAt(row, col);
        if (stopped.has(key) || typeof value !== "number") continue;
        const target = entry(key);
        if (target.bar) continue;
        if (hasNegative) {
          const ratio = span ? (Math.max(low, Math.min(high, value)) - low) / span : 0;
          target.bar = { start: Math.min(axis, ratio), end: Math.max(axis, ratio), color: value < 0 ? bar.negative || bar.color : bar.color, gradient: bar.gradient, axis };
        } else {
          const ratio = span ? Math.max(0, Math.min(1, (value - low) / span)) : value >= high ? 1 : 0;
          const length = (bar.minLength + (bar.maxLength - bar.minLength) * ratio) / 100;
          target.bar = { start: 0, end: length, color: bar.color, gradient: bar.gradient };
        }
        if (!bar.showValue) target.hideValue = true;
      }
    } else if (rule.icons) {
      const set = ICON_SETS[rule.icons.set] || ICON_SETS["3TrafficLights1"];
      const thresholds = rule.icons.cfvos.map((cfvo) => ({ value: cfvoValue(cfvo, sorted), gte: cfvo.gte }));
      for (const [row, col] of cells) {
        const key = cellKey(row, col);
        const value = valueAt(row, col);
        if (stopped.has(key) || typeof value !== "number") continue;
        let index = 0;
        thresholds.forEach((item, i) => {
          if (i > 0 && (item.gte ? value >= item.value : value > item.value)) index = i;
        });
        index = Math.min(index, set.length - 1);
        if (rule.icons.reverse) index = set.length - 1 - index;
        const target = entry(key);
        if (target.icon) continue;
        target.icon = { shape: set[index][0], color: set[index][1] };
        if (!rule.icons.showValue) target.hideValue = true;
      }
    }
  }
  return result;
};
