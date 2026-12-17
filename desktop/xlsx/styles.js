// 셀 모양(xl/styles.xml): 표시 형식, 글꼴, 채우기, 테두리, 맞춤. 셀은 cellXfs의 번호(s)로 모양을 가리킨다.
//
// 모양을 바꿀 때는 원래 xf를 복사해 고친 뒤, 같은 것이 이미 있으면 그 번호를, 없으면 끝에 더한 번호를 쓴다
// (글꼴·채우기·테두리·표시 형식도 같다). 원래 있던 항목은 지우거나 바꾸지 않으므로 다른 셀의 모양은 그대로다.
import { cloneNode, parseXml, serializeNode } from "./xml.js";
import { kid, kids, prefixed, putInOrder } from "./parts.js";
import { BUILTIN_FORMATS } from "./numfmt.js";

const STYLESHEET_ORDER = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
const FONT_ORDER = ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"];
const BORDER_ORDER = ["start", "left", "end", "right", "top", "bottom", "diagonal", "vertical", "horizontal"];
const XF_ORDER = ["alignment", "protection", "extLst"];
export const BORDER_SIDES = ["left", "right", "top", "bottom"];

/** 옛 색 번호(indexed) 기본표 */
const INDEXED = [
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
  "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
  "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];
/** 테마가 없을 때 쓰는 기본 테마 색 (Office 기본) */
const DEFAULT_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];

const hexToRgb = (hex) => [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16));
const rgbToHex = (rgb) => rgb.map((value) => Math.max(0, Math.min(255, Math.round(value))).toString(16).padStart(2, "0")).join("").toUpperCase();

/** 엑셀의 tint: 밝기(HLS의 L)를 늘리거나 줄인다 */
const applyTint = (hex, tint) => {
  if (!tint) return hex;
  const [r, g, b] = hexToRgb(hex).map((value) => value / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const hue = (p, q, t) => {
    const x = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  if (!s) return rgbToHex([l * 255, l * 255, l * 255]);
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return rgbToHex([hue(p, q, h + 1 / 3) * 255, hue(p, q, h) * 255, hue(p, q, h - 1 / 3) * 255]);
};

/** 테마 파일(xl/theme/theme1.xml)의 색 12개 (엑셀 번호 차례: lt1, dk1, lt2, dk2, accent1~6, hlink, folHlink) */
export const readThemeColors = (themeXml) => {
  if (!themeXml) return DEFAULT_THEME;
  const find = (node, name) => {
    if (!node || typeof node !== "object" || !node.children) return null;
    if (node.name?.endsWith(`:${name}`) || node.name === name) return node;
    for (const item of node.children) {
      const found = find(item, name);
      if (found) return found;
    }
    return null;
  };
  const scheme = find(themeXml.root, "clrScheme");
  if (!scheme) return DEFAULT_THEME;
  const colorOf = (name, fallback) => {
    const slot = find(scheme, name);
    const value = slot?.children?.find((item) => typeof item === "object" && item.attrs);
    return (value?.attrs.lastClr || value?.attrs.val || fallback).slice(-6).toUpperCase();
  };
  const names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  return names.map((name, index) => colorOf(name, DEFAULT_THEME[index]));
};

/**
 * @param {{ xml, themeColors?: string[] }} options xml: styles.xml 나무 (없으면 기본 모양)
 */
export class Styles {
  constructor(xml, themeColors = DEFAULT_THEME) {
    this.xml = xml || parseXml(BLANK_STYLES);
    this.themeColors = themeColors;
    this.root = this.xml.root;
    this.cache = new Map();
    this.#read();
  }

  /** 되돌리기로 나무가 바뀌었을 때 다시 읽는다 */
  reload(xml = this.xml) {
    this.xml = xml;
    this.root = xml.root;
    this.cache.clear();
    this.#read();
  }

  #section(name) {
    let node = kid(this.root, name);
    if (!node) node = putInOrder(this.root, { name: prefixed(this.root, name), attrs: { count: "0" }, children: [] }, STYLESHEET_ORDER);
    return node;
  }

  #read() {
    this.numFmts = new Map();
    for (const item of kids(kid(this.root, "numFmts"), "numFmt")) this.numFmts.set(Number(item.attrs.numFmtId), item.attrs.formatCode || "General");
    const custom = kids(kid(kid(this.root, "colors"), "indexedColors"), "rgbColor").map((item) => (item.attrs.rgb || "").slice(-6));
    this.indexed = custom.length ? custom : INDEXED;
  }

  get fonts() {
    return kids(this.#section("fonts"), "font");
  }

  get fills() {
    return kids(this.#section("fills"), "fill");
  }

  get borders() {
    return kids(this.#section("borders"), "border");
  }

  get xfs() {
    return kids(this.#section("cellXfs"), "xf");
  }

  /** 색 요소({ rgb | theme | indexed, tint }) → "#RRGGBB" 또는 null(자동) */
  color(node) {
    if (!node) return null;
    const { rgb, theme, indexed, tint, auto } = node.attrs || {};
    let hex = null;
    if (rgb) hex = rgb.slice(-6);
    else if (theme !== undefined) hex = this.themeColors[Number(theme)] || null;
    else if (indexed !== undefined) {
      const index = Number(indexed);
      if (index === 64 || index === 65) return null;
      hex = this.indexed[index] || null;
    } else if (auto) return null;
    if (!hex) return null;
    return `#${applyTint(hex.toUpperCase(), Number(tint) || 0)}`;
  }

  /**
   * 조건부 서식이 쓰는 차이 모양(dxfs의 dxf) → 바꿀 것만 든 모양. 없으면 null.
   * @returns {{ font: { bold?, italic?, strike?, underline?, color? }, fill: string|null, border: object, numFmt: string|null } | null}
   */
  dxf(index) {
    const key = `dxf:${index}`;
    if (this.cache.has(key)) return this.cache.get(key);
    const node = kids(kid(this.root, "dxfs"), "dxf")[Number(index)];
    let result = null;
    if (node) {
      const font = kid(node, "font");
      const flag = (name) => {
        const item = kid(font, name);
        return item ? item.attrs.val !== "0" && item.attrs.val !== "false" : undefined;
      };
      const underline = kid(font, "u");
      const pattern = kid(kid(node, "fill"), "patternFill");
      // dxf의 단색 채우기는 bgColor에 색이 있다 (셀 모양과 반대)
      const fill = pattern && pattern.attrs.patternType !== "none" ? this.color(kid(pattern, "bgColor")) || this.color(kid(pattern, "fgColor")) : null;
      const border = kid(node, "border");
      const side = (name) => {
        const item = kid(border, name);
        if (!item?.attrs.style || item.attrs.style === "none") return undefined;
        return { style: item.attrs.style, color: this.color(kid(item, "color")) || "#000000" };
      };
      const numFmt = kid(node, "numFmt");
      result = {
        font: font ? { bold: flag("b"), italic: flag("i"), strike: flag("strike"), underline: underline ? underline.attrs.val !== "none" : undefined, color: this.color(kid(font, "color")) || undefined } : {},
        fill,
        border: border ? { left: side("left"), right: side("right"), top: side("top"), bottom: side("bottom") } : {},
        numFmt: numFmt ? numFmt.attrs.formatCode || this.formatCode(numFmt.attrs.numFmtId) : null,
      };
    }
    this.cache.set(key, result);
    return result;
  }

  /** 번호 → 표시 형식 글 */
  formatCode(numFmtId) {
    const id = Number(numFmtId) || 0;
    return this.numFmts.get(id) ?? BUILTIN_FORMATS[id] ?? "General";
  }

  /**
   * 셀 모양 번호 → 화면에 쓸 모양 (만든 것은 기억한다)
   * @returns {{ numFmt, font: { name, size, bold, italic, underline, strike, color }, fill, border: { left, right, top, bottom }, align: { horizontal, vertical, wrap, indent, rotate } }}
   */
  look(index = 0) {
    const known = this.cache.get(index);
    if (known) return known;
    const xf = this.xfs[index] || this.xfs[0];
    const attrs = xf?.attrs || {};
    const font = this.fonts[Number(attrs.fontId) || 0];
    const fill = this.fills[Number(attrs.fillId) || 0];
    const border = this.borders[Number(attrs.borderId) || 0];
    const alignment = kid(xf, "alignment")?.attrs || {};
    const flag = (name) => {
      const node = kid(font, name);
      return !!node && node.attrs.val !== "0" && node.attrs.val !== "false";
    };
    const underline = kid(font, "u");
    const pattern = kid(fill, "patternFill");
    const fillColor = pattern && pattern.attrs.patternType && pattern.attrs.patternType !== "none" ? this.color(kid(pattern, "fgColor")) || this.color(kid(pattern, "bgColor")) : null;
    const side = (name) => {
      const node = kid(border, name) || kid(border, name === "left" ? "start" : name === "right" ? "end" : name);
      if (!node?.attrs.style || node.attrs.style === "none") return null;
      return { style: node.attrs.style, color: this.color(kid(node, "color")) || "#000000" };
    };
    const look = {
      numFmtId: Number(attrs.numFmtId) || 0,
      numFmt: this.formatCode(attrs.numFmtId),
      font: {
        name: kid(font, "name")?.attrs.val || "맑은 고딕",
        size: Number(kid(font, "sz")?.attrs.val) || 11,
        bold: flag("b"),
        italic: flag("i"),
        strike: flag("strike"),
        underline: !!underline && underline.attrs.val !== "none",
        color: this.color(kid(font, "color")),
      },
      fill: fillColor,
      border: { left: side("left"), right: side("right"), top: side("top"), bottom: side("bottom") },
      align: {
        horizontal: alignment.horizontal || "general",
        vertical: alignment.vertical || "bottom",
        wrap: alignment.wrapText === "1" || alignment.wrapText === "true",
        indent: Number(alignment.indent) || 0,
        rotate: Number(alignment.textRotation) || 0,
      },
    };
    this.cache.set(index, look);
    return look;
  }

  /** 같은 것이 있으면 그 번호, 없으면 끝에 더한 번호 */
  #intern(sectionName, element) {
    const section = this.#section(sectionName);
    const items = kids(section, localNameOf(element));
    const text = serializeNode(element);
    const found = items.findIndex((item) => serializeNode(item) === text);
    if (found >= 0) return found;
    section.children.push(element);
    section.attrs.count = String(items.length + 1);
    return items.length;
  }

  #numFmtId(code) {
    for (const [id, value] of this.numFmts) if (value === code) return id;
    for (const [id, value] of Object.entries(BUILTIN_FORMATS)) if (Number(id) <= 49 && value === code) return Number(id);
    const section = this.#section("numFmts");
    let id = 164;
    for (const known of this.numFmts.keys()) if (known >= id) id = known + 1;
    section.children.push({ name: prefixed(this.root, "numFmt"), attrs: { numFmtId: String(id), formatCode: code }, children: [] });
    section.attrs.count = String(kids(section, "numFmt").length);
    this.numFmts.set(id, code);
    return id;
  }

  #el(name, attrs = {}, children = []) {
    return { name: prefixed(this.root, name), attrs, children };
  }

  #colorEl(name, hex) {
    return this.#el(name, { rgb: `FF${hex.replace(/^#/, "").toUpperCase()}` });
  }

  /**
   * 모양 번호 base를 바탕으로 바꾼 모양 번호를 돌려준다.
   * @param {number} base
   * @param {{ bold?, italic?, underline?, strike?, size?, color?, font?, fill?, numFmt?, horizontal?, vertical?, wrap?, indent?, border?: { left?, right?, top?, bottom? } }} change
   *   색은 "#RRGGBB" (fill에 null이면 채우기 없음, color에 null이면 자동). border의 각 변은 { style, color } 또는 null(지우기), 없으면 그대로.
   */
  derive(base, change) {
    const xfs = this.xfs;
    const xf = cloneNode(xfs[base] || xfs[0] || this.#el("xf", { numFmtId: "0", fontId: "0", fillId: "0", borderId: "0", xfId: "0" }));
    const set = (key, value, applyKey) => {
      xf.attrs[key] = String(value);
      if (applyKey) xf.attrs[applyKey] = "1";
    };

    const fontKeys = ["bold", "italic", "underline", "strike", "size", "color", "font"];
    if (fontKeys.some((key) => change[key] !== undefined)) {
      const font = cloneNode(this.fonts[Number(xf.attrs.fontId) || 0] || this.#el("font"));
      const toggle = (name, on) => {
        font.children = font.children.filter((item) => !(typeof item === "object" && item.name?.replace(/^.*:/, "") === name));
        if (on) putInOrder(font, this.#el(name), FONT_ORDER);
      };
      if (change.bold !== undefined) toggle("b", change.bold);
      if (change.italic !== undefined) toggle("i", change.italic);
      if (change.strike !== undefined) toggle("strike", change.strike);
      if (change.underline !== undefined) toggle("u", change.underline);
      if (change.size !== undefined) putInOrder(font, this.#el("sz", { val: String(change.size) }), FONT_ORDER);
      if (change.color !== undefined) {
        if (change.color) putInOrder(font, this.#colorEl("color", change.color), FONT_ORDER);
        else putInOrder(font, this.#el("color", { theme: "1" }), FONT_ORDER);
      }
      if (change.font !== undefined) {
        putInOrder(font, this.#el("name", { val: change.font }), FONT_ORDER);
        // 테마 글꼴(scheme)이 있으면 엑셀이 이름 대신 테마 글꼴을 쓰므로 뗀다
        font.children = font.children.filter((item) => !(typeof item === "object" && item.name?.replace(/^.*:/, "") === "scheme"));
      }
      set("fontId", this.#intern("fonts", font), "applyFont");
    }

    if (change.fill !== undefined) {
      const fill = change.fill
        ? this.#el("fill", {}, [this.#el("patternFill", { patternType: "solid" }, [this.#colorEl("fgColor", change.fill), this.#el("bgColor", { indexed: "64" })])])
        : this.#el("fill", {}, [this.#el("patternFill", { patternType: "none" })]);
      set("fillId", this.#intern("fills", fill), "applyFill");
    }

    if (change.border) {
      const border = cloneNode(this.borders[Number(xf.attrs.borderId) || 0] || this.#el("border"));
      for (const name of [...BORDER_SIDES, "diagonal"]) if (!kid(border, name)) putInOrder(border, this.#el(name), BORDER_ORDER);
      for (const name of BORDER_SIDES) {
        const value = change.border[name];
        if (value === undefined) continue;
        putInOrder(border, value ? this.#el(name, { style: value.style || "thin" }, [this.#colorEl("color", value.color || "#000000")]) : this.#el(name), BORDER_ORDER);
      }
      set("borderId", this.#intern("borders", border), "applyBorder");
    }

    if (change.numFmt !== undefined) set("numFmtId", this.#numFmtId(change.numFmt || "General"), "applyNumberFormat");

    if (["horizontal", "vertical", "wrap", "indent"].some((key) => change[key] !== undefined)) {
      const alignment = cloneNode(kid(xf, "alignment") || this.#el("alignment"));
      if (change.horizontal !== undefined) {
        if (change.horizontal && change.horizontal !== "general") alignment.attrs.horizontal = change.horizontal;
        else delete alignment.attrs.horizontal;
      }
      if (change.vertical !== undefined) {
        if (change.vertical && change.vertical !== "bottom") alignment.attrs.vertical = change.vertical;
        else delete alignment.attrs.vertical;
      }
      if (change.wrap !== undefined) {
        if (change.wrap) alignment.attrs.wrapText = "1";
        else delete alignment.attrs.wrapText;
      }
      if (change.indent !== undefined) {
        if (change.indent > 0) alignment.attrs.indent = String(Math.round(change.indent));
        else delete alignment.attrs.indent;
      }
      if (Object.keys(alignment.attrs).length) putInOrder(xf, alignment, XF_ORDER);
      else xf.children = xf.children.filter((item) => !(typeof item === "object" && item.name?.replace(/^.*:/, "") === "alignment"));
      xf.attrs.applyAlignment = "1";
    }

    return this.#intern("cellXfs", xf);
  }
}

const localNameOf = (element) => element.name.replace(/^.*:/, "");

/** styles.xml이 없는 파일(드묾)과 새 통합 문서에 쓰는 기본 모양. 글꼴은 이름만 가리킨다 (글꼴 파일은 넣지 않는다) */
export const BLANK_STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/><scheme val="minor"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="표준" xfId="0" builtinId="0"/></cellStyles>' +
  '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
  "</styleSheet>";
