// 시트 위 개체(그림·차트) 만들기·옮기기·크기 바꾸기·지우기, 차트 고치기.
// 보기는 drawings.js(그림)·charts.js(차트)가 맡고, 여기서는 그림판(xl/drawings/drawingN.xml)과 차트 파트(xl/charts/chartN.xml)를 고친다.
// 모든 고침은 Workbook.touchPart/rememberPart/touchSheetXml을 거쳐 되돌리기 한 단계가 된다.
//
// 새로 넣는 개체는 oneCellAnchor(왼쪽 위 칸 + 크기)로 둔다. 행·열을 넣으면 따라 움직이고 크기는 그대로다 (엑셀의 '위치만 변함').
// 차트는 DrawingML Chart(ECMA-376 21.2)로 직접 쓰고, 계열 값은 시트 범위(c:f)를 가리킨다. 캐시(numCache·strCache)도 함께 적어
// 범위를 다시 읽지 않는 프로그램에서도 보이게 한다.
import { kid, kids, relKind, relsPathOf, prefixed, putInOrder } from "./parts.js";
import { parseXml, localName, escapeAttr, escapeText } from "./xml.js";
import { WORKSHEET_ORDER, cellKey, ptToPx, widthToPx } from "./workbook.js";
import { colToName, parseSheetRef, quoteSheetName, rangeToA1, toA1 } from "./formula/refs.js";
import { EMU_PER_PX } from "./drawings.js";
import { OpError } from "./ops.js";
import { formatValue, isDateFormat } from "./numfmt.js";
import { FormulaError } from "./formula/evaluate.js";

const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_DRAWING = `${REL_BASE}/drawing`;
const REL_IMAGE = `${REL_BASE}/image`;
const REL_CHART = `${REL_BASE}/chart`;
const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const NS = {
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: REL_BASE,
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
};
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** 그림 한 장의 최대 크기 (바이트) */
export const MAX_IMAGE_BYTES = 20 * 1024 * 1024;

const isElement = (node) => !!node && typeof node === "object" && node.name !== undefined && Array.isArray(node.children);
const text = (node) => (node?.children || []).filter((item) => typeof item === "string").join("");
const num = (value, fallback = 0) => {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
};
const attr = (node, name) => {
  for (const [key, value] of Object.entries(node?.attrs || {})) if (localName(key) === name) return value;
  return undefined;
};
const ANCHORS = ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"];

// ── 그림 바이트 ───────────────────────────────────────────────────────

/** 그림 바이트 → { ext, mime, width, height } (엑셀이 읽는 PNG·JPEG·GIF·BMP만, 모르면 null) */
export const sniffImage = (bytes) => {
  if (!bytes || bytes.length < 24) return null;
  const b = bytes;
  const u16be = (at) => (b[at] << 8) | b[at + 1];
  const u32be = (at) => ((b[at] << 24) >>> 0) + (b[at + 1] << 16) + (b[at + 2] << 8) + b[at + 3];
  const u16le = (at) => b[at] | (b[at + 1] << 8);
  const i32le = (at) => b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24);
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return { ext: "png", mime: "image/png", width: u32be(16), height: u32be(20) };
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { ext: "gif", mime: "image/gif", width: u16le(6), height: u16le(8) };
  if (b[0] === 0x42 && b[1] === 0x4d) return { ext: "bmp", mime: "image/bmp", width: Math.abs(i32le(18)), height: Math.abs(i32le(22)) };
  if (b[0] === 0xff && b[1] === 0xd8) {
    // JPEG: SOFn 표지에서 크기를 읽는다
    let at = 2;
    while (at + 9 < b.length) {
      if (b[at] !== 0xff) {
        at += 1;
        continue;
      }
      const marker = b[at + 1];
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        at += 2;
        continue;
      }
      const length = u16be(at + 2);
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) return { ext: "jpeg", mime: "image/jpeg", width: u16be(at + 7), height: u16be(at + 5) };
      at += 2 + length;
    }
    return { ext: "jpeg", mime: "image/jpeg", width: 0, height: 0 };
  }
  return null;
};

/** base64 글 → 바이트 (브라우저·Node 모두) */
export const decodeBase64 = (value) => {
  const clean = String(value || "").replace(/^data:[^,]*,/, "").replace(/\s+/g, "");
  if (!clean || /[^A-Za-z0-9+/=_-]/.test(clean)) throw new OpError("그림 데이터(base64)를 읽을 수 없어요.");
  const binary = atob(clean.replace(/-/g, "+").replace(/_/g, "/"));
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) out[i] = binary.charCodeAt(i);
  return out;
};

// ── 자리 (칸 + EMU 오프셋 ↔ 시트 px, 100% 기준) ─────────────────────────

export const colPx = (sheet, col) => (sheet.colHidden(col) ? 0 : widthToPx(sheet.colWidth(col)));
export const rowPx = (sheet, row) => (sheet.rowHidden(row) ? 0 : ptToPx(sheet.rowHeight(row)));

/** 칸 자리(왼쪽 위에서 px) */
const startPx = (sizeOf, index) => {
  let sum = 0;
  for (let i = 0; i < index; i += 1) sum += sizeOf(i);
  return sum;
};

/** px 자리 → { index, offset(EMU) }. starts 없이 칸 크기 함수로 센다 */
const pointAlong = (sizeOf, px, limit) => {
  let index = 0;
  let at = 0;
  while (index < limit - 1) {
    const size = sizeOf(index);
    if (at + size > px) break;
    at += size;
    index += 1;
  }
  return { index, offset: Math.max(0, Math.round((px - at) * EMU_PER_PX)) };
};

/** 고정점 → 시트 px 상자 (100%) */
export const anchorRect = (sheet, item) => {
  const point = (p) => ({ x: startPx((c) => colPx(sheet, c), p.col) + p.colOff / EMU_PER_PX, y: startPx((r) => rowPx(sheet, r), p.row) + p.rowOff / EMU_PER_PX });
  if (item.anchor === "two") {
    const a = point(item.from);
    const b = point(item.to);
    return { x: a.x, y: a.y, width: Math.max(1, b.x - a.x), height: Math.max(1, b.y - a.y) };
  }
  const a = item.anchor === "one" ? point(item.from) : { x: item.pos.x / EMU_PER_PX, y: item.pos.y / EMU_PER_PX };
  return { x: a.x, y: a.y, width: item.ext.cx / EMU_PER_PX, height: item.ext.cy / EMU_PER_PX };
};

/** 시트 px → 칸 자리 { col, colOff, row, rowOff } */
export const cellPointAt = (sheet, x, y) => {
  const c = pointAlong((i) => colPx(sheet, i), Math.max(0, x), 16384);
  const r = pointAlong((i) => rowPx(sheet, i), Math.max(0, y), 1048576);
  return { col: c.index, colOff: c.offset, row: r.index, rowOff: r.offset };
};

// ── 그림판 ────────────────────────────────────────────────────────────

const newPartPath = (wb, make) => {
  for (let n = 1; n < 100000; n += 1) {
    const path = make(n);
    if (!wb.pkg.has(path)) return path;
  }
  throw new OpError("새 파일 이름을 정하지 못했어요.");
};

/** 시트의 그림판 경로 (없으면 null) */
export const drawingPathOf = (wb, sheet) => {
  if (!sheet?.path) return null;
  const rel = wb.pkg.rels(sheet.path).find((item) => relKind(item.type) === "drawing" && item.path && wb.pkg.has(item.path));
  return rel ? rel.path : null;
};

/** 그림판을 고칠 준비 (없으면 만든다). 그림판 나무의 뿌리를 돌려준다 */
const drawingForEdit = (wb, sheet) => {
  if (!sheet?.isWorksheet || !sheet.path) throw new OpError("이 시트에는 개체를 넣을 수 없어요.");
  let path = drawingPathOf(wb, sheet);
  if (!path) {
    path = newPartPath(wb, (n) => `xl/drawings/drawing${n}.xml`);
    wb.rememberPart(path);
    wb.pkg.setXml(path, parseXml(`${HEAD}<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"></xdr:wsDr>`));
    wb.touchPart("[Content_Types].xml");
    wb.pkg.setContentType(path, CT_DRAWING);
    wb.touchPart(relsPathOf(sheet.path));
    const id = wb.pkg.addRel(sheet.path, REL_DRAWING, path);
    const root = wb.touchSheetXml(sheet).root;
    if (!Object.keys(root.attrs).some((key) => root.attrs[key] === NS.r && key.startsWith("xmlns:"))) root.attrs["xmlns:r"] = NS.r;
    const prefix = Object.keys(root.attrs).find((key) => root.attrs[key] === NS.r && key.startsWith("xmlns:")).slice(6);
    putInOrder(root, { name: prefixed(root, "drawing"), attrs: { [`${prefix}:id`]: id }, children: [] }, WORKSHEET_ORDER);
  }
  return { path, root: wb.touchPart(path).root };
};

/** 그림판 안 개체 번호(cNvPr id)의 다음 값 */
const nextShapeId = (root) => {
  let max = 1;
  const visit = (node) => {
    if (!isElement(node)) return;
    if (localName(node.name) === "cNvPr") max = Math.max(max, num(node.attrs.id, 0));
    node.children.forEach(visit);
  };
  visit(root);
  return max + 1;
};

const usedNames = (wb, sheet) => new Set(sheetObjects(wb, sheet).map((item) => item.name));
const uniqueName = (taken, base) => {
  for (let n = 1; ; n += 1) {
    const name = `${base} ${n}`;
    if (!taken.has(name)) return name;
  }
};

const pointXml = (tag, p) => `<xdr:${tag}><xdr:col>${p.col}</xdr:col><xdr:colOff>${Math.round(p.colOff)}</xdr:colOff><xdr:row>${p.row}</xdr:row><xdr:rowOff>${Math.round(p.rowOff)}</xdr:rowOff></xdr:${tag}>`;

/** 새 고정점(왼쪽 위 칸 + 크기)을 그림판 끝에 더한다 */
const appendAnchor = (root, from, size, inner) => {
  const xml = parseXml(
    `<xdr:oneCellAnchor xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">${pointXml("from", from)}<xdr:ext cx="${Math.round(size.width * EMU_PER_PX)}" cy="${Math.round(size.height * EMU_PER_PX)}"/>${inner}<xdr:clientData/></xdr:oneCellAnchor>`
  ).root;
  root.children.push(xml);
  return xml;
};

const clampSize = (width, height, max = { width: 640, height: 480 }) => {
  if (!(width > 0) || !(height > 0)) return { width: 320, height: 240 };
  const scale = Math.min(1, max.width / width, max.height / height);
  return { width: Math.max(8, Math.round(width * scale)), height: Math.max(8, Math.round(height * scale)) };
};

const pickSize = (value, fallback, key) => {
  if (value === undefined || value === null || value === "") return fallback;
  const size = Number(value);
  if (!(size >= 8 && size <= 4000)) throw new OpError(`${key}는 8~4000(px) 사이 숫자예요.`);
  return Math.round(size);
};

/**
 * 그림을 넣는다.
 * @param {{ bytes: Uint8Array, name?: string, cell: { row, col }, width?: number, height?: number, description?: string }} options 크기는 px(100%)
 */
export const addPicture = (wb, sheet, { bytes, name = "", cell, width, height, description = "" }) => {
  if (!bytes?.length) throw new OpError("그림 데이터가 비어 있어요.");
  if (bytes.length > MAX_IMAGE_BYTES) throw new OpError(`그림이 너무 커요 (${Math.round(bytes.length / 1024 / 1024)}MB). 20MB 아래로 줄여 주세요.`);
  const info = sniffImage(bytes);
  if (!info) throw new OpError("PNG·JPG·GIF·BMP 그림만 넣을 수 있어요.");
  const natural = clampSize(info.width, info.height);
  let size = natural;
  if (width || height) {
    const ratio = info.width && info.height ? info.height / info.width : natural.height / natural.width;
    const w = pickSize(width, height ? Math.round(Number(height) / ratio) : natural.width, "width");
    const h = pickSize(height, Math.round(w * ratio), "height");
    size = { width: w, height: h };
  }
  const media = newPartPath(wb, (n) => `xl/media/image${n}.${info.ext}`);
  wb.rememberPart(media);
  wb.pkg.setBytes(media, bytes);
  wb.touchPart("[Content_Types].xml");
  wb.pkg.setContentType(media, info.mime);
  const drawing = drawingForEdit(wb, sheet);
  wb.touchPart(relsPathOf(drawing.path));
  const rId = wb.pkg.addRel(drawing.path, REL_IMAGE, media);
  const shownName = String(name || "").trim().slice(0, 100) || uniqueName(usedNames(wb, sheet), "그림");
  const id = nextShapeId(drawing.root);
  const descr = String(description || "").slice(0, 500);
  appendAnchor(
    drawing.root,
    { col: cell.col, colOff: 0, row: cell.row, rowOff: 0 },
    size,
    `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${escapeAttr(shownName)}"${descr ? ` descr="${escapeAttr(descr)}"` : ""}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
      `<xdr:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
      `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(size.width * EMU_PER_PX)}" cy="${Math.round(size.height * EMU_PER_PX)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`
  );
  return { name: shownName, size, id: objectId(drawing.path, anchorNodes(drawing.root).length - 1) };
};

// ── 개체 목록 ─────────────────────────────────────────────────────────

const anchorNodes = (root) => (root?.children || []).filter((item) => isElement(item) && ANCHORS.includes(localName(item.name)));
const objectId = (drawingPath, index) => `${drawingPath}#${index}`;

const cellPoint = (node) => (node ? { col: num(text(kid(node, "col"))), colOff: num(text(kid(node, "colOff"))), row: num(text(kid(node, "row"))), rowOff: num(text(kid(node, "rowOff"))) } : null);

/** 고정점 안 내용 (mc:AlternateContent는 Fallback을 본다) */
const contentOf = (node) => {
  const out = [];
  for (const item of node?.children || []) {
    if (!isElement(item)) continue;
    if (localName(item.name) === "AlternateContent") out.push(...contentOf(kid(item, "Fallback") || kid(item, "Choice")));
    else out.push(item);
  }
  return out;
};

/**
 * 시트 위 개체 목록 (그림판에 바로 놓인 고정점마다 하나).
 * @returns {Array<{ id, index, drawingPath, node, kind: "picture"|"chart"|"group"|"shape"|"other", name, anchor, from, to, pos, ext, chartPath: string|null, imagePath: string|null }>}
 */
export const sheetObjects = (wb, sheet) => {
  const path = drawingPathOf(wb, sheet);
  if (!path) return [];
  let root;
  try {
    root = wb.pkg.xml(path)?.root;
  } catch {
    return [];
  }
  const rels = wb.pkg.rels(path);
  return anchorNodes(root).map((node, index) => {
    const kind = localName(node.name);
    const extNode = kid(node, "ext");
    const posNode = kid(node, "pos");
    const item = {
      id: objectId(path, index),
      index,
      drawingPath: path,
      node,
      anchor: kind === "twoCellAnchor" ? "two" : kind === "oneCellAnchor" ? "one" : "absolute",
      from: cellPoint(kid(node, "from")),
      to: cellPoint(kid(node, "to")),
      pos: posNode ? { x: num(posNode.attrs.x), y: num(posNode.attrs.y) } : null,
      ext: extNode ? { cx: num(extNode.attrs.cx), cy: num(extNode.attrs.cy) } : null,
      kind: "other",
      name: "",
      chartPath: null,
      imagePath: null,
    };
    for (const content of contentOf(node)) {
      const name = localName(content.name);
      if (name === "pic") {
        const cNvPr = kid(kid(content, "nvPicPr"), "cNvPr");
        const rId = attr(kid(kid(content, "blipFill"), "blip"), "embed");
        item.kind = "picture";
        item.name = cNvPr?.attrs.name || "";
        item.description = cNvPr?.attrs.descr || "";
        item.imagePath = rels.find((rel) => rel.id === rId)?.path || null;
      } else if (name === "graphicFrame") {
        const cNvPr = kid(kid(content, "nvGraphicFramePr"), "cNvPr");
        const rId = attr(kid(kid(kid(content, "graphic"), "graphicData"), "chart"), "id");
        const rel = rId ? rels.find((entry) => entry.id === rId) : null;
        item.kind = rel && relKind(rel.type) === "chart" ? "chart" : "other";
        item.name = cNvPr?.attrs.name || "";
        item.chartPath = item.kind === "chart" ? rel.path : null;
      } else if (name === "grpSp") {
        item.kind = "group";
        item.name = kid(kid(content, "nvGrpSpPr"), "cNvPr")?.attrs.name || "";
      } else if (name === "sp" || name === "cxnSp") {
        item.kind = "shape";
        item.name = kid(kid(content, name === "sp" ? "nvSpPr" : "nvCxnSpPr"), "cNvPr")?.attrs.name || "";
      } else continue;
      break;
    }
    return item;
  });
};

const KIND_LABEL = { picture: "그림", chart: "차트", group: "묶음", shape: "도형", other: "개체" };

/** 개체 찾기: id("…#0"), 이름(대소문자 무관), 또는 1부터 순번 */
export const findObject = (wb, sheet, ref) => {
  const list = sheetObjects(wb, sheet);
  if (ref === undefined || ref === null || ref === "") throw new OpError(`object에 개체 이름이나 번호를 주세요. ${describeObjectsShort(list)}`);
  const value = String(ref).trim();
  const found =
    list.find((item) => item.id === value) ||
    (/^\d+$/.test(value) ? list[Number(value) - 1] : null) ||
    list.find((item) => item.name.toLowerCase() === value.toLowerCase());
  if (!found) throw new OpError(`'${value}' 개체가 '${sheet.name}' 시트에 없어요. ${describeObjectsShort(list)}`);
  return found;
};

const describeObjectsShort = (list) => (list.length ? `있는 개체: ${list.map((item, i) => `${i + 1}. ${KIND_LABEL[item.kind]} '${item.name}'`).join(", ")}` : "이 시트에는 개체가 없어요.");

// ── 옮기기·크기 바꾸기·지우기 ──────────────────────────────────────────

const setPoint = (node, p) => {
  const set = (name, value) => {
    const target = kid(node, name);
    if (target) target.children = [String(Math.max(0, Math.round(value)))];
  };
  set("col", p.col);
  set("colOff", p.colOff);
  set("row", p.row);
  set("rowOff", p.rowOff);
};

/** 개체 안 그림(pic)의 xfrm 크기도 맞춘다 (고정점과 다르면 다른 프로그램이 헷갈린다) */
const syncPictureExt = (anchorNode, cx, cy) => {
  for (const content of contentOf(anchorNode)) {
    if (localName(content.name) !== "pic") continue;
    const ext = kid(kid(kid(content, "spPr"), "xfrm"), "ext");
    if (ext) {
      ext.attrs.cx = String(Math.round(cx));
      ext.attrs.cy = String(Math.round(cy));
    }
  }
};

/**
 * 개체 자리·크기를 바꾼다 (시트 px, 100% 기준 상자). 화면에서는 칸 너비를 아는 쪽(points)을 함께 줄 수 있다.
 * @param {{ x, y, width, height }} rect
 * @param {{ from?: object, to?: object }} [points] 화면이 잰 칸 자리 (없으면 시트 열 너비·행 높이로 잰다)
 */
export const setObjectRect = (wb, sheet, ref, rect, points = null) => {
  const item = typeof ref === "object" && ref?.node ? ref : findObject(wb, sheet, ref);
  const width = Math.max(4, rect.width);
  const height = Math.max(4, rect.height);
  const x = Math.max(0, rect.x);
  const y = Math.max(0, rect.y);
  wb.touchPart(item.drawingPath);
  const node = item.node;
  const cx = width * EMU_PER_PX;
  const cy = height * EMU_PER_PX;
  if (item.anchor === "absolute") {
    const pos = kid(node, "pos");
    pos.attrs.x = String(Math.round(x * EMU_PER_PX));
    pos.attrs.y = String(Math.round(y * EMU_PER_PX));
    const ext = kid(node, "ext");
    ext.attrs.cx = String(Math.round(cx));
    ext.attrs.cy = String(Math.round(cy));
  } else {
    const from = points?.from || cellPointAt(sheet, x, y);
    setPoint(kid(node, "from"), from);
    if (item.anchor === "two") setPoint(kid(node, "to"), points?.to || cellPointAt(sheet, x + width, y + height));
    else {
      const ext = kid(node, "ext");
      ext.attrs.cx = String(Math.round(cx));
      ext.attrs.cy = String(Math.round(cy));
    }
  }
  syncPictureExt(node, cx, cy);
  return { name: item.name, kind: item.kind };
};

/** 개체를 지운다. 차트 파트와 (다른 데서 쓰지 않는) 그림 파일도 뺀다 */
export const deleteObject = (wb, sheet, ref) => {
  const item = typeof ref === "object" && ref?.node ? ref : findObject(wb, sheet, ref);
  const root = wb.touchPart(item.drawingPath).root;
  root.children = root.children.filter((child) => child !== item.node);
  // 개체가 쓰던 관계 id
  const ids = new Set();
  const visit = (node) => {
    if (!isElement(node)) return;
    for (const [key, value] of Object.entries(node.attrs)) if (["embed", "link", "id"].includes(localName(key)) && key.includes(":") && /^rId/i.test(value)) ids.add(value);
    node.children.forEach(visit);
  };
  visit(item.node);
  // 남은 개체가 같은 관계를 쓰면 둔다
  const still = new Set();
  const visitRest = (node) => {
    if (!isElement(node)) return;
    for (const [key, value] of Object.entries(node.attrs)) if (key.includes(":") && ids.has(value)) still.add(value);
    node.children.forEach(visitRest);
  };
  visitRest(root);
  const rels = wb.pkg.rels(item.drawingPath);
  const relsPath = relsPathOf(item.drawingPath);
  for (const id of ids) {
    if (still.has(id)) continue;
    const rel = rels.find((entry) => entry.id === id);
    if (!rel) continue;
    wb.touchPart(relsPath);
    wb.pkg.removeRel(item.drawingPath, id);
    if (!rel.path) continue;
    const kind = relKind(rel.type);
    if (kind === "chart") removeChartPart(wb, rel.path);
    else if (kind === "image" && !partReferenced(wb, rel.path)) {
      wb.rememberPart(rel.path);
      wb.touchPart("[Content_Types].xml");
      wb.pkg.remove(rel.path);
      wb.pkg.removeContentType(rel.path);
    }
  }
  return { name: item.name, kind: item.kind };
};

/** 겹친 개체의 차례 (그림판 안 차례가 곧 그리는 차례: 뒤에 있을수록 위) */
export const ARRANGE = { front: "맨 앞으로 가져오기", forward: "앞으로 가져오기", backward: "뒤로 보내기", back: "맨 뒤로 보내기" };

/**
 * 개체 차례를 바꾼다. 같은 그림판 안의 고정점 차례를 옮긴다.
 * @param {"front"|"forward"|"backward"|"back"} where
 * @returns {{ name, id: string, moved: boolean }} id는 옮긴 뒤의 새 id
 */
export const arrangeObject = (wb, sheet, ref, where) => {
  if (!ARRANGE[where]) throw new OpError(`order는 ${Object.keys(ARRANGE).join(", ")} 가운데 하나예요.`);
  const item = typeof ref === "object" && ref?.node ? ref : findObject(wb, sheet, ref);
  const root = wb.pkg.xml(item.drawingPath).root;
  const anchors = anchorNodes(root);
  const from = anchors.indexOf(item.node);
  const to = where === "front" ? anchors.length - 1 : where === "back" ? 0 : where === "forward" ? Math.min(anchors.length - 1, from + 1) : Math.max(0, from - 1);
  if (from < 0 || to === from) return { name: item.name, id: item.id, moved: false };
  wb.touchPart(item.drawingPath);
  const order = [...anchors];
  order.splice(from, 1);
  order.splice(to, 0, item.node);
  // 고정점이 아닌 자식(주석·확장 등)은 제자리에 두고, 고정점 자리에만 새 차례를 채운다
  let next = 0;
  root.children = root.children.map((child) => (isElement(child) && ANCHORS.includes(localName(child.name)) ? order[next++] : child));
  return { name: item.name, id: objectId(item.drawingPath, to), moved: true };
};

/** 묶음 안 어떤 관계 파일이 이 파일을 가리키는지 */
const partReferenced = (wb, partPath) => {
  for (const path of [...wb.pkg.files.keys(), ...wb.pkg.trees.keys()]) {
    if (!path.endsWith(".rels")) continue;
    const source = path.replace(/_rels\/([^/]+)\.rels$/, "$1");
    if (wb.pkg.rels(source).some((rel) => rel.path === partPath)) return true;
  }
  return false;
};

const removeChartPart = (wb, chartPath) => {
  // 차트에 딸린 파일(스타일·색·사용자 도형)까지
  const relsPath = relsPathOf(chartPath);
  for (const rel of wb.pkg.rels(chartPath)) {
    if (!rel.path || !wb.pkg.has(rel.path)) continue;
    wb.rememberPart(rel.path);
    wb.touchPart("[Content_Types].xml");
    wb.pkg.remove(rel.path);
    wb.pkg.removeContentType(rel.path);
  }
  if (wb.pkg.has(relsPath)) {
    wb.rememberPart(relsPath);
    wb.pkg.remove(relsPath);
  }
  wb.rememberPart(chartPath);
  wb.touchPart("[Content_Types].xml");
  wb.pkg.remove(chartPath);
  wb.pkg.removeContentType(chartPath);
};

/** 개체 이름 바꾸기 */
export const renameObject = (wb, sheet, ref, name) => {
  const item = typeof ref === "object" && ref?.node ? ref : findObject(wb, sheet, ref);
  const next = String(name || "").trim().slice(0, 100);
  if (!next) throw new OpError("새 이름을 주세요.");
  wb.touchPart(item.drawingPath);
  for (const content of contentOf(item.node)) {
    const holder = { pic: "nvPicPr", graphicFrame: "nvGraphicFramePr", grpSp: "nvGrpSpPr", sp: "nvSpPr", cxnSp: "nvCxnSpPr" }[localName(content.name)];
    const cNvPr = holder ? kid(kid(content, holder), "cNvPr") : null;
    if (cNvPr) {
      cNvPr.attrs.name = next;
      break;
    }
  }
  return { name: next };
};

// ── 차트 ──────────────────────────────────────────────────────────────

/** 차트 종류: 바깥(AI·화면)에서 쓰는 이름 */
export const CHART_TYPES = {
  column: "세로 막대",
  bar: "가로 막대",
  line: "꺾은선",
  area: "영역",
  pie: "원형",
  doughnut: "도넛",
  scatter: "분산형",
  radar: "방사형",
};
export const CHART_GROUPINGS = { clustered: "묶은", stacked: "누적", percent: "100% 누적" };
const LEGEND_POS = { bottom: "b", right: "r", top: "t", left: "l" };

const cellValue = (sheet, row, col) => {
  const value = sheet.value(row, col);
  return value instanceof FormulaError ? null : value;
};
const cellFormat = (wb, sheet, row, col) => {
  const cell = sheet.cells.get(cellKey(row, col));
  return cell ? wb.styles.look(cell.s).numFmt || "General" : "General";
};
const isNumberCell = (wb, sheet, row, col) => typeof cellValue(sheet, row, col) === "number" && !isDateFormat(cellFormat(wb, sheet, row, col));
const isLabelCell = (wb, sheet, row, col) => {
  const value = cellValue(sheet, row, col);
  return value === null || value === "" || typeof value === "string" || typeof value === "boolean" || (typeof value === "number" && isDateFormat(cellFormat(wb, sheet, row, col)));
};

const refText = (sheet, range) => {
  const abs = (row, col) => toA1(row, col, { rowAbs: true, colAbs: true });
  const area = range.top === range.bottom && range.left === range.right ? abs(range.top, range.left) : `${abs(range.top, range.left)}:${abs(range.bottom, range.right)}`;
  return `${quoteSheetName(sheet.name)}!${area}`;
};

/**
 * 범위 → 계열 (엑셀처럼: 행이 열보다 많으면 열마다 계열, 첫 행이 글이면 계열 이름, 첫 열이 글·날짜면 항목 이름).
 * @param {"auto"|"columns"|"rows"} by
 */
export const seriesFromRange = (wb, sheet, range, { by = "auto", type = "column" } = {}) => {
  // 떨어진 범위(joinAreas): 고르지 않은 열·행은 없는 것으로 본다. 계열 하나가 이어진 칸이 되게 방향을 정한다
  const useCol = (col) => !range.cols || range.cols.has(col);
  const useRow = (row) => !range.rows || range.rows.has(row);
  if (range.cols) by = "columns";
  else if (range.rows) by = "rows";
  const rows = range.rows ? range.rows.size : range.bottom - range.top + 1;
  const cols = range.cols ? range.cols.size : range.right - range.left + 1;
  if (rows * cols > 200000) throw new OpError("차트 범위가 너무 커요. 20만 칸 안으로 골라 주세요.");
  const rowAll = (row, from, to, test) => {
    for (let col = from; col <= to; col += 1) if (useCol(col) && !test(wb, sheet, row, col)) return false;
    return true;
  };
  const colAll = (col, from, to, test) => {
    for (let row = from; row <= to; row += 1) if (useRow(row) && !test(wb, sheet, row, col)) return false;
    return true;
  };
  const someText = (cells) => cells.some(([row, col]) => typeof cellValue(sheet, row, col) === "string" && cellValue(sheet, row, col) !== "");
  // 머리 행·항목 열 알아보기
  let headerRow = rows > 1 && rowAll(range.top, range.left, range.right, isLabelCell) && someText(Array.from({ length: range.right - range.left + 1 }, (_, i) => [range.top, range.left + i]).filter(([, col]) => useCol(col)));
  let labelCol = cols > 1 && colAll(range.left, range.top + (headerRow ? 1 : 0), range.bottom, isLabelCell);
  // 분산형: 첫 열이 숫자면 X 값
  const scatterX = type === "scatter" && cols > 1 && !labelCol;
  // 첫 행만 글이고 왼쪽 위가 비었으면 (엑셀과 같다) 첫 열도 항목 이름
  if (!labelCol && headerRow && cols > 1 && (cellValue(sheet, range.top, range.left) === null || cellValue(sheet, range.top, range.left) === "") && type !== "scatter") labelCol = true;
  if (!headerRow && rows > 1 && labelCol && rowAll(range.top, range.left + 1, range.right, isLabelCell)) headerRow = true;
  const bodyRows = rows - (headerRow ? 1 : 0);
  const bodyCols = cols - (labelCol || scatterX ? 1 : 0);
  if (bodyRows < 1 || bodyCols < 1) throw new OpError("차트로 그릴 숫자가 없어요. 머리글과 숫자가 든 범위를 골라 주세요.");
  const inColumns = by === "columns" ? true : by === "rows" ? false : type === "scatter" ? true : bodyRows >= bodyCols;
  const series = [];
  if (inColumns) {
    const top = range.top + (headerRow ? 1 : 0);
    for (let col = range.left + (labelCol || scatterX ? 1 : 0); col <= range.right; col += 1) {
      if (!useCol(col)) continue;
      series.push({
        name: headerRow ? { ref: refText(sheet, { top: range.top, left: col, bottom: range.top, right: col }) } : { text: `계열${series.length + 1}` },
        cat: labelCol || scatterX ? { ref: refText(sheet, { top, left: range.left, bottom: range.bottom, right: range.left }) } : null,
        val: { ref: refText(sheet, { top, left: col, bottom: range.bottom, right: col }) },
      });
    }
  } else {
    const left = range.left + (labelCol ? 1 : 0);
    for (let row = range.top + (headerRow ? 1 : 0); row <= range.bottom; row += 1) {
      if (!useRow(row)) continue;
      series.push({
        name: labelCol ? { ref: refText(sheet, { top: row, left: range.left, bottom: row, right: range.left }) } : { text: `계열${series.length + 1}` },
        cat: headerRow ? { ref: refText(sheet, { top: range.top, left, bottom: range.top, right: range.right }) } : null,
        val: { ref: refText(sheet, { top: row, left, bottom: row, right: range.right }) },
      });
    }
  }
  // 숫자가 하나도 없는 계열(부서 이름 열 등)은 뺀다
  const numeric = series.filter((item) => readValues(wb, item.val.ref).some((entry) => typeof entry.value === "number"));
  if (!numeric.length) throw new OpError(`${rangeToA1(range)}에 차트로 그릴 숫자가 없어요.`);
  if (numeric.length > 64) throw new OpError(`계열이 ${numeric.length}개나 돼요. 64개 안으로 범위를 줄이거나 series_in을 바꿔 주세요.`);
  return { series: numeric, inColumns, headerRow, labelCol: labelCol || scatterX };
};

/** 범위 글 → 지금 값들 [{ value, format }] */
const readValues = (wb, ref) => {
  const parsed = parseSheetRef(String(ref || ""));
  const sheet = parsed?.sheet ? wb.sheet(parsed.sheet) : null;
  if (!sheet?.isWorksheet) return [];
  const { top, left, bottom, right } = parsed.range;
  const out = [];
  for (let row = top; row <= bottom; row += 1) for (let col = left; col <= right; col += 1) out.push({ value: cellValue(sheet, row, col), format: cellFormat(wb, sheet, row, col) });
  return out;
};

const strCache = (wb, ref) => {
  const values = readValues(wb, ref);
  return `<c:strCache><c:ptCount val="${values.length}"/>${values
    .map((item, index) => {
      if (item.value === null || item.value === "") return "";
      const shown = typeof item.value === "number" ? formatValue(item.value, item.format, { date1904: wb.date1904 }).text : String(item.value);
      return `<c:pt idx="${index}"><c:v>${escapeText(shown)}</c:v></c:pt>`;
    })
    .join("")}</c:strCache>`;
};

const numCache = (wb, ref) => {
  const values = readValues(wb, ref);
  const format = values.find((item) => typeof item.value === "number")?.format || "General";
  return `<c:numCache><c:formatCode>${escapeText(format)}</c:formatCode><c:ptCount val="${values.length}"/>${values
    .map((item, index) => (typeof item.value === "number" && Number.isFinite(item.value) ? `<c:pt idx="${index}"><c:v>${item.value}</c:v></c:pt>` : ""))
    .join("")}</c:numCache>`;
};

const richXml = (value, size = 1400, bold = false) =>
  `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${bold ? 1 : 0}"/></a:pPr><a:r><a:rPr lang="ko-KR" sz="${size}" b="${bold ? 1 : 0}"/><a:t>${escapeText(value)}</a:t></a:r></a:p></c:rich></c:tx>`;
const titleXml = (value, size) => `<c:title>${richXml(value, size)}<c:overlay val="0"/></c:title>`;

const labelsXml = (spec) =>
  spec.labels
    ? `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${spec.type === "pie" || spec.type === "doughnut" ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${spec.type === "pie" || spec.type === "doughnut" ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`
    : "";

const accent = (index) => `<a:schemeClr val="accent${(index % 6) + 1}"/>`;

/** 계열 하나의 XML */
const seriesXml = (wb, spec, item, index) => {
  const { type } = spec;
  const name = item.name?.ref
    ? `<c:tx><c:strRef><c:f>${escapeText(item.name.ref)}</c:f>${strCache(wb, item.name.ref)}</c:strRef></c:tx>`
    : `<c:tx><c:v>${escapeText(item.name?.text || `계열${index + 1}`)}</c:v></c:tx>`;
  const cat = item.cat?.ref
    ? type === "scatter"
      ? `<c:xVal><c:numRef><c:f>${escapeText(item.cat.ref)}</c:f>${numCache(wb, item.cat.ref)}</c:numRef></c:xVal>`
      : `<c:cat><c:strRef><c:f>${escapeText(item.cat.ref)}</c:f>${strCache(wb, item.cat.ref)}</c:strRef></c:cat>`
    : "";
  const val = `<c:${type === "scatter" ? "yVal" : "val"}><c:numRef><c:f>${escapeText(item.val.ref)}</c:f>${numCache(wb, item.val.ref)}</c:numRef></c:${type === "scatter" ? "yVal" : "val"}>`;
  const head = `<c:idx val="${index}"/><c:order val="${index}"/>${name}`;
  const fill = `<c:spPr><a:solidFill>${accent(index)}</a:solidFill></c:spPr>`;
  const line = `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill>${accent(index)}</a:solidFill><a:round/></a:ln></c:spPr>`;
  const marker = `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill>${accent(index)}</a:solidFill><a:ln w="9525"><a:solidFill>${accent(index)}</a:solidFill></a:ln></c:spPr></c:marker>`;
  if (type === "column" || type === "bar") return `<c:ser>${head}${fill}<c:invertIfNegative val="0"/>${labelsXml(spec)}${cat}${val}</c:ser>`;
  if (type === "line") return `<c:ser>${head}${line}${marker}${labelsXml(spec)}${cat}${val}<c:smooth val="0"/></c:ser>`;
  if (type === "area") return `<c:ser>${head}${fill}${labelsXml(spec)}${cat}${val}</c:ser>`;
  if (type === "pie" || type === "doughnut") return `<c:ser>${head}${labelsXml(spec)}${cat}${val}</c:ser>`;
  if (type === "scatter") return `<c:ser>${head}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>${marker}${labelsXml(spec)}${cat}${val}<c:smooth val="0"/></c:ser>`;
  if (type === "radar") return `<c:ser>${head}${line}${marker}${labelsXml(spec)}${cat}${val}</c:ser>`;
  throw new OpError(`알 수 없는 차트 종류: ${type}`);
};

const axisTitle = (value) => (value ? titleXml(value, 1000) : "");
const GRID_LINE = '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>';
const AXIS_LINE = '<c:spPr><a:noFill/><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>';
const catAxXml = (id, cross, pos, title = "") =>
  `<c:catAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${axisTitle(title)}<c:numFmt formatCode="General" sourceLinked="1"/>` +
  `<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${AXIS_LINE}<c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
const valAxXml = (id, cross, pos, { title = "", grid = true, between = "between", percent = false } = {}) =>
  `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${grid ? `<c:majorGridlines>${GRID_LINE}</c:majorGridlines>` : ""}${axisTitle(title)}` +
  `<c:numFmt formatCode="${percent ? "0%" : "General"}" sourceLinked="${percent ? 0 : 1}"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:crossBetween val="${between}"/></c:valAx>`;

/** 차트 설명(spec) → 차트 파트 XML */
export const buildChartXml = (wb, spec) => {
  const { type } = spec;
  if (!CHART_TYPES[type]) throw new OpError(`차트 종류는 ${Object.keys(CHART_TYPES).join(", ")} 가운데 하나예요.`);
  const pieLike = type === "pie" || type === "doughnut";
  const series = pieLike ? spec.series.slice(0, 1) : spec.series;
  const grouping = spec.grouping === "stacked" ? "stacked" : spec.grouping === "percent" ? "percentStacked" : null;
  const sers = series.map((item, index) => seriesXml(wb, spec, item, index)).join("");
  const AX1 = 500000001;
  const AX2 = 500000002;
  let plot;
  let axes = "";
  if (type === "column" || type === "bar") {
    plot = `<c:barChart><c:barDir val="${type === "bar" ? "bar" : "col"}"/><c:grouping val="${grouping || "clustered"}"/><c:varyColors val="0"/>${sers}<c:gapWidth val="${grouping ? 80 : 150}"/>${grouping ? '<c:overlap val="100"/>' : ""}<c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:barChart>`;
    axes = catAxXml(AX1, AX2, type === "bar" ? "l" : "b", spec.xTitle) + valAxXml(AX2, AX1, type === "bar" ? "b" : "l", { title: spec.yTitle, percent: grouping === "percentStacked" });
  } else if (type === "line") {
    plot = `<c:lineChart><c:grouping val="${grouping || "standard"}"/><c:varyColors val="0"/>${sers}<c:marker val="1"/><c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:lineChart>`;
    axes = catAxXml(AX1, AX2, "b", spec.xTitle) + valAxXml(AX2, AX1, "l", { title: spec.yTitle, percent: grouping === "percentStacked" });
  } else if (type === "area") {
    plot = `<c:areaChart><c:grouping val="${grouping || "standard"}"/><c:varyColors val="0"/>${sers}<c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:areaChart>`;
    axes = catAxXml(AX1, AX2, "b", spec.xTitle) + valAxXml(AX2, AX1, "l", { title: spec.yTitle, between: "midCat", percent: grouping === "percentStacked" });
  } else if (type === "pie") {
    plot = `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`;
  } else if (type === "doughnut") {
    plot = `<c:doughnutChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
  } else if (type === "scatter") {
    plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}<c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:scatterChart>`;
    axes = valAxXml(AX1, AX2, "b", { title: spec.xTitle, grid: false, between: "midCat" }) + valAxXml(AX2, AX1, "l", { title: spec.yTitle, between: "midCat" });
  } else {
    plot = `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${sers}<c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:radarChart>`;
    axes = catAxXml(AX1, AX2, "b") + valAxXml(AX2, AX1, "l");
  }
  const legend = spec.legend && spec.legend !== "none" ? `<c:legend><c:legendPos val="${LEGEND_POS[spec.legend] || "b"}"/><c:overlay val="0"/></c:legend>` : "";
  const title = spec.title ? `${titleXml(spec.title, 1400)}<c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
  return parseXml(
    `${HEAD}<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:date1904 val="${wb.date1904 ? 1 : 0}"/><c:lang val="ko-KR"/><c:roundedCorners val="0"/>` +
      `<c:chart>${title}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
      `<c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill><a:round/></a:ln></c:spPr>` +
      `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>` +
      `<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>`
  );
};

const KIND_OF_PLOT = { barChart: "column", bar3DChart: "column", lineChart: "line", line3DChart: "line", areaChart: "area", area3DChart: "area", pieChart: "pie", pie3DChart: "pie", ofPieChart: "pie", doughnutChart: "doughnut", scatterChart: "scatter", bubbleChart: "scatter", radarChart: "radar" };

const plainRich = (node) => {
  const out = [];
  const visit = (item) => {
    if (!isElement(item)) return;
    if (localName(item.name) === "t") out.push(text(item));
    item.children.forEach(visit);
  };
  visit(node);
  return out.join("");
};

/** 차트 파트 → spec (이 앱이 다시 쓸 수 있는 모양: 종류·제목·범례·계열 범위). 읽을 수 없으면 null */
export const chartSpecOf = (wb, chartPath) => {
  const root = wb.pkg.xml(chartPath)?.root;
  const chart = kid(root, "chart");
  const plotArea = kid(chart, "plotArea");
  const plots = (plotArea?.children || []).filter((item) => isElement(item) && localName(item.name).endsWith("Chart"));
  const first = plots[0];
  if (!first) return null;
  let type = KIND_OF_PLOT[localName(first.name)];
  if (!type) return null;
  if (type === "column" && kid(first, "barDir")?.attrs.val === "bar") type = "bar";
  const groupingValue = kid(first, "grouping")?.attrs.val;
  const grouping = groupingValue === "stacked" ? "stacked" : groupingValue === "percentStacked" ? "percent" : "clustered";
  const ref = (node) => {
    const holder = kid(node, "numRef") || kid(node, "strRef");
    const f = holder ? text(kid(holder, "f")).trim() : "";
    return f || null;
  };
  const series = [];
  for (const plot of plots) {
    for (const ser of kids(plot, "ser")) {
      const tx = kid(ser, "tx");
      const nameRef = tx ? ref(tx) : null;
      const valRef = ref(kid(ser, "val") || kid(ser, "yVal"));
      if (!valRef) continue;
      const catRef = ref(kid(ser, "cat") || kid(ser, "xVal"));
      series.push({ name: nameRef ? { ref: nameRef } : { text: text(kid(tx, "v")) || `계열${series.length + 1}` }, cat: catRef ? { ref: catRef } : null, val: { ref: valRef } });
    }
  }
  const titleNode = kid(chart, "title");
  const legendPos = kid(kid(chart, "legend"), "legendPos")?.attrs.val;
  const axisTitle = (kindName) => {
    const axis = (plotArea?.children || []).find((item) => isElement(item) && localName(item.name) === kindName);
    return axis && kid(axis, "title") ? plainRich(kid(kid(axis, "title"), "tx")) : "";
  };
  const firstSer = kids(first, "ser")[0];
  const labels = !!(kid(firstSer, "dLbls") && (kid(kid(firstSer, "dLbls"), "showVal")?.attrs.val === "1" || kid(kid(firstSer, "dLbls"), "showPercent")?.attrs.val === "1"));
  return {
    type,
    grouping,
    title: titleNode ? plainRich(kid(titleNode, "tx")) || "" : "",
    legend: kid(chart, "legend") ? Object.entries(LEGEND_POS).find(([, pos]) => pos === legendPos)?.[0] || "right" : "none",
    labels,
    xTitle: type === "scatter" ? "" : axisTitle("catAx"),
    yTitle: axisTitle("valAx"),
    series,
  };
};

/** 계열 범위들이 한 덩어리면 그 범위 (차트를 고칠 때 데이터 범위 칸에 보인다) */
export const chartDataRange = (spec) => {
  if (!spec?.series?.length) return null;
  let sheetName = null;
  let box = null;
  for (const item of spec.series) {
    for (const part of [item.name?.ref, item.cat?.ref, item.val?.ref]) {
      if (!part) continue;
      const parsed = parseSheetRef(part);
      if (!parsed?.sheet) return null;
      if (sheetName && sheetName.toLowerCase() !== parsed.sheet.toLowerCase()) return null;
      sheetName = parsed.sheet;
      const r = parsed.range;
      box = box ? { top: Math.min(box.top, r.top), left: Math.min(box.left, r.left), bottom: Math.max(box.bottom, r.bottom), right: Math.max(box.right, r.right) } : { ...r };
    }
  }
  return box ? { sheet: sheetName, range: box, text: `${quoteSheetName(sheetName)}!${rangeToA1(box)}` } : null;
};

/** 칸 둘레의 데이터 덩어리 (엑셀의 '현재 영역': 빈 행·열을 만날 때까지 넓힌다). 빈 칸이면 null */
export const currentRegion = (sheet, row, col) => {
  const filled = (r, c) => {
    if (r < 0 || c < 0) return false;
    const value = sheet.value(r, c);
    return value !== null && value !== undefined && value !== "";
  };
  let box = { top: row, left: col, bottom: row, right: col };
  for (let guard = 0; guard < 2000; guard += 1) {
    const next = { ...box };
    for (let c = box.left - 1; c <= box.right + 1; c += 1) {
      if (filled(box.top - 1, c)) next.top = box.top - 1;
      if (filled(box.bottom + 1, c)) next.bottom = box.bottom + 1;
    }
    for (let r = box.top - 1; r <= box.bottom + 1; r += 1) {
      if (filled(r, box.left - 1)) next.left = box.left - 1;
      if (filled(r, box.right + 1)) next.right = box.right + 1;
    }
    if (next.top === box.top && next.bottom === box.bottom && next.left === box.left && next.right === box.right) break;
    box = next;
  }
  if (box.top === box.bottom && box.left === box.right && !filled(row, col)) return null;
  return box;
};

/** 데이터 범위 옆 빈 자리 (차트를 놓을 칸) */
export const placeBeside = (sheet, range) => {
  const used = sheet.usedRange();
  const col = Math.max(range.right, used ? Math.min(used.right, range.right + 30) : range.right) + 2;
  return { row: range.top, col: Math.min(col, 16000) };
};

const pickChartType = (value) => {
  const type = String(value || "column").toLowerCase();
  const alias = { col: "column", columns: "column", 막대: "column", 세로막대: "column", 가로막대: "bar", 꺾은선: "line", 선: "line", 원형: "pie", 파이: "pie", 도넛: "doughnut", 영역: "area", 분산형: "scatter", 방사형: "radar" }[type.replace(/\s+/g, "")];
  const result = alias || type;
  if (!CHART_TYPES[result]) throw new OpError(`차트 종류(type)는 ${Object.entries(CHART_TYPES).map(([key, label]) => `${key}(${label})`).join(", ")} 가운데 하나예요.`);
  return result;
};

/**
 * 차트를 만든다.
 * @param {{ range: {top,left,bottom,right}, type?, grouping?, title?, legend?, labels?, by?, xTitle?, yTitle?, cell?: {row,col}, width?, height?, name? }} options
 */
export const addChart = (wb, sheet, options) => {
  const type = pickChartType(options.type);
  const dataSheet = options.dataSheet || sheet;
  const { series } = seriesFromRange(wb, dataSheet, options.range, { by: options.by || "auto", type });
  const pieLike = type === "pie" || type === "doughnut";
  const single = pieLike || series.length === 1;
  const firstName = series[0].name.ref ? readValues(wb, series[0].name.ref)[0]?.value : series[0].name.text;
  const spec = {
    type,
    grouping: CHART_GROUPINGS[options.grouping] ? options.grouping : "clustered",
    title: options.title !== undefined && options.title !== null ? String(options.title).slice(0, 255) : single && firstName != null ? String(firstName) : "",
    legend: options.legend ? (options.legend === "none" || LEGEND_POS[options.legend] ? options.legend : "bottom") : single && !pieLike ? "none" : pieLike ? "right" : "bottom",
    labels: !!options.labels,
    xTitle: String(options.xTitle || "").slice(0, 255),
    yTitle: String(options.yTitle || "").slice(0, 255),
    series,
  };
  const chartPath = newPartPath(wb, (n) => `xl/charts/chart${n}.xml`);
  wb.rememberPart(chartPath);
  wb.pkg.setXml(chartPath, buildChartXml(wb, spec));
  wb.touchPart("[Content_Types].xml");
  wb.pkg.setContentType(chartPath, CT_CHART);
  const drawing = drawingForEdit(wb, sheet);
  wb.touchPart(relsPathOf(drawing.path));
  const rId = wb.pkg.addRel(drawing.path, REL_CHART, chartPath);
  const cell = options.cell || placeBeside(sheet, options.range);
  const size = { width: pickSize(options.width, 480, "width"), height: pickSize(options.height, 288, "height") };
  const name = String(options.name || "").trim().slice(0, 100) || uniqueName(usedNames(wb, sheet), "차트");
  const id = nextShapeId(drawing.root);
  appendAnchor(
    drawing.root,
    { col: cell.col, colOff: 0, row: cell.row, rowOff: 0 },
    size,
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${escapeAttr(name)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" r:id="${rId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
  );
  return { name, spec, cell, size, id: objectId(drawing.path, anchorNodes(drawing.root).length - 1) };
};

/**
 * 차트를 고친다: 바꿀 것만 준다. 데이터 범위를 주면 계열을 새로 잡는다.
 * 차트 파트를 이 앱의 모양으로 다시 쓰므로, 엑셀에서 꾸민 색·글꼴 같은 세부 모양은 기본으로 돌아간다.
 */
export const updateChart = (wb, sheet, ref, change) => {
  const item = typeof ref === "object" && ref?.node ? ref : findObject(wb, sheet, ref);
  if (item.kind !== "chart") throw new OpError(`'${item.name}'은(는) 차트가 아니에요.`);
  const before = chartSpecOf(wb, item.chartPath);
  if (!before) throw new OpError(`'${item.name}' 차트는 이 앱이 고칠 수 없는 종류예요.`);
  const spec = { ...before };
  if (change.type !== undefined) spec.type = pickChartType(change.type);
  if (change.grouping !== undefined) spec.grouping = CHART_GROUPINGS[change.grouping] ? change.grouping : "clustered";
  if (change.title !== undefined) spec.title = change.title === null ? "" : String(change.title).slice(0, 255);
  if (change.legend !== undefined) spec.legend = change.legend === "none" || LEGEND_POS[change.legend] ? change.legend : "bottom";
  if (change.labels !== undefined) spec.labels = !!change.labels;
  if (change.xTitle !== undefined) spec.xTitle = String(change.xTitle || "").slice(0, 255);
  if (change.yTitle !== undefined) spec.yTitle = String(change.yTitle || "").slice(0, 255);
  if (change.range) spec.series = seriesFromRange(wb, change.dataSheet || sheet, change.range, { by: change.by || "auto", type: spec.type }).series;
  else if (change.by && change.by !== "auto") {
    const block = chartDataRange(before);
    if (block) spec.series = seriesFromRange(wb, wb.sheet(block.sheet) || sheet, block.range, { by: change.by, type: spec.type }).series;
  }
  if (!spec.series.length) throw new OpError("차트에 그릴 계열이 없어요. 데이터 범위를 주세요.");
  const tree = wb.touchPart(item.chartPath);
  const next = buildChartXml(wb, spec);
  tree.prolog = next.prolog;
  tree.root = next.root;
  tree.epilog = next.epilog;
  // 엑셀이 덧붙인 차트 스타일·색 파일은 새 모양과 맞지 않으니 관계만 남겨 둔다 (지우면 엑셀이 고쳐 연다)
  return { name: item.name, spec };
};

/** AI에게 보일 개체 목록 글 */
export const describeObjects = (wb, sheet) => {
  const list = sheetObjects(wb, sheet);
  if (!list.length) return `'${sheet.name}' 시트에는 그림·차트가 없어요.`;
  const lines = [`'${sheet.name}' 시트의 개체 ${list.length}개 (자리는 왼쪽 위 칸, 크기는 px, 번호가 클수록 위에 그려져요):`];
  list.forEach((item, index) => {
    const rect = anchorRect(sheet, item);
    const corner = item.anchor === "absolute" ? cellPointAt(sheet, rect.x, rect.y) : item.from;
    let detail = "";
    if (item.kind === "chart") {
      const spec = chartSpecOf(wb, item.chartPath);
      if (spec) {
        const block = chartDataRange(spec);
        detail = ` — ${CHART_TYPES[spec.type]}${spec.grouping !== "clustered" && ["column", "bar", "line", "area"].includes(spec.type) ? `(${CHART_GROUPINGS[spec.grouping]})` : ""} 차트, 계열 ${spec.series.length}개${block ? `, 데이터 ${block.text}` : ""}${spec.title ? `, 제목 '${spec.title}'` : ""}`;
      }
    } else if (item.kind === "picture" && item.description) detail = ` — 설명 '${item.description}'`;
    lines.push(`${index + 1}. ${KIND_LABEL[item.kind]} '${item.name}' ${toA1(corner.row, corner.col)}, ${Math.round(rect.width)}×${Math.round(rect.height)}${detail}`);
  });
  return lines.join("\n");
};

export { colToName };
