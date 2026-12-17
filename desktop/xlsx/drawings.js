// 시트에 얹힌 그림(도장·로고 등)을 읽는다: 시트 → drawing 관계 → xl/drawings/drawingN.xml의 고정점(anchor)과 그림(pic) → xl/media 바이트.
// 화면은 읽기만 한다 (그림을 옮기거나 지우는 편집은 없다). 저장은 파일을 고치지 않았으면 바이트 그대로 나가고,
// 행·열을 넣고 지우면 structure.js가 고정점 자리를 옮긴다.
//
// 자리 단위는 EMU(914400 = 1인치, 화면 1px = 9525)다. 고정점은 셋:
//   twoCellAnchor  from(칸 + 오프셋) ~ to(칸 + 오프셋)
//   oneCellAnchor  from(칸 + 오프셋) + ext(너비·높이)
//   absoluteAnchor pos(시트 왼쪽 위에서) + ext
import { kid, relKind } from "./parts.js";
import { localName } from "./xml.js";

export const EMU_PER_PX = 9525;

const IMAGE_TYPES = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", jpe: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml" };
/** 브라우저가 그릴 수 있는 그림의 종류 (EMF·WMF 같은 것은 null) */
export const imageMime = (path) => IMAGE_TYPES[String(path).split(".").pop().toLowerCase()] || null;

const num = (value, fallback = 0) => {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
};
const text = (node) => (node?.children || []).filter((item) => typeof item === "string").join("");
/** 접두사와 상관없이 속성 값 (r:embed, a:embed …) */
const attr = (node, name) => {
  for (const [key, value] of Object.entries(node?.attrs || {})) if (localName(key) === name) return value;
  return undefined;
};

const cellPoint = (node) => (node ? { col: num(text(kid(node, "col"))), colOff: num(text(kid(node, "colOff"))), row: num(text(kid(node, "row"))), rowOff: num(text(kid(node, "rowOff"))) } : null);

/** mc:AlternateContent는 Choice(새 형식)를 모를 수 있으니 Fallback을 먼저 본다 */
const contentOf = (node) => {
  const out = [];
  for (const item of node?.children || []) {
    if (typeof item !== "object" || item.name === undefined) continue;
    if (localName(item.name) === "AlternateContent") {
      const branch = kid(item, "Fallback") || kid(item, "Choice");
      out.push(...contentOf(branch));
    } else out.push(item);
  }
  return out;
};

const xfrmOf = (node) => {
  const xfrm = kid(kid(node, "spPr"), "xfrm") || kid(kid(node, "grpSpPr"), "xfrm");
  if (!xfrm) return null;
  const off = kid(xfrm, "off");
  const ext = kid(xfrm, "ext");
  const chOff = kid(xfrm, "chOff");
  const chExt = kid(xfrm, "chExt");
  return {
    x: num(off?.attrs.x),
    y: num(off?.attrs.y),
    cx: num(ext?.attrs.cx),
    cy: num(ext?.attrs.cy),
    chX: num(chOff?.attrs.x),
    chY: num(chOff?.attrs.y),
    chCx: num(chExt?.attrs.cx),
    chCy: num(chExt?.attrs.cy),
    rot: num(xfrm.attrs.rot) / 60000,
    flipH: xfrm.attrs.flipH === "1" || xfrm.attrs.flipH === "true",
    flipV: xfrm.attrs.flipV === "1" || xfrm.attrs.flipV === "true",
  };
};

/** pic 요소 → 그림 정보 (그릴 수 없으면 null) */
const pictureOf = (pic, rels) => {
  const cNvPr = kid(kid(pic, "nvPicPr"), "cNvPr");
  if (cNvPr?.attrs.hidden === "1" || cNvPr?.attrs.hidden === "true") return null;
  const blipFill = kid(pic, "blipFill");
  const blip = kid(blipFill, "blip");
  const id = attr(blip, "embed");
  const rel = id ? rels.find((item) => item.id === id) : null;
  if (!rel?.path || relKind(rel.type) !== "image") return null;
  const mime = imageMime(rel.path);
  if (!mime) return null;
  const src = kid(blipFill, "srcRect");
  const crop = src ? { l: num(src.attrs.l) / 100000, t: num(src.attrs.t) / 100000, r: num(src.attrs.r) / 100000, b: num(src.attrs.b) / 100000 } : null;
  const xfrm = xfrmOf(pic);
  return {
    name: cNvPr?.attrs.descr || cNvPr?.attrs.name || "",
    path: rel.path,
    mime,
    crop: crop && (crop.l || crop.t || crop.r || crop.b) ? crop : null,
    rot: xfrm?.rot || 0,
    flipH: !!xfrm?.flipH,
    flipV: !!xfrm?.flipV,
    xfrm,
  };
};

/** 묶음(grpSp) 안의 그림: 고정점 상자 안에서 차지하는 비율(0~1)과 함께 */
const groupPictures = (group, rels, box = { x0: 0, y0: 0, x1: 1, y1: 1 }) => {
  const xfrm = xfrmOf(group);
  const out = [];
  const spanX = xfrm?.chCx || xfrm?.cx || 0;
  const spanY = xfrm?.chCy || xfrm?.cy || 0;
  for (const item of contentOf(group)) {
    const name = localName(item.name);
    if (name !== "pic" && name !== "grpSp") continue;
    const own = xfrmOf(item);
    // 자리를 모르면 묶음 전체에 맞춘다
    const part =
      own && spanX && spanY
        ? {
            x0: box.x0 + ((own.x - (xfrm.chX || 0)) / spanX) * (box.x1 - box.x0),
            y0: box.y0 + ((own.y - (xfrm.chY || 0)) / spanY) * (box.y1 - box.y0),
            x1: box.x0 + ((own.x - (xfrm.chX || 0) + own.cx) / spanX) * (box.x1 - box.x0),
            y1: box.y0 + ((own.y - (xfrm.chY || 0) + own.cy) / spanY) * (box.y1 - box.y0),
          }
        : box;
    if (name === "grpSp") out.push(...groupPictures(item, rels, part));
    else {
      const picture = pictureOf(item, rels);
      if (picture) out.push({ ...picture, part });
    }
  }
  return out;
};

/**
 * 시트의 그림 목록.
 * @returns {{ anchor: "two"|"one"|"absolute", from: object|null, to: object|null, pos: {x:number,y:number}|null, ext: {cx:number,cy:number}|null,
 *   part: {x0,y0,x1,y1}|null, name: string, path: string, mime: string, crop: object|null, rot: number, flipH: boolean, flipV: boolean }[]}
 */
export const sheetPictures = (wb, sheet) => {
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
      };
      if (anchor.anchor === "two" && (!anchor.from || !anchor.to)) continue;
      if (anchor.anchor === "one" && (!anchor.from || !anchor.ext)) continue;
      if (anchor.anchor === "absolute" && (!anchor.pos || !anchor.ext)) continue;
      for (const item of contentOf(anchorNode)) {
        const name = localName(item.name);
        if (name === "pic") {
          const picture = pictureOf(item, rels);
          if (picture) out.push({ ...anchor, ...picture, part: null });
        } else if (name === "grpSp") {
          for (const picture of groupPictures(item, rels)) out.push({ ...anchor, ...picture });
        }
      }
    }
  }
  return out.map(({ xfrm: _xfrm, ...picture }) => picture);
};
