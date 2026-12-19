// XLSX 묶음(zip) 안의 파일과 그 관계를 다룬다. 통합 문서·시트 모양은 workbook.js가 맡는다.
//
// XLSX는 Office Open XML(ECMA-376, ISO/IEC 29500) 형식이다: [Content_Types].xml(파일 종류), _rels/.rels(시작 파일),
// xl/workbook.xml(시트 목록), xl/_rels/workbook.xml.rels(관계), xl/worksheets/sheetN.xml(시트), xl/sharedStrings.xml(글),
// xl/styles.xml(모양). 고치지 않은 파일은 읽은 바이트 그대로 다시 넣는다.
import { unzipSync, zipSync } from "fflate";
import { parseXml, serializeXml, localName } from "./xml.js";

export class XlsxError extends Error {
  constructor(message, code = "XLSX") {
    super(message);
    this.code = code;
  }
}

const utf8 = new TextDecoder("utf-8");
const encoder = new TextEncoder();
export const readText = (bytes) => utf8.decode(bytes);
export const encodeText = (text) => encoder.encode(text);

export const REL = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  worksheet: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
  sharedStrings: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
  styles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
};
export const CONTENT_TYPE = {
  worksheet: "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
  sharedStrings: "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
  styles: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
};

/**
 * zip이 아닌 "시트 파일"이 무엇인지 알려 주는 글 (모르면 null). 실제 파일에서 본 것: 이름만 .xlsx·.xls인 한셀 파일,
 * 웹 페이지(HTML)·XML 스프레드시트 2003으로 저장된 .xls
 */
export const notZipReason = (bytes) => {
  const head = Array.from(bytes.subarray(0, 512), (b) => String.fromCharCode(b)).join("");
  if (head.startsWith("H\0C\0e\0l\0l\0")) return "한컴오피스 한셀 파일이에요 (확장자만 엑셀). 한셀에서 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 바꾼 뒤 열어 주세요.";
  if (/^(\xef\xbb\xbf)?\s*<(\?xml|!doctype html|html|table)/i.test(head)) return "웹 페이지(HTML)나 XML 스프레드시트로 저장된 표예요 (확장자만 엑셀). 엑셀에서 열어 .xlsx로 저장한 뒤 열어 주세요.";
  return null;
};

/** 관계 종류 끝 이름 (strict 형식은 주소 앞부분이 달라 끝만 본다) */
export const relKind = (type) => String(type || "").split("/").pop();

// ── 이름공간 접두사와 상관없이 요소 찾기 ──────────────────────────────

/** 접두사를 뺀 이름이 같은 자식들 (x:row와 row를 같게 본다) */
export const kids = (node, name) => (node?.children || []).filter((item) => typeof item === "object" && item.name !== undefined && localName(item.name) === name);
export const kid = (node, name) => (node?.children || []).find((item) => typeof item === "object" && item.name !== undefined && localName(item.name) === name) || null;
/** 요소 안의 글 (자식 글을 모두 이어서) */
export const textOf = (node) => {
  if (!node) return "";
  if (typeof node === "string") return node;
  return (node.children || []).map((item) => (typeof item === "string" ? item : item.raw !== undefined ? "" : textOf(item))).join("");
};
/** 루트와 같은 접두사로 새 요소 이름 */
export const prefixed = (root, name) => {
  const colon = root.name.indexOf(":");
  return colon < 0 ? name : `${root.name.slice(0, colon)}:${name}`;
};

/**
 * 순서가 정해진 자식 목록(스키마의 sequence)에 맞춰 요소를 넣는다. 이미 같은 이름이 있으면 바꾼다.
 * @param {object} parent
 * @param {object} element
 * @param {string[]} order 접두사 뺀 이름 차례
 */
export const putInOrder = (parent, element, order) => {
  const name = localName(element.name);
  const existing = parent.children.findIndex((item) => typeof item === "object" && item.name !== undefined && localName(item.name) === name);
  if (existing >= 0) {
    parent.children[existing] = element;
    return element;
  }
  const rank = order.indexOf(name);
  let index = parent.children.length;
  for (let i = 0; i < parent.children.length; i += 1) {
    const item = parent.children[i];
    if (typeof item !== "object" || item.name === undefined) continue;
    const other = order.indexOf(localName(item.name));
    if (other > rank) {
      index = i;
      break;
    }
  }
  parent.children.splice(index, 0, element);
  return element;
};

export const removeKids = (parent, name) => {
  parent.children = parent.children.filter((item) => !(typeof item === "object" && item.name !== undefined && localName(item.name) === name));
};

// ── 경로 ──────────────────────────────────────────────────────────────

const normalizePath = (value) => {
  const out = [];
  for (const part of value.split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") out.pop();
    else out.push(part);
  }
  return out.join("/");
};
const dirOf = (partPath) => (partPath.includes("/") ? partPath.slice(0, partPath.lastIndexOf("/")) : "");
export const relsPathOf = (partPath) => `${dirOf(partPath) ? `${dirOf(partPath)}/` : ""}_rels/${partPath.split("/").pop()}.rels`;
/** 관계 대상 → zip 안 경로 */
export const resolveTarget = (sourcePath, target) => (target.startsWith("/") ? normalizePath(target) : normalizePath(`${dirOf(sourcePath)}/${target}`));
/** zip 안 경로 → sourcePath 기준 상대 대상 */
export const relativeTarget = (sourcePath, partPath) => {
  const from = dirOf(sourcePath).split("/").filter(Boolean);
  const to = partPath.split("/");
  let same = 0;
  while (same < from.length && same < to.length - 1 && from[same] === to[same]) same += 1;
  return [...from.slice(same).map(() => ".."), ...to.slice(same)].join("/");
};

/**
 * zip 묶음. 파일은 바이트로 들고 있다가, 고칠 XML만 parse()로 나무로 바꿔 쓴다.
 * 나무로 바꾼 파일은 저장할 때 다시 글로 쓴다 (고치지 않았으면 바이트 그대로).
 */
/** 풀었을 때 크기의 합 한도 */
export const MAX_UNZIPPED_BYTES = 1024 * 1024 * 1024;

export class Package {
  constructor(files = new Map()) {
    /** 경로 → 바이트 (읽은 순서) */
    this.files = files;
    /** 경로 → { xml, dirty } */
    this.trees = new Map();
  }

  static load(bytes, { maxUnzippedBytes = MAX_UNZIPPED_BYTES } = {}) {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (data[0] === 0xd0 && data[1] === 0xcf && data[2] === 0x11 && data[3] === 0xe0) {
      throw new XlsxError("암호가 걸린 파일이거나 옛 엑셀 형식(.xls)이에요. 엑셀에서 암호를 풀거나 .xlsx로 저장한 뒤 열어 주세요.", "OLD_XLS");
    }
    let entries;
    let tooBig = false;
    try {
      // 작게 압축된 파일이 수 GB로 풀리는 zip 폭탄을 풀기 전에 막는다 (압축 크기 제한은 따로 있다)
      let total = 0;
      entries = unzipSync(data, {
        filter: (file) => {
          total += file.originalSize;
          if (total > maxUnzippedBytes) {
            tooBig = true;
            throw new Error("too big");
          }
          return true;
        },
      });
    } catch {
      if (tooBig) throw new XlsxError("파일이 너무 커요. 풀면 1GB가 넘어서 열 수 없어요.", "TOO_BIG");
      throw new XlsxError(notZipReason(data) || "xlsx 파일이 아니에요 (zip으로 열리지 않아요).", "NOT_XLSX");
    }
    const files = new Map();
    for (const [name, value] of Object.entries(entries)) if (!name.endsWith("/")) files.set(name, value);
    return new Package(files);
  }

  has(path) {
    return this.files.has(path) || this.trees.has(path);
  }

  /** XML 파일을 나무로 (한 번만 읽는다) */
  xml(path) {
    const known = this.trees.get(path);
    if (known) return known.xml;
    const bytes = this.files.get(path);
    if (!bytes) return null;
    const xml = parseXml(readText(bytes));
    this.trees.set(path, { xml, dirty: false });
    return xml;
  }

  /** 나무를 고쳤다고 표시한다 (저장할 때 다시 쓴다) */
  touch(path) {
    const known = this.trees.get(path);
    if (known) known.dirty = true;
  }

  setXml(path, xml) {
    this.trees.set(path, { xml, dirty: true });
    if (!this.files.has(path)) this.files.set(path, new Uint8Array(0));
  }

  setBytes(path, bytes) {
    this.trees.delete(path);
    this.files.set(path, bytes);
  }

  remove(path) {
    this.trees.delete(path);
    this.files.delete(path);
  }

  /** 관계 목록: [{ id, type, target, mode, path }] (path는 zip 안 경로, 바깥 주소면 null) */
  rels(partPath) {
    const xml = this.xml(relsPathOf(partPath));
    if (!xml) return [];
    return kids(xml.root, "Relationship").map((item) => ({
      id: item.attrs.Id,
      type: item.attrs.Type,
      target: item.attrs.Target,
      mode: item.attrs.TargetMode || null,
      path: item.attrs.TargetMode === "External" ? null : resolveTarget(partPath, item.attrs.Target || ""),
    }));
  }

  /** 관계를 더하고 id를 돌려준다 */
  addRel(partPath, type, targetPath) {
    const relsPath = relsPathOf(partPath);
    let xml = this.xml(relsPath);
    if (!xml) {
      xml = parseXml('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
      this.setXml(relsPath, xml);
    }
    const taken = new Set(kids(xml.root, "Relationship").map((item) => item.attrs.Id));
    let number = taken.size + 1;
    while (taken.has(`rId${number}`)) number += 1;
    const id = `rId${number}`;
    xml.root.children.push({ name: prefixed(xml.root, "Relationship"), attrs: { Id: id, Type: type, Target: relativeTarget(partPath, targetPath) }, children: [] });
    this.touch(relsPath);
    return id;
  }

  removeRel(partPath, id) {
    const relsPath = relsPathOf(partPath);
    const xml = this.xml(relsPath);
    if (!xml) return;
    xml.root.children = xml.root.children.filter((item) => !(typeof item === "object" && item.attrs?.Id === id && localName(item.name || "") === "Relationship"));
    this.touch(relsPath);
  }

  /** [Content_Types].xml에 파일 종류를 적는다 */
  setContentType(partPath, contentType) {
    const xml = this.xml("[Content_Types].xml");
    if (!xml) return;
    const partName = `/${partPath}`;
    const found = kids(xml.root, "Override").find((item) => item.attrs.PartName?.toLowerCase() === partName.toLowerCase());
    if (found) found.attrs.ContentType = contentType;
    else xml.root.children.push({ name: prefixed(xml.root, "Override"), attrs: { PartName: partName, ContentType: contentType }, children: [] });
    this.touch("[Content_Types].xml");
  }

  removeContentType(partPath) {
    const xml = this.xml("[Content_Types].xml");
    if (!xml) return;
    const partName = `/${partPath}`.toLowerCase();
    xml.root.children = xml.root.children.filter((item) => !(typeof item === "object" && item.attrs?.PartName?.toLowerCase() === partName));
    this.touch("[Content_Types].xml");
  }

  contentType(partPath) {
    const xml = this.xml("[Content_Types].xml");
    if (!xml) return null;
    const partName = `/${partPath}`.toLowerCase();
    const override = kids(xml.root, "Override").find((item) => item.attrs.PartName?.toLowerCase() === partName);
    if (override) return override.attrs.ContentType;
    const ext = partPath.split(".").pop().toLowerCase();
    return kids(xml.root, "Default").find((item) => item.attrs.Extension?.toLowerCase() === ext)?.attrs.ContentType || null;
  }

  /**
   * 저장할 바이트. extra: 경로 → 바이트 (시트처럼 따로 만든 것). 나무로 바꾼 파일 중 고친 것만 다시 쓴다.
   * [Content_Types].xml을 맨 앞에 둔다.
   */
  toBytes(extra = new Map()) {
    const written = new Map(this.files);
    for (const [path, { xml, dirty }] of this.trees) if (dirty) written.set(path, encodeText(serializeXml(xml)));
    for (const [path, bytes] of extra) written.set(path, bytes);
    const entries = {};
    const first = "[Content_Types].xml";
    if (written.has(first)) entries[first] = [written.get(first), { level: 6 }];
    for (const [name, data] of written) {
      if (name === first) continue;
      entries[name] = [data, { level: /\.(png|jpe?g|gif|zip|bin)$/i.test(name) ? 0 : 6 }];
    }
    return zipSync(entries, { mtime: new Date() });
  }
}
