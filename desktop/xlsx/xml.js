// XLSX 안의 XML을 읽고 쓴다. 고치지 않은 곳은 읽은 그대로 다시 쓰도록 모든 것을 남긴다
// (선언, 주석, 공백 글, 속성 순서). 화면(브라우저)과 메인·MCP(Node)에서 같은 코드를 쓴다.
//
// 나무 모양: 요소는 { name, attrs, children }, 글은 그냥 문자열, 그 밖(주석·CDATA·처리 지시)은 { raw }.
// attrs는 보통 객체다 (넣은 순서가 곧 쓰는 순서).

const ENTITIES = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

export const decodeXmlText = (text) =>
  text.indexOf("&") < 0
    ? text
    : text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (whole, name) => {
        if (name[0] === "#") {
          const code = name[1] === "x" || name[1] === "X" ? parseInt(name.slice(2), 16) : parseInt(name.slice(1), 10);
          return Number.isFinite(code) ? String.fromCodePoint(code) : whole;
        }
        return ENTITIES[name] ?? whole;
      });

export const escapeText = (text) => String(text).replace(/[&<>]/g, (ch) => (ch === "&" ? "&amp;" : ch === "<" ? "&lt;" : "&gt;"));
export const escapeAttr = (text) =>
  String(text).replace(/[&<>"\n\r\t]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "\n": "&#10;", "\r": "&#13;", "\t": "&#9;" })[ch]);

export class XmlError extends Error {}

const ATTR = /([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

/** 요소 안 글(원래 XML 그대로) → 글: 줄 끝을 LF로 맞추고 엔티티를 푼다 */
export const decodeXmlContent = (raw) => decodeXmlText(raw.includes("\r") ? raw.replace(/\r\n?/g, "\n") : raw);

/**
 * 시트 글(ST_Xstring)의 _xHHHH_ 표기: 엑셀은 XML에 쓸 수 없는 제어 문자(와 CR)를 _x000D_ 처럼 적는다.
 * 읽을 때 글자로 풀고, 쓸 때 다시 적는다 (원래 글에 있던 "_x0041_" 같은 글자는 _x005F_ 를 붙여 지킨다).
 */
export const decodeXString = (text) => (text.includes("_x") ? text.replace(/_x([0-9A-Fa-f]{4})_/g, (_all, hex) => String.fromCharCode(parseInt(hex, 16))) : text);
const XSTRING_UNSAFE = /[\x00-\x08\x0B\x0C\x0E-\x1F\r￾￿]/g;
export const encodeXString = (text) => {
  const source = String(text);
  if (!/_x[0-9A-Fa-f]{4}_/.test(source) && !new RegExp(XSTRING_UNSAFE.source).test(source)) return source;
  return source.replace(/_(x[0-9A-Fa-f]{4}_)/g, "_x005F_$1").replace(XSTRING_UNSAFE, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`);
};

/** 태그 안 글(이름 뒤)의 속성들 → 객체 */
export const parseAttrs = (text) => {
  const attrs = {};
  const pattern = new RegExp(ATTR.source, "g");
  let match;
  while ((match = pattern.exec(text))) attrs[match[1]] = decodeXmlText(match[3] ?? match[4] ?? "");
  return attrs;
};

/**
 * XML 글 → { prolog: 루트 앞의 것들(선언 등, 글 그대로), root, epilog }
 * @param {string} text
 */
export const parseXml = (text) => {
  const bom = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  // XML 규칙대로 줄 끝(CRLF·CR)을 LF로 (엑셀도 이렇게 읽는다. 글자 그대로의 CR은 &#13; 이나 _x000D_ 로 적는다)
  const source = bom.includes("\r") ? bom.replace(/\r\n?/g, "\n") : bom;
  const stack = [];
  const prolog = [];
  const epilog = [];
  let root = null;
  let index = 0;
  const length = source.length;

  const append = (node) => {
    if (stack.length) stack[stack.length - 1].children.push(node);
    else if (!root) {
      if (typeof node === "string") {
        if (node.trim()) throw new XmlError("루트 앞에 글이 있어요.");
        prolog.push(node);
      } else prolog.push(node.raw ?? node);
    } else epilog.push(typeof node === "string" ? node : node.raw);
  };

  while (index < length) {
    const lt = source.indexOf("<", index);
    if (lt < 0) {
      append(decodeXmlText(source.slice(index)));
      break;
    }
    if (lt > index) append(decodeXmlText(source.slice(index, lt)));
    const next = source[lt + 1];
    if (next === "?") {
      const end = source.indexOf("?>", lt + 2);
      if (end < 0) throw new XmlError("처리 지시가 닫히지 않았어요.");
      append({ raw: source.slice(lt, end + 2) });
      index = end + 2;
      continue;
    }
    if (next === "!") {
      if (source.startsWith("<!--", lt)) {
        const end = source.indexOf("-->", lt + 4);
        if (end < 0) throw new XmlError("주석이 닫히지 않았어요.");
        append({ raw: source.slice(lt, end + 3) });
        index = end + 3;
      } else if (source.startsWith("<![CDATA[", lt)) {
        const end = source.indexOf("]]>", lt + 9);
        if (end < 0) throw new XmlError("CDATA가 닫히지 않았어요.");
        append(source.slice(lt + 9, end));
        index = end + 3;
      } else {
        const end = source.indexOf(">", lt + 2);
        if (end < 0) throw new XmlError("선언이 닫히지 않았어요.");
        append({ raw: source.slice(lt, end + 1) });
        index = end + 1;
      }
      continue;
    }
    if (next === "/") {
      const end = source.indexOf(">", lt + 2);
      if (end < 0) throw new XmlError("닫는 태그가 끝나지 않았어요.");
      const name = source.slice(lt + 2, end).trim();
      const open = stack.pop();
      if (!open || open.name !== name) throw new XmlError(`태그 짝이 맞지 않아요: </${name}>`);
      if (!stack.length) root = open;
      index = end + 1;
      continue;
    }
    // 여는 태그: 속성 값 안의 '>'를 건너뛰며 끝을 찾는다
    let cursor = lt + 1;
    let quote = null;
    while (cursor < length) {
      const ch = source[cursor];
      if (quote) {
        if (ch === quote) quote = null;
      } else if (ch === '"' || ch === "'") quote = ch;
      else if (ch === ">") break;
      cursor += 1;
    }
    if (cursor >= length) throw new XmlError("태그가 끝나지 않았어요.");
    const selfClosing = source[cursor - 1] === "/";
    const inner = source.slice(lt + 1, selfClosing ? cursor - 1 : cursor);
    const space = inner.search(/[\s]/);
    const name = space < 0 ? inner : inner.slice(0, space);
    const attrs = {};
    if (space >= 0) {
      ATTR.lastIndex = 0;
      const rest = inner.slice(space);
      let match;
      while ((match = ATTR.exec(rest))) attrs[match[1]] = decodeXmlText(match[3] ?? match[4] ?? "");
    }
    const element = { name, attrs, children: [] };
    if (!stack.length && root) throw new XmlError("루트가 둘이에요.");
    if (stack.length) stack[stack.length - 1].children.push(element);
    if (selfClosing) {
      if (!stack.length) root = element;
    } else stack.push(element);
    index = cursor + 1;
  }
  if (stack.length) throw new XmlError(`<${stack[stack.length - 1].name}>이(가) 닫히지 않았어요.`);
  if (!root) throw new XmlError("XML이 비었어요.");
  return { prolog, root, epilog };
};

/** 요소 하나(또는 글)를 XML 글로 */
export const serializeNode = (node) => {
  const out = [];
  const visit = (item) => {
    if (typeof item === "string") {
      out.push(escapeText(item));
      return;
    }
    if (item.raw !== undefined) {
      out.push(item.raw);
      return;
    }
    out.push("<", item.name);
    for (const key in item.attrs) out.push(" ", key, '="', escapeAttr(item.attrs[key]), '"');
    if (!item.children.length) {
      out.push("/>");
      return;
    }
    out.push(">");
    for (const child of item.children) visit(child);
    out.push("</", item.name, ">");
  };
  visit(node);
  return out.join("");
};

/** parseXml 결과 → XML 글 */
export const serializeXml = ({ prolog = [], root, epilog = [] }) =>
  prolog.map((item) => (typeof item === "string" ? item : item.raw ?? "")).join("") + serializeNode(root) + epilog.join("");

// ── 나무 다루기 ────────────────────────────────────────────────────────

export const el = (name, attrs = {}, children = []) => ({ name, attrs, children });
export const isEl = (node, name) => !!node && typeof node === "object" && node.name !== undefined && (name === undefined || node.name === name);
export const elements = (node, name) => (node?.children || []).filter((child) => isEl(child, name));
export const child = (node, name) => (node?.children || []).find((item) => isEl(item, name)) || null;
/** 경로로 찾기: path("hp:pagePr/hp:margin") */
export const childPath = (node, path) => path.split("/").reduce((current, name) => (current ? child(current, name) : null), node);

/** 아래쪽 모든 요소를 차례로 (자기 자신 포함). visit이 false를 돌려주면 그 아래로 들어가지 않는다 */
export const walk = (node, visit) => {
  if (!isEl(node)) return;
  if (visit(node) === false) return;
  for (const item of node.children) walk(item, visit);
};

export const findAll = (node, name) => {
  const found = [];
  walk(node, (item) => {
    if (item.name === name) found.push(item);
  });
  return found;
};

export const findFirst = (node, name) => {
  let found = null;
  walk(node, (item) => {
    if (found) return false;
    if (item.name === name) {
      found = item;
      return false;
    }
    return true;
  });
  return found;
};

/** 깊은 복사 */
export const cloneNode = (node) =>
  typeof node === "string" ? node : node.raw !== undefined ? { raw: node.raw } : { name: node.name, attrs: { ...node.attrs }, children: node.children.map(cloneNode) };

/** 이름 앞의 접두사를 뺀 이름 (hp:t → t) */
export const localName = (name) => name.slice(name.indexOf(":") + 1);
