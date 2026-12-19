// CSV 열고 쓰기. 한국 엑셀이 만든 CSV는 CP949(EUC-KR)인 경우가 많아 글자 인코딩을 먼저 알아낸다.
//
// 읽을 때는 데이터를 망가뜨리지 않는 쪽을 고른다: 앞자리 0(00123, 010-…), 16자리 넘는 숫자(카드·주민번호), 지수 표기, 날짜처럼 보이는 글은
// 숫자·날짜로 바꾸지 않고 글자로 둔다. 쓸 때는 글자 값이 = + - @로 시작하면 앞에 '를 붙여 다른 프로그램에서 수식으로 실행되지 않게 한다.

import { cp949Code, decodeCp949 } from "./cp949.js";

const BOM_UTF8 = [0xef, 0xbb, 0xbf];

/**
 * CSV 바이트 → { text, encoding }. BOM을 보고, 없으면 UTF-8로 엄격히 읽어 보고 안 되면 EUC-KR(CP949)로 읽는다.
 * @param {Uint8Array} bytes
 */
export const decodeCsvBytes = (bytes) => {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (data[0] === BOM_UTF8[0] && data[1] === BOM_UTF8[1] && data[2] === BOM_UTF8[2]) {
    return { text: new TextDecoder("utf-8").decode(data.subarray(3)), encoding: "utf-8-bom" };
  }
  if (data[0] === 0xff && data[1] === 0xfe) return { text: new TextDecoder("utf-16le").decode(data.subarray(2)), encoding: "utf-16le" };
  // UTF-16 BE는 읽기만 하고, 저장은 UTF-8 BOM으로 쓴다 (CP949로 잘못 읽어 깨진 채 저장되는 것을 막는다)
  if (data[0] === 0xfe && data[1] === 0xff) return { text: new TextDecoder("utf-16be").decode(data.subarray(2)), encoding: "utf-16be" };
  try {
    return { text: new TextDecoder("utf-8", { fatal: true }).decode(data), encoding: "utf-8" };
  } catch {
    return { text: decodeCp949(data), encoding: "euc-kr" };
  }
};

const CANDIDATES = [",", "\t", ";"];

/** 줄마다 따옴표 밖 구분자 수 (앞 20줄) */
const countPerLine = (text, delimiter) => {
  const counts = [];
  let count = 0;
  let quoted = false;
  for (let i = 0; i < text.length && counts.length < 20; i += 1) {
    const ch = text[i];
    if (ch === '"') quoted = !quoted;
    else if (!quoted && ch === delimiter) count += 1;
    else if (!quoted && (ch === "\n" || ch === "\r")) {
      if (ch === "\r" && text[i + 1] === "\n") i += 1;
      counts.push(count);
      count = 0;
    }
  }
  if (count || !counts.length) counts.push(count);
  return counts;
};

/** 구분자 고르기: 줄마다 개수가 같고 많은 쪽 (쉼표·탭·세미콜론) */
export const detectDelimiter = (text) => {
  let best = ",";
  let bestScore = -1;
  const scores = new Map();
  for (const delimiter of CANDIDATES) {
    const counts = countPerLine(String(text ?? ""), delimiter);
    const total = counts.reduce((sum, n) => sum + n, 0);
    if (!total) continue;
    const consistent = counts.every((n) => n === counts[0]) && counts[0] > 0;
    const score = (consistent ? 1_000_000 : 0) + total;
    scores.set(delimiter, { score, total });
    if (score > bestScore) {
      bestScore = score;
      best = delimiter;
    }
  }
  // 쉼표와 세미콜론이 비긴 경우: 쉼표가 대부분 소수점(1,5)이면 세미콜론으로 나눈 표다 (유럽식 숫자)
  if (best === "," && scores.get(";") && scores.get(";").score === scores.get(",").score) {
    const sample = String(text ?? "").slice(0, 4000);
    const decimals = (sample.match(/\d,\d/g) || []).length;
    const commas = (sample.match(/,/g) || []).length;
    if (decimals * 2 >= commas) best = ";";
  }
  return best;
};

/**
 * CSV 글 → 칸 글의 2차원 배열 (RFC 4180: "따옴표", "" 이스케이프, 칸 안 줄바꿈, CRLF·LF·CR). 끝의 빈 줄은 버린다.
 * quoted: true면 줄마다 따옴표로 감싼 칸 번호를 row.quoted(Set)에 적는다 (저장할 때 원래 모양을 지키려고).
 */
export const parseCsv = (text, { delimiter, quoted: trackQuotes = false } = {}) => {
  const source = String(text ?? "").replace(/^﻿/, "");
  const sep = delimiter || detectDelimiter(source);
  const length = source.length;
  const rows = [];
  let row = [];
  let i = 0;
  const endRow = () => {
    rows.push(row);
    row = [];
  };
  while (i <= length) {
    if (i === length) {
      if (row.length) {
        row.push("");
        endRow();
      }
      break;
    }
    let field;
    if (source[i] === '"') {
      // 따옴표 칸: 닫는 따옴표까지 ("" 는 따옴표 하나)
      let out = "";
      let cursor = i + 1;
      for (;;) {
        const close = source.indexOf('"', cursor);
        if (close < 0) {
          out += source.slice(cursor);
          cursor = length;
          break;
        }
        out += source.slice(cursor, close);
        if (source[close + 1] === '"') {
          out += '"';
          cursor = close + 2;
          continue;
        }
        cursor = close + 1;
        break;
      }
      // 닫는 따옴표 뒤에 글이 더 있으면 (드묾) 이어 붙인다
      let end = cursor;
      while (end < length && source[end] !== sep && source[end] !== "\n" && source[end] !== "\r") end += 1;
      const canonical = end === cursor;
      field = canonical ? out : out + source.slice(cursor, end);
      if (trackQuotes && canonical) (row.quoted ||= new Set()).add(row.length);
      i = end;
    } else {
      let end = i;
      while (end < length) {
        const ch = source[end];
        if (ch === sep || ch === "\n" || ch === "\r") break;
        end += 1;
      }
      field = source.slice(i, end);
      i = end;
    }
    row.push(field);
    if (i >= length) {
      endRow();
      break;
    }
    const ch = source[i];
    if (ch === sep) {
      i += 1;
      if (i === length) {
        row.push("");
        endRow();
        break;
      }
      continue;
    }
    // 줄 끝
    i += ch === "\r" && source[i + 1] === "\n" ? 2 : 1;
    endRow();
  }
  while (rows.length && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === "") rows.pop();
  return rows;
};

const NUMBER = /^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$|^[+-]?\.\d+$/;

/**
 * 칸 글 → 값. 숫자로 바꿔도 잃는 것이 없을 때만 숫자로 한다.
 * @returns {{ value: number|string|boolean|null, kind: "number"|"text"|"bool"|"empty" }}
 */
export const csvCellValue = (text) => {
  const raw = String(text ?? "");
  const trimmed = raw.trim();
  if (!trimmed) return raw ? { value: raw, kind: "text" } : { value: null, kind: "empty" };
  if (/^(true|false)$/i.test(trimmed)) return { value: trimmed.toUpperCase() === "TRUE", kind: "bool" };
  if (NUMBER.test(trimmed)) {
    const unsigned = trimmed.replace(/^[+-]/, "");
    const digits = unsigned.replace(/[,.]/g, "");
    // 앞자리 0(우편번호·코드), 16자리 이상(정밀도를 잃는다)은 글자로 둔다
    const leadingZero = /^0\d/.test(unsigned.replace(/,/g, ""));
    if (!leadingZero && digits.replace(/^0+/, "").length < 16) {
      const value = Number(trimmed.replace(/,/g, ""));
      if (Number.isFinite(value)) return { value: Object.is(value, -0) ? 0 : value, kind: "number" };
    }
  }
  return { value: raw, kind: "text" };
};

const numberText = (value) => (Number.isFinite(value) ? String(Number(value.toPrecision(15))) : "");

/** 수식으로 읽힐 수 있는 글자 값인가 (= + - @ 탭 CR로 시작). "-"·"--"처럼 부호만 있는 글은 수식이 될 수 없어 그대로 둔다 */
const looksLikeFormula = (text) => /^[=+\-@\t\r]/.test(text) && !/^[+-]+\s*$/.test(text);

/** 값 하나 → CSV 칸 글 (필요할 때만 따옴표) */
export const serializeCsvField = (value, { delimiter = ",", guardFormulas = true } = {}) => {
  if (value === null || value === undefined) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return numberText(value);
  let text = String(value);
  if (guardFormulas && looksLikeFormula(text)) text = `'${text}`;
  if (text.includes(delimiter) || /["\r\n]/.test(text)) text = `"${text.replace(/"/g, '""')}"`;
  return text;
};

/** 칸 글을 원래 파일에 적힌 그대로 쓰라는 표시 (고치지 않은 칸의 1,234·4.0·앞뒤 공백·따옴표를 지킨다) */
export const rawCsvField = (raw) => ({ raw });

/**
 * 값의 2차원 배열 → CSV 글. 필요한 칸만 따옴표로 감싼다. { raw } 칸은 그 글을 그대로 쓴다.
 * guardFormulas면 = + - @ 탭 CR로 시작하는 글자 값 앞에 '를 붙인다 (CSV 수식 주입 막기. 숫자는 그대로).
 * lineEnding: 줄 끝 (기본 CRLF), finalNewline: 마지막 줄 끝에도 줄바꿈을 쓸지
 */
export const serializeCsv = (rows, { delimiter = ",", guardFormulas = true, lineEnding = "\r\n", finalNewline = true, trailer = null } = {}) => {
  const lines = rows.map((row) =>
    (row || [])
      .map((value) => (value && typeof value === "object" && typeof value.raw === "string" ? value.raw : serializeCsvField(value, { delimiter, guardFormulas })))
      .join(delimiter)
  );
  if (trailer !== null && trailer !== undefined) return lines.join(lineEnding) + (lines.length ? trailer : "");
  return lines.join(lineEnding) + (finalNewline && lines.length ? lineEnding : "");
};

/** 글의 줄 끝 모양(CRLF·LF·CR)과 마지막 줄바꿈이 있는지 (따옴표 안 줄바꿈은 건너뛴다) */
export const detectLineEnding = (text) => {
  const source = String(text ?? "");
  let quoted = false;
  let lineEnding = "\r\n";
  for (let i = 0; i < source.length; i += 1) {
    const ch = source[i];
    if (ch === '"') quoted = !quoted;
    else if (!quoted && (ch === "\n" || ch === "\r")) {
      lineEnding = ch === "\r" ? (source[i + 1] === "\n" ? "\r\n" : "\r") : "\n";
      break;
    }
  }
  const trailer = /[\r\n]*$/.exec(source)[0];
  return { lineEnding, finalNewline: !source || trailer !== "", trailer };
};

// ── CP949(EUC-KR) 쓰기 ────────────────────────────────────────────────
// TextEncoder는 UTF-8만 쓰므로 cp949.js의 표로 쓴다 (확장 한글 8822자 포함).

/** CP949로 쓸 수 없는 첫 글자 (모두 쓸 수 있으면 null) */
export const cp949Unencodable = (text) => {
  for (const ch of String(text ?? "")) if (ch.codePointAt(0) >= 0x80 && cp949Code(ch) === undefined) return ch;
  return null;
};

const encodeCp949 = (text) => {
  const out = new Uint8Array(text.length * 2);
  let at = 0;
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    if (code < 0x80) out[at++] = code;
    else {
      const pair = cp949Code(text[i]);
      if (pair === undefined) return null;
      out[at++] = pair >> 8;
      out[at++] = pair & 0xff;
    }
  }
  return out.slice(0, at);
};

/**
 * 글 → { bytes, encoding }. 기본은 UTF-8 BOM(엑셀이 한글을 바로 읽는다). 열 때의 인코딩을 주면 그대로 쓴다:
 * "utf-8"(BOM 없이), "utf-8-bom", "utf-16le", "euc-kr"(CP949로 쓸 수 없는 글자가 있으면 UTF-8 BOM으로 바꿔 쓴다).
 */
export const encodeCsvAs = (text, encoding = "utf-8-bom") => {
  const source = String(text ?? "");
  if (encoding === "euc-kr") {
    const bytes = encodeCp949(source);
    if (bytes) return { bytes, encoding };
  }
  if (encoding === "utf-16le") {
    const bytes = new Uint8Array(2 + source.length * 2);
    bytes[0] = 0xff;
    bytes[1] = 0xfe;
    for (let i = 0; i < source.length; i += 1) {
      const code = source.charCodeAt(i);
      bytes[2 + i * 2] = code & 0xff;
      bytes[3 + i * 2] = code >> 8;
    }
    return { bytes, encoding };
  }
  const body = new TextEncoder().encode(source);
  if (encoding === "utf-8") return { bytes: body, encoding };
  const bytes = new Uint8Array(body.length + 3);
  bytes.set(BOM_UTF8, 0);
  bytes.set(body, 3);
  return { bytes, encoding: "utf-8-bom" };
};

/** 글 → 바이트 (기본 UTF-8 BOM) */
export const encodeCsv = (text, encoding = "utf-8-bom") => encodeCsvAs(text, encoding).bytes;
