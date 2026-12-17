// CP949(통합형 한글 코드, 윈도우 한국어 엑셀이 CSV에 쓰는 인코딩) 읽고 쓰기.
//
// CP949 = KS X 1001(EUC-KR, 완성형 2350자 등) + 확장 한글 8822자. 확장 한글은 KS X 1001에 없는 한글 음절을 유니코드 차례대로
// 0x8141부터 빈자리(뒤 바이트 0x41–0x5A, 0x61–0x7A, 0x81–0xFE; 앞 바이트 0xA1부터는 뒤 바이트 0xA0까지)에 채운 것이라 계산으로 만들 수 있다.
// KS X 1001 부분은 TextDecoder("euc-kr")로 풀고(Node·브라우저 모두 된다), 확장 부분은 계산한다
// (plain Node의 euc-kr 디코더는 확장 한글을 모른다: "똠"(0x8C63)을 "c"로 읽는다).

let tables = null;

const build = () => {
  if (tables) return tables;
  const decode = new Map(); // (lead << 8 | trail) → 글자
  const encode = new Map(); // 글자 → (lead << 8 | trail)
  // KS X 1001: 앞·뒤 바이트 0xA1–0xFE
  const bytes = [];
  for (let lead = 0xa1; lead <= 0xfe; lead += 1) for (let trail = 0xa1; trail <= 0xfe; trail += 1) bytes.push(lead, trail, 0x0a);
  const parts = new TextDecoder("euc-kr").decode(Uint8Array.from(bytes)).split("\n");
  let index = 0;
  for (let lead = 0xa1; lead <= 0xfe; lead += 1) {
    for (let trail = 0xa1; trail <= 0xfe; trail += 1) {
      const ch = parts[index];
      index += 1;
      if (!ch || ch.length !== 1 || ch === "�") continue;
      const code = (lead << 8) | trail;
      decode.set(code, ch);
      if (!encode.has(ch)) encode.set(ch, code);
    }
  }
  // 확장 한글
  let lead = 0x81;
  let trailIndex = 0;
  const trailsFor = (value) => {
    const list = [];
    for (let t = 0x41; t <= 0x5a; t += 1) list.push(t);
    for (let t = 0x61; t <= 0x7a; t += 1) list.push(t);
    for (let t = 0x81; t <= (value >= 0xa1 ? 0xa0 : 0xfe); t += 1) list.push(t);
    return list;
  };
  let trails = trailsFor(lead);
  for (let cp = 0xac00; cp <= 0xd7a3; cp += 1) {
    const ch = String.fromCharCode(cp);
    if (encode.has(ch)) continue;
    if (trailIndex >= trails.length) {
      lead += 1;
      trails = trailsFor(lead);
      trailIndex = 0;
    }
    const code = (lead << 8) | trails[trailIndex];
    trailIndex += 1;
    decode.set(code, ch);
    encode.set(ch, code);
  }
  tables = { decode, encode };
  return tables;
};

/** CP949 바이트 → 글 (모르는 두 바이트는 U+FFFD) */
export const decodeCp949 = (bytes) => {
  const { decode } = build();
  let out = "";
  let chunk = [];
  const flush = () => {
    if (chunk.length) out += String.fromCharCode(...chunk);
    chunk = [];
  };
  for (let i = 0; i < bytes.length; i += 1) {
    const byte = bytes[i];
    if (byte < 0x80) chunk.push(byte);
    else if (byte >= 0x81 && byte <= 0xfe && i + 1 < bytes.length) {
      const trail = bytes[i + 1];
      const ch = decode.get((byte << 8) | trail);
      if (ch) {
        chunk.push(ch.charCodeAt(0));
        i += 1;
      } else {
        chunk.push(0xfffd);
        // 뒤 바이트가 ASCII면 그 글자는 살린다 (WHATWG euc-kr과 같다)
        if (trail >= 0x80) i += 1;
      }
    } else chunk.push(0xfffd);
    if (chunk.length >= 8192) flush();
  }
  flush();
  return out;
};

/** 글자 하나의 CP949 코드 (없으면 undefined) */
export const cp949Code = (ch) => build().encode.get(ch);

/** CP949 두 바이트 코드 → 글자 (없으면 undefined) */
export const cp949Char = (code) => build().decode.get(code);
