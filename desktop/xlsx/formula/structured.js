// 표(Table) 참조: 표1[수량], 표1[[#This Row],[단가]], [@수량], 표1[[#Headers],[이름]:[금액]], 표1[#All] …
// 표 정의(xl/tables/tableN.xml)의 범위·머리글·요약 행·열 이름으로 칸 범위를 정한다. 정하지 못하면 null.

/** 표 정의 하나: { name, sheet, ref: {top,left,bottom,right}, header: 머리글 행 수, totals: 요약 행 수, columns: [이름…] } */

/** ' 는 다음 글자를 그대로 쓴다 (열 이름 안의 [ ] # ' ) */
const unescape = (text) => text.replace(/'(.)/g, "$1");

/** 대괄호 묶음 안을 [항목] , [항목] : [항목] 으로 나눈다 */
const splitItems = (inner) => {
  const items = [];
  let i = 0;
  while (i < inner.length) {
    const ch = inner[i];
    if (ch === " ") {
      i += 1;
      continue;
    }
    if (ch === ",") {
      i += 1;
      continue;
    }
    if (ch === ":") {
      items.push({ colon: true });
      i += 1;
      continue;
    }
    if (ch === "[") {
      let j = i + 1;
      let text = "";
      while (j < inner.length && inner[j] !== "]") {
        if (inner[j] === "'" && j + 1 < inner.length) {
          text += inner[j + 1];
          j += 2;
          continue;
        }
        text += inner[j];
        j += 1;
      }
      if (j >= inner.length) return null;
      items.push({ text: text.trim() });
      i = j + 1;
      continue;
    }
    return null;
  }
  return items;
};

const SPECIALS = new Set(["#all", "#data", "#headers", "#totals", "#this row"]);

/**
 * 표 참조 글 → 칸 범위 { sheet, top, left, bottom, right } (정하지 못하면 null)
 * @param {string} raw 수식 안 글 그대로 (표1[[#This Row],[수량]])
 * @param {{ sheet: string, row: number, col: number }} at 수식 칸 (표 이름이 없는 [@열]과 #This Row에 쓴다)
 * @param {Map<string, object>} tables 표 이름(소문자) → 표 정의
 */
export const resolveStructured = (raw, at, tables) => {
  const open = raw.indexOf("[");
  if (open < 0 || !raw.endsWith("]")) return null;
  const tableName = raw.slice(0, open).trim();
  let table = null;
  if (tableName) table = tables.get(tableName.toLowerCase()) || null;
  else {
    // 이름 없는 참조는 수식 칸이 든 표
    for (const item of new Set(tables.values())) {
      if (item.sheet.toLowerCase() === String(at.sheet).toLowerCase() && at.row >= item.ref.top && at.row <= item.ref.bottom && at.col >= item.ref.left && at.col <= item.ref.right) table = item;
    }
  }
  if (!table) return null;
  const inner = raw.slice(open + 1, -1);
  let specials = [];
  let columns = [];
  if (!inner.trim()) specials = ["#data"];
  else if (inner.startsWith("@")) {
    // [@열], [@[열 이름]], [@]
    specials = ["#this row"];
    const rest = inner.slice(1).trim();
    if (rest) {
      const items = rest.startsWith("[") ? splitItems(rest) : [{ text: unescape(rest) }];
      if (!items) return null;
      columns = items;
    }
  } else if (inner.startsWith("[")) {
    const items = splitItems(inner);
    if (!items) return null;
    for (const item of items) {
      if (item.text !== undefined && SPECIALS.has(item.text.toLowerCase())) specials.push(item.text.toLowerCase());
      else columns.push(item);
    }
  } else columns = [{ text: unescape(inner.trim()) }];
  if (columns.some((item) => item.text === "")) return null;

  // 열
  let left = table.ref.left;
  let right = table.ref.right;
  const names = columns.filter((item) => item.text !== undefined);
  if (names.length) {
    const indexOf = (name) => table.columns.findIndex((column) => column.toLowerCase() === name.toLowerCase());
    const indexes = names.map((item) => indexOf(item.text));
    if (indexes.some((index) => index < 0)) return null;
    if (names.length === 1) left = right = table.ref.left + indexes[0];
    else if (names.length === 2 && columns.some((item) => item.colon)) {
      left = table.ref.left + Math.min(indexes[0], indexes[1]);
      right = table.ref.left + Math.max(indexes[0], indexes[1]);
    } else return null;
  }

  // 행
  const dataTop = table.ref.top + table.header;
  const dataBottom = table.ref.bottom - table.totals;
  if (specials.includes("#this row")) {
    if (at.sheet.toLowerCase() !== table.sheet.toLowerCase() || at.row < dataTop || at.row > dataBottom) return null;
    return { sheet: table.sheet, top: at.row, left, bottom: at.row, right };
  }
  const set = new Set(specials.length ? specials : ["#data"]);
  if (set.has("#all")) return { sheet: table.sheet, top: table.ref.top, left, bottom: table.ref.bottom, right };
  if (set.has("#headers") && !table.header) return null;
  if (set.has("#totals") && !table.totals) return null;
  const top = set.has("#headers") ? table.ref.top : set.has("#data") ? dataTop : dataBottom + 1;
  const bottom = set.has("#totals") ? table.ref.bottom : set.has("#data") ? dataBottom : table.ref.top + table.header - 1;
  if (top > bottom) return null;
  return { sheet: table.sheet, top, left, bottom, right };
};
