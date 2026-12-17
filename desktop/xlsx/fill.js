// 끌어서 채우기(채우기 핸들)의 규칙: 고른 칸들(한 줄)을 보고 이어질 값을 정한다. 엑셀의 '자동 채우기'를 따른다.
//
// - 숫자 하나는 그대로 복사, 둘 이상은 일정하게 늘어나는 수(최소 제곱 직선). 날짜 하나는 하루씩, 둘 이상은 그 간격(같은 날짜면 달·해 단위)
// - 글 끝의 숫자("항목1", "제1회", "A-001")는 하나씩 늘린다 (앞 0 자리 수를 지킨다)
// - 요일·달·사분기·천간·지지 같은 목록(일, 월, 화…, 1월~12월, Mon…, January…)은 목록을 돌며 이어 간다
// - 수식과 그 밖의 값은 고른 칸을 차례로 되풀이해 복사한다 (수식의 상대 참조는 옮긴 만큼 고친다 — ops.js autoFill)
// mode: "auto"(엑셀 기본), "copy"(되풀이 복사만), "series"(숫자 하나도 1씩 늘림 — Ctrl을 누르고 끌 때)
import { serialToParts, partsToSerial } from "./dates.js";

/** 엑셀(한국어)의 기본 사용자 지정 목록 */
export const FILL_LISTS = [
  ["일", "월", "화", "수", "목", "금", "토"],
  ["일요일", "월요일", "화요일", "수요일", "목요일", "금요일", "토요일"],
  ["1월", "2월", "3월", "4월", "5월", "6월", "7월", "8월", "9월", "10월", "11월", "12월"],
  ["1사분기", "2사분기", "3사분기", "4사분기"],
  ["갑", "을", "병", "정", "무", "기", "경", "신", "임", "계"],
  ["자", "축", "인", "묘", "진", "사", "오", "미", "신", "유", "술", "해"],
  ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
  ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
  ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
  ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
];

const mod = (value, base) => ((value % base) + base) % base;
const tidy = (value) => (Number.isFinite(value) ? Number(value.toPrecision(15)) : value);
/** 날짜 일련번호는 0보다 작을 수 없다 (엑셀 달력 앞이면 비운다) */
const noNegative = (value) => (typeof value === "number" && value < 0 ? null : value);

/** 글 끝의 숫자: "항목12" → { prefix: "항목", number: 12, width: 2, suffix: "" }. 숫자가 없으면 null */
const TEXT_NUMBER = /^(.*?)(\d+)(\D*)$/s;
const splitTextNumber = (text) => {
  const match = TEXT_NUMBER.exec(text);
  if (!match) return null;
  return { prefix: match[1], number: Number(match[2]), width: match[2].length, padded: match[2].length > 1 && match[2].startsWith("0"), suffix: match[3] };
};

/** 영문 목록 항목의 대소문자 모양을 따른다 */
const caseLike = (sample, word) => {
  if (sample === sample.toUpperCase() && sample !== sample.toLowerCase()) return word.toUpperCase();
  if (sample === sample.toLowerCase() && sample !== sample.toUpperCase()) return word.toLowerCase();
  return word;
};

/** 모든 항목이 든 목록과 각 자리 (없으면 null) */
const findList = (texts) => {
  for (const list of FILL_LISTS) {
    const lower = list.map((item) => item.toLowerCase());
    const indexes = texts.map((text) => lower.indexOf(text.trim().toLowerCase()));
    if (indexes.every((index) => index >= 0)) return { list, indexes };
  }
  return null;
};

/** 일정한 간격이면 그 간격, 아니면 null */
const constantStep = (values) => {
  if (values.length < 2) return null;
  const step = values[1] - values[0];
  for (let i = 2; i < values.length; i += 1) if (Math.abs(values[i] - values[i - 1] - step) > 1e-9 * Math.max(1, Math.abs(step))) return null;
  return step;
};

/** 최소 제곱 직선 (엑셀의 선형 추세) */
const linearFit = (values) => {
  const n = values.length;
  const meanX = (n - 1) / 2;
  const meanY = values.reduce((sum, value) => sum + value, 0) / n;
  let top = 0;
  let bottom = 0;
  values.forEach((value, x) => {
    top += (x - meanX) * (value - meanY);
    bottom += (x - meanX) ** 2;
  });
  const slope = bottom ? top / bottom : 0;
  return { slope, intercept: meanY - slope * meanX };
};

/**
 * 한 줄의 채우기 규칙.
 * @param {Array<{ value: any, formula: string|null, isDate?: boolean }>} items 고른 칸들 (채우는 쪽으로 차례대로)
 * @param {{ mode?: "auto"|"copy"|"series", date1904?: boolean }} options
 * @returns {{ kind: "copy"|"number"|"date"|"text"|"list", valueAt: (k: number) => any }} k: 첫 칸에서 떨어진 자리 (앞쪽은 음수)
 *   kind가 "copy"면 valueAt을 쓰지 않고 고른 칸을 되풀이해 복사한다
 */
export const fillSeries = (items, { mode = "auto", date1904 = false } = {}) => {
  const copy = { kind: "copy", valueAt: () => undefined };
  const n = items.length;
  if (!n || mode === "copy" || items.some((item) => item.formula !== null && item.formula !== undefined)) return copy;
  const values = items.map((item) => item.value);

  // 숫자 (날짜는 날짜 표시 형식이 붙은 숫자)
  if (values.every((value) => typeof value === "number" && Number.isFinite(value))) {
    const dates = items.every((item) => item.isDate);
    // 시각 하나(9:00)는 한 시간씩 (엑셀과 같다)
    if (n === 1 && items[0].isTime) return mode === "copy" ? copy : { kind: "date", valueAt: (k) => tidy(values[0] + k / 24) };
    if (dates) {
      if (n === 1) return mode === "copy" ? copy : { kind: "date", valueAt: (k) => noNegative(tidy(values[0] + k)) };
      // 날짜가 같은 날(일)이고 시각도 같으면 달 단위로 (1월 31일 → 2월 28일처럼 달 끝은 맞춘다)
      const parts = values.map((value) => serialToParts(value, date1904));
      const sameDay = parts.every((part) => part.day === parts[0].day && part.hour === parts[0].hour && part.minute === parts[0].minute && part.second === parts[0].second);
      const months = parts.map((part) => part.year * 12 + part.month - 1);
      const monthStep = constantStep(months);
      if (sameDay && monthStep) {
        const time = values[0] - Math.floor(values[0]);
        return {
          kind: "date",
          valueAt: (k) => {
            const total = months[0] + monthStep * k;
            const year = Math.floor(total / 12);
            const month = mod(total, 12) + 1;
            // 엑셀 날짜는 1900년(1904 체계는 1904년)부터다. 그 앞은 비운다
            if (year < (date1904 ? 1904 : 1900)) return null;
            const last = serialToParts(partsToSerial({ year, month: month + 1, day: 1 }, date1904) - 1, date1904).day;
            return tidy(partsToSerial({ year, month, day: Math.min(parts[0].day, last) }, date1904) + time);
          },
        };
      }
    }
    if (n === 1) return mode === "series" ? { kind: "number", valueAt: (k) => tidy(values[0] + k) } : copy;
    const step = constantStep(values);
    const keep = dates ? noNegative : (value) => value;
    if (step !== null) return { kind: dates ? "date" : "number", valueAt: (k) => keep(tidy(values[0] + step * k)) };
    const { slope, intercept } = linearFit(values);
    return { kind: dates ? "date" : "number", valueAt: (k) => keep(tidy(intercept + slope * k)) };
  }

  if (values.every((value) => typeof value === "string" && value !== "")) {
    // 목록 (요일·달 등)
    const found = findList(values);
    if (found) {
      const { list, indexes } = found;
      const raw = indexes.slice(1).map((index, i) => mod(index - indexes[i], list.length));
      const step = n === 1 ? 1 : raw.every((value) => value === raw[0]) ? raw[0] || list.length : 1;
      return {
        kind: "list",
        valueAt: (k) => {
          if (k >= 0 && k < n) return values[k];
          const base = k >= n ? indexes[n - 1] + step * (k - n + 1) : indexes[0] + step * k;
          return caseLike(values[mod(k, n)], list[mod(base, list.length)]);
        },
      };
    }
    // 글 끝의 숫자
    const split = values.map(splitTextNumber);
    if (split.every((item) => item && item.prefix === split[0].prefix && item.suffix === split[0].suffix)) {
      const numbers = split.map((item) => item.number);
      const step = n === 1 ? 1 : constantStep(numbers) ?? numbers[n - 1] - numbers[n - 2];
      const width = Math.max(...split.map((item) => (item.padded ? item.width : 0)));
      const { prefix, suffix } = split[0];
      return {
        kind: "text",
        valueAt: (k) => {
          if (k >= 0 && k < n) return values[k];
          const number = Math.abs(Math.round(k >= n ? numbers[n - 1] + step * (k - n + 1) : numbers[0] + step * k));
          return `${prefix}${String(number).padStart(width, "0")}${suffix}`;
        },
      };
    }
  }
  return copy;
};
