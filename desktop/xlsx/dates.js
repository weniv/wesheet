// 엑셀 날짜 일련번호 (1900·1904 체계). 화면·수식 엔진·MCP가 함께 쓴다.
//
// 1900 체계는 1900-01-01이 1이다. 로터스 1-2-3과 맞추려고 없는 날 1900-02-29를 60으로 두어, 1900-03-01부터는 하루씩 밀린다.
// 1904 체계(옛 Mac 엑셀)는 1904-01-01이 0이다. 하루 안의 시각은 소수부(0.5 = 정오)다.
const DAY_MS = 86_400_000;

/** 1970-01-01부터 센 날 수 (UTC). 0~99년도 그대로 다룬다 (Date.UTC는 19xx로 바꾼다) */
const utcDays = (year, month, day) => {
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  return Math.round(date.getTime() / DAY_MS);
};

const BASE_1900_EARLY = utcDays(1899, 12, 31); // 1900-01-01 ~ 1900-02-28
const BASE_1900 = utcDays(1899, 12, 30); // 1900-03-01부터 (없는 2월 29일만큼 밀린다)
const BASE_1904 = utcDays(1904, 1, 1);

const mod = (a, b) => ((a % b) + b) % b;

/**
 * 날짜 → 일련번호 (엑셀 DATE와 같다): 0~1899년은 1900을 더하고, 넘치는 월·일은 다음으로 넘긴다 (13월 → 다음 해 1월, 0일 → 전달 말일)
 */
export const dateToSerial = (year, month, day, date1904 = false) => {
  let y = Math.trunc(year);
  let m = Math.trunc(month);
  const d = Math.trunc(day);
  if (y >= 0 && y < 1900) y += 1900;
  y += Math.floor((m - 1) / 12);
  m = mod(m - 1, 12) + 1;
  const first = utcDays(y, m, 1);
  if (date1904) return first - BASE_1904 + d - 1;
  // 1900년 2월까지는 1899-12-31을 0으로 센다. 엑셀 달력에서 1900년 2월은 29일까지 있어 3월 0일 = 2월 29일(60)이 된다.
  const base = y < 1900 || (y === 1900 && m <= 2) ? BASE_1900_EARLY : BASE_1900;
  return first - base + d - 1;
};

/** 일련번호 → { year, month, day, hour, minute, second, ms, weekday(0=일요일) }. 시각은 밀리초에서 반올림한다 */
export const serialToParts = (serial, date1904 = false) => {
  const total = Math.round(Number(serial) * DAY_MS);
  const days = Math.floor(total / DAY_MS);
  const msOfDay = total - days * DAY_MS;
  let year;
  let month;
  let day;
  if (!date1904 && days === 60) [year, month, day] = [1900, 2, 29];
  else if (!date1904 && days === 0) [year, month, day] = [1900, 1, 0];
  else {
    const utc = date1904 ? BASE_1904 + days : days < 60 ? BASE_1900_EARLY + days : BASE_1900 + days;
    const date = new Date(utc * DAY_MS);
    [year, month, day] = [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate()];
  }
  // 1900 체계의 요일은 엑셀처럼 1(1900-01-01)을 일요일로 센다. 1900-03-01부터는 실제 요일과 같다.
  const weekday = date1904 ? mod(days + 5, 7) : mod(days + 6, 7);
  return {
    year,
    month,
    day,
    hour: Math.floor(msOfDay / 3_600_000),
    minute: Math.floor((msOfDay % 3_600_000) / 60_000),
    second: Math.floor((msOfDay % 60_000) / 1000),
    ms: msOfDay % 1000,
    weekday,
  };
};

export const partsToSerial = ({ year, month, day, hour = 0, minute = 0, second = 0 }, date1904 = false) =>
  dateToSerial(year, month, day, date1904) + (hour * 3600 + minute * 60 + second) / 86400;

/** JS Date(로컬 시각) → 일련번호 */
export const jsDateToSerial = (date, date1904 = false) =>
  partsToSerial(
    {
      year: date.getFullYear(),
      month: date.getMonth() + 1,
      day: date.getDate(),
      hour: date.getHours(),
      minute: date.getMinutes(),
      second: date.getSeconds() + date.getMilliseconds() / 1000,
    },
    date1904
  );

/** 일련번호 → JS Date(로컬 시각) */
export const serialToJsDate = (serial, date1904 = false) => {
  const p = serialToParts(serial, date1904);
  return new Date(p.year, p.month - 1, p.day, p.hour, p.minute, p.second, p.ms);
};

const isLeap = (year) => (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
/** 그 달의 날 수. 엑셀 달력처럼 1900년 2월은 29일까지 있다 */
const monthDays = (year, month) => (month === 2 ? (year === 1900 || isLeap(year) ? 29 : 28) : [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]);

const TIME = /^(오전|오후|AM|PM)?\s*(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?\s*(오전|오후|AM|PM)?$/i;

/** "14:30", "14:30:15", "오후 2:30" → 하루 안의 소수. 못 읽으면 null */
const parseTime = (text) => {
  const match = TIME.exec(text.trim());
  if (!match) return null;
  const [, before, h, m, s = "0", ms = "0", after] = match;
  if (before && after) return null;
  const meridiem = (before || after || "").toUpperCase();
  let hour = Number(h);
  const minute = Number(m);
  const second = Number(s) + Number(`0.${ms}`);
  if (minute > 59 || second >= 60) return null;
  if (meridiem) {
    if (hour < 1 || hour > 12) return null;
    const pm = meridiem === "PM" || meridiem === "오후";
    hour = (hour % 12) + (pm ? 12 : 0);
  } else if (hour > 23) return null;
  return (hour * 3600 + minute * 60 + second) / 86400;
};

const DATE = /^(\d{4})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})\.?(?:(?:\s+|T)(.+))?$/;

/**
 * 날짜·시각 글 → 일련번호. 못 읽으면 null.
 * "2026-10-09", "2026/10/9", "2026.10.9", "2026. 10. 9.", "2026-10-09 14:30", "2026-10-09T14:30:00", "14:30", "오후 2:30".
 * 미국식 m/d/y는 받지 않는다 (10/9가 10월 9일인지 9월 10일인지 헷갈린다).
 */
export const parseDateText = (text, date1904 = false) => {
  const value = String(text ?? "").trim();
  if (!value) return null;
  const match = DATE.exec(value);
  if (match) {
    const [, y, m, d, rest] = match;
    const year = Number(y);
    const month = Number(m);
    const day = Number(d);
    if (month < 1 || month > 12 || day < 1 || day > monthDays(year, month)) return null;
    let time = 0;
    if (rest) {
      time = parseTime(rest);
      if (time === null) return null;
    }
    return dateToSerial(year, month, day, date1904) + time;
  }
  return parseTime(value);
};
