/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel 1900 date system. Serial 1 is 1900-01-01. Serial 60 is the
 * fictitious 1900-02-29 (Excel treats 1900 as a leap year); serials above
 * 60 are shifted by one day relative to the proleptic Gregorian calendar.
 * The fractional part is the time of day.
 */

export interface Ymd {
  readonly year: number;
  readonly month: number; // 1-12
  readonly day: number; // 1-31
}

const MS_PER_DAY = 86400000;
/** Serial = utcDays + EPOCH_OFFSET, plus 1 on/after the fictitious 1900-02-29. */
const EPOCH_OFFSET = 25568;

function isLeap(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

const MONTH_DAYS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

export function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeap(year) ? 29 : 28;
  return MONTH_DAYS[month - 1] ?? 31;
}

/** Serial for a calendar date; returns NaN for invalid dates. */
export function ymdToSerial(year: number, month: number, day: number): number {
  // Excel DATE() rolls overflow months/days forward.
  let y = year;
  let m = month;
  while (m > 12) {
    m -= 12;
    y += 1;
  }
  while (m < 1) {
    m += 12;
    y -= 1;
  }
  if (y < 1900) return Number.NaN;
  // Excel treats 1900 as a leap year, so 1900-02-29 is a valid date there.
  let d = day;
  let yy = y;
  let mm = m;
  while (d > (yy === 1900 && mm === 2 ? 29 : daysInMonth(yy, mm))) {
    d -= yy === 1900 && mm === 2 ? 29 : daysInMonth(yy, mm);
    mm += 1;
    if (mm > 12) {
      mm = 1;
      yy += 1;
    }
  }
  while (d < 1) {
    mm -= 1;
    if (mm < 1) {
      mm = 12;
      yy -= 1;
    }
    d += yy === 1900 && mm === 2 ? 29 : daysInMonth(yy, mm);
  }
  if (yy === 1900 && mm === 2 && d === 29) return 60;
  const utc = Date.UTC(yy, mm - 1, d);
  let serial = Math.round(utc / MS_PER_DAY) + EPOCH_OFFSET;
  // Dates after the fictitious 1900-02-29 shift by one.
  if (serial >= 60) serial += 1;
  return serial;
}

export function serialToYmd(serial: number): Ymd | undefined {
  const whole = Math.floor(serial);
  if (whole < 1) return undefined;
  if (whole === 60) return { year: 1900, month: 2, day: 29 };
  const adjusted = whole > 60 ? whole - 1 : whole;
  const date = new Date((adjusted - EPOCH_OFFSET) * MS_PER_DAY);
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
  };
}

export interface Hms {
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
}

export function serialToHms(serial: number): Hms {
  const frac = serial - Math.floor(serial);
  const totalSeconds = Math.round(frac * 86400) % 86400;
  return {
    hour: Math.floor(totalSeconds / 3600),
    minute: Math.floor((totalSeconds % 3600) / 60),
    second: totalSeconds % 60,
  };
}

export function hmsToSerial(hour: number, minute: number, second: number): number {
  return (hour * 3600 + minute * 60 + second) / 86400;
}

/** Day of week for a serial: 0 = Sunday .. 6 = Saturday. */
export function serialWeekday(serial: number): number {
  const whole = Math.floor(serial);
  // Serial 1 (1900-01-01) was a Monday; Excel WEEKDAY(1) = 1 (Sunday=1)
  // in type 1 because of the leap-year fiction offset. Compute from the
  // real calendar date so results match Excel for serials >= 61, and
  // reproduce Excel's (fictitious-calendar) result below that.
  if (whole === 60) return 3; // fictitious 1900-02-29: Wednesday in Excel
  const ymd = serialToYmd(serial);
  if (!ymd) return 0;
  const adjusted = whole > 60 ? whole - 1 : whole;
  const date = new Date((adjusted - EPOCH_OFFSET) * MS_PER_DAY);
  // Before the fictitious 1900-02-29, Excel weekdays are one less than the
  // real calendar (serial 1 reports Sunday).
  return whole < 60 ? (date.getUTCDay() + 6) % 7 : date.getUTCDay();
}

export function dateToSerial(date: Date): number {
  const ymd = ymdToSerial(date.getFullYear(), date.getMonth() + 1, date.getDate());
  return ymd + hmsToSerial(date.getHours(), date.getMinutes(), date.getSeconds());
}

export function serialToDate(serial: number): Date | undefined {
  const ymd = serialToYmd(serial);
  if (!ymd) return undefined;
  const hms = serialToHms(serial);
  return new Date(ymd.year, ymd.month - 1, ymd.day, hms.hour, hms.minute, hms.second);
}

const DATE_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const DATE_RE2 = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/;
const TIME_RE = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i;

export function parseDateText(text: string): number | undefined {
  const t = text.trim();
  const m = DATE_RE.exec(t);
  if (m) {
    const s = ymdToSerial(Number(m[1]), Number(m[2]), Number(m[3]));
    return Number.isNaN(s) ? undefined : s;
  }
  const m2 = DATE_RE2.exec(t);
  if (m2) {
    const s = ymdToSerial(Number(m2[3]), Number(m2[1]), Number(m2[2]));
    return Number.isNaN(s) ? undefined : s;
  }
  return undefined;
}

export function parseTimeText(text: string): number | undefined {
  const m = TIME_RE.exec(text.trim());
  if (!m) return undefined;
  let h = Number(m[1]);
  const min = Number(m[2]);
  const sec = m[3] ? Number(m[3]) : 0;
  const ampm = m[4]?.toUpperCase();
  if (ampm === "PM" && h < 12) h += 12;
  if (ampm === "AM" && h === 12) h = 0;
  if (h > 23 || min > 59 || sec > 59) return undefined;
  return hmsToSerial(h, min, sec);
}

export function parseDateTimeText(text: string): number | undefined {
  const t = text.trim();
  const spaceIdx = t.indexOf(" ");
  if (spaceIdx > 0) {
    const d = parseDateText(t.slice(0, spaceIdx));
    const tm = parseTimeText(t.slice(spaceIdx + 1));
    if (d !== undefined && tm !== undefined) return d + tm;
  }
  return parseDateText(t) ?? parseTimeText(t);
}
