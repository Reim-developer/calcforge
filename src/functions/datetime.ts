/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import {
  dateToSerial,
  daysInMonth,
  hmsToSerial,
  parseDateText,
  parseTimeText,
  serialToHms,
  serialToYmd,
  serialWeekday,
  ymdToSerial,
} from "../engine/dates.js";
import { num, NUM_ERR, VALUE_ERR } from "../engine/types.js";
import { defineFunction, type FunctionDef } from "./registry.js";

function addMonths(serial: number, months: number): number {
  const ymd = serialToYmd(serial);
  if (!ymd) return Number.NaN;
  const total = ymd.year * 12 + (ymd.month - 1) + months;
  const year = Math.floor(total / 12);
  const month = (total % 12) + 1;
  const day = Math.min(ymd.day, daysInMonth(year, month));
  const frac = serial - Math.floor(serial);
  return ymdToSerial(year, month, day) + frac;
}

function isWeekend(serial: number): boolean {
  const wd = serialWeekday(serial);
  return wd === 0 || wd === 6;
}

export const datetimeFunctions: FunctionDef[] = [
  defineFunction({
    name: "DATE",
    args: ["number", "number", "number"] as const,
    impl: (_c, y, m, d) => {
      let year = Math.trunc(y);
      if (year >= 0 && year < 1900) year += 1900;
      const s = ymdToSerial(year, Math.trunc(m), Math.trunc(d));
      return Number.isNaN(s) ? NUM_ERR : num(s);
    },
  }),
  defineFunction({
    name: "TIME",
    args: ["number", "number", "number"] as const,
    impl: (_c, h, m, s) => {
      const total = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s);
      if (total < 0) return NUM_ERR;
      return num((total % 86400) / 86400);
    },
  }),
  defineFunction({
    name: "TODAY",
    args: [] as const,
    volatile: true,
    impl: (ctx) => {
      const d = ctx.now();
      return num(ymdToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()));
    },
  }),
  defineFunction({
    name: "NOW",
    args: [] as const,
    volatile: true,
    impl: (ctx) => num(dateToSerial(ctx.now())),
  }),
  defineFunction({
    name: "YEAR",
    args: ["number"] as const,
    impl: (_c, s) => {
      const ymd = serialToYmd(s);
      return ymd ? num(ymd.year) : NUM_ERR;
    },
  }),
  defineFunction({
    name: "MONTH",
    args: ["number"] as const,
    impl: (_c, s) => {
      const ymd = serialToYmd(s);
      return ymd ? num(ymd.month) : NUM_ERR;
    },
  }),
  defineFunction({
    name: "DAY",
    args: ["number"] as const,
    impl: (_c, s) => {
      const ymd = serialToYmd(s);
      return ymd ? num(ymd.day) : NUM_ERR;
    },
  }),
  defineFunction({
    name: "HOUR",
    args: ["number"] as const,
    impl: (_c, s) => (s < 0 ? NUM_ERR : num(serialToHms(s).hour)),
  }),
  defineFunction({
    name: "MINUTE",
    args: ["number"] as const,
    impl: (_c, s) => (s < 0 ? NUM_ERR : num(serialToHms(s).minute)),
  }),
  defineFunction({
    name: "SECOND",
    args: ["number"] as const,
    impl: (_c, s) => (s < 0 ? NUM_ERR : num(serialToHms(s).second)),
  }),
  defineFunction({
    name: "WEEKDAY",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, s, type) => {
      if (s < 1) return NUM_ERR;
      const wd = serialWeekday(s); // 0=Sunday
      const t = type === 0 ? 1 : Math.trunc(type);
      switch (t) {
        case 1:
          return num(wd + 1);
        case 2:
          return num(((wd + 6) % 7) + 1);
        case 3:
          return num((wd + 6) % 7);
        case 11:
          return num(((wd + 6) % 7) + 1);
        case 12:
          return num(((wd + 5) % 7) + 1);
        case 13:
          return num(((wd + 4) % 7) + 1);
        case 14:
          return num(((wd + 3) % 7) + 1);
        case 15:
          return num(((wd + 2) % 7) + 1);
        case 16:
          return num(((wd + 1) % 7) + 1);
        case 17:
          return num(wd + 1);
        default:
          return NUM_ERR;
      }
    },
  }),
  defineFunction({
    name: "DATEDIF",
    args: ["number", "number", "string"] as const,
    impl: (_c, start, end, unit) => {
      const s = serialToYmd(start);
      const e = serialToYmd(end);
      if (!s || !e) return NUM_ERR;
      if (Math.floor(end) < Math.floor(start)) return NUM_ERR;
      const u = unit.toUpperCase();
      const startSerial = Math.floor(start);
      const endSerial = Math.floor(end);
      switch (u) {
        case "D":
          return num(endSerial - startSerial);
        case "M": {
          let months = (e.year - s.year) * 12 + (e.month - s.month);
          if (e.day < s.day) months -= 1;
          return num(months);
        }
        case "Y": {
          let years = e.year - s.year;
          if (e.month < s.month || (e.month === s.month && e.day < s.day)) years -= 1;
          return num(years);
        }
        case "MD": {
          // Days ignoring months/years; Excel has known quirks here.
          let anchor = addMonths(startSerial, (e.year - s.year) * 12 + (e.month - s.month));
          if (anchor > endSerial)
            anchor = addMonths(startSerial, (e.year - s.year) * 12 + (e.month - s.month) - 1);
          return num(endSerial - Math.floor(anchor));
        }
        case "YM": {
          let months = (e.year - s.year) * 12 + (e.month - s.month);
          if (e.day < s.day) months -= 1;
          return num(((months % 12) + 12) % 12);
        }
        case "YD": {
          let anchorYear = e.year;
          let anchor = ymdToSerial(
            anchorYear,
            s.month,
            Math.min(s.day, daysInMonth(anchorYear, s.month)),
          );
          if (anchor > endSerial) {
            anchorYear -= 1;
            anchor = ymdToSerial(
              anchorYear,
              s.month,
              Math.min(s.day, daysInMonth(anchorYear, s.month)),
            );
          }
          return num(endSerial - anchor);
        }
        default:
          return NUM_ERR;
      }
    },
  }),
  defineFunction({
    name: "EDATE",
    args: ["number", "number"] as const,
    impl: (_c, s, months) => {
      const r = addMonths(s, Math.trunc(months));
      return Number.isNaN(r) ? NUM_ERR : num(r);
    },
  }),
  defineFunction({
    name: "EOMONTH",
    args: ["number", "number"] as const,
    impl: (_c, s, months) => {
      const shifted = addMonths(s, Math.trunc(months));
      const ymd = serialToYmd(shifted);
      if (!ymd) return NUM_ERR;
      return num(ymdToSerial(ymd.year, ymd.month, daysInMonth(ymd.year, ymd.month)));
    },
  }),
  defineFunction({
    name: "DAYS",
    args: ["number", "number"] as const,
    impl: (_c, end, start) => num(Math.floor(end) - Math.floor(start)),
  }),
  defineFunction({
    name: "NETWORKDAYS",
    args: ["number", "number", "range"] as const,
    minArgs: 2,
    impl: (_c, start, end, holidays) => {
      const s = Math.floor(start);
      const e = Math.floor(end);
      const holidaySet = new Set<number>();
      for (const v of holidays.values) {
        if (v.kind === "number") holidaySet.add(Math.floor(v.value));
      }
      const lo = Math.min(s, e);
      const hi = Math.max(s, e);
      let count = 0;
      for (let d = lo; d <= hi; d += 1) {
        if (!isWeekend(d) && !holidaySet.has(d)) count += 1;
      }
      return num(s <= e ? count : -count);
    },
  }),
  defineFunction({
    name: "WORKDAY",
    args: ["number", "number", "range"] as const,
    minArgs: 2,
    impl: (_c, start, days, holidays) => {
      const holidaySet = new Set<number>();
      for (const v of holidays.values) {
        if (v.kind === "number") holidaySet.add(Math.floor(v.value));
      }
      let d = Math.floor(start);
      let remaining = Math.trunc(days);
      const step = remaining >= 0 ? 1 : -1;
      while (remaining !== 0) {
        d += step;
        if (!isWeekend(d) && !holidaySet.has(d)) remaining -= step;
      }
      return num(d);
    },
  }),
  defineFunction({
    name: "DATEVALUE",
    args: ["value"] as const,
    impl: (_c, v) => {
      if (v.kind === "number") return num(Math.floor(v.value));
      if (v.kind === "string") {
        const s = parseDateText(v.value);
        return s === undefined ? VALUE_ERR : num(s);
      }
      return VALUE_ERR;
    },
  }),
  defineFunction({
    name: "TIMEVALUE",
    args: ["value"] as const,
    impl: (_c, v) => {
      if (v.kind === "number") return num(v.value - Math.floor(v.value));
      if (v.kind === "string") {
        const s = parseTimeText(v.value);
        return s === undefined ? VALUE_ERR : num(s);
      }
      return VALUE_ERR;
    },
  }),
  defineFunction({
    name: "WEEKNUM",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, s, type) => {
      const ymd = serialToYmd(s);
      if (!ymd) return NUM_ERR;
      const t = type === 0 ? 1 : Math.trunc(type);
      const jan1 = ymdToSerial(ymd.year, 1, 1);
      const jan1Wd = serialWeekday(jan1);
      // Type 1: week containing Jan 1, weeks start Sunday.
      // Type 2: weeks start Monday.
      const startOffset = t === 2 ? (jan1Wd + 6) % 7 : jan1Wd;
      const dayOfYear = Math.floor(s) - jan1;
      return num(Math.floor((dayOfYear + startOffset) / 7) + 1);
    },
  }),
];

export { hmsToSerial };
