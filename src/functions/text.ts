/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { numberToText, parseNumberText, scalarize, toText } from "@/engine/coercion";
import { serialToHms, serialToYmd } from "@/engine/dates";
import { EMPTY, num, str, VALUE_ERR, type CellValue, type RangeValue } from "@/engine/types";
import { defineFunction, type FunctionDef } from "./registry";

function intArg(n: number): number {
  return Math.trunc(n);
}

function textOf(v: CellValue): string {
  const t = toText(v);
  return t.kind === "string" ? t.value : "";
}

function flattenText(range: RangeValue): string[] {
  return range.values.map((v) => (v.kind === "error" ? "" : textOf(v)));
}

function firstErrorInRange(range: RangeValue): CellValue | undefined {
  for (const v of range.values) if (v.kind === "error") return v;
  return undefined;
}

/** LEFT/RIGHT count: omitted argument arrives as 0 and means 1. */
function charCount(s: string, n: number): number | CellValue {
  const count = n === 0 && s !== "" ? 1 : intArg(n);
  return count < 0 ? VALUE_ERR : count;
}

/** MID/REPLACE start+count validation (1-based start, count >= 0). */
function startAndCount(start: number, count: number): { st: number; ct: number } | CellValue {
  const st = intArg(start);
  const ct = intArg(count);
  if (st < 1 || ct < 0) return VALUE_ERR;
  return { st, ct };
}

/** FIND/SEARCH start validation (omitted arrives as 0 and means 1). */
function searchStart(within: string, start: number): number | CellValue {
  const st = start === 0 ? 1 : intArg(start);
  if (st < 1 || st > within.length + 1) return VALUE_ERR;
  return st;
}

/** CHAR/UNICHAR code-point validation against the function's ceiling. */
function charFromCode(n: number, max: number, from: (code: number) => string): CellValue {
  const code = intArg(n);
  if (code < 1 || code > max) return VALUE_ERR;
  return str(from(code));
}

/** Insert thousands separators into the integer part of a decimal string. */
function groupThousands(decimal: string): string {
  const [intPart, fracPart] = decimal.split(".");
  const grouped = (intPart ?? "0").replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return fracPart !== undefined ? `${grouped}.${fracPart}` : grouped;
}

/** Pure unary text functions as data: name to implementation. */
const UNARY_TEXT = {
  LEN: (s: string) => num(s.length),
  UPPER: (s: string) => str(s.toUpperCase()),
  LOWER: (s: string) => str(s.toLowerCase()),
  PROPER: (s: string) =>
    str(
      s
        .toLowerCase()
        .replace(
          /(^|[^A-Za-zÀ-ÿ])([a-zà-ÿ])/g,
          (_m, p1: string, p2: string) => p1 + p2.toUpperCase(),
        ),
    ),
  TRIM: (s: string) => str(s.replace(/ +/g, " ").replace(/^ | $/g, "")),
  // CLEAN removes control characters by definition, so the regex
  // must name the control range.
  // eslint-disable-next-line no-control-regex
  CLEAN: (s: string) => str(s.replace(/[\u0000-\u001f]/g, "")),
  CODE: (s: string) => (s === "" ? VALUE_ERR : num(s.charCodeAt(0))),
  UNICODE: (s: string) => (s === "" ? VALUE_ERR : num(s.codePointAt(0) ?? 0)),
} as const;

function unaryText(): FunctionDef[] {
  return Object.entries(UNARY_TEXT).map(([name, fn]) =>
    defineFunction({ name, args: ["string"] as const, impl: (_c, s) => fn(s) }),
  );
}

/** Minimal Excel number-format support for TEXT(). */
export function formatWithMask(value: number, mask: string): string {
  const lower = mask.toLowerCase();
  const isDate = /(yyyy|yy|mm|dd|hh|ss)/.test(lower) && /(y|d)/.test(lower);
  if (isDate && value >= 1) {
    const ymd = serialToYmd(value);
    const hms = serialToHms(value);
    if (ymd) {
      let out = mask;
      out = out.replace(/yyyy/gi, String(ymd.year));
      out = out.replace(/yy/gi, String(ymd.year % 100).padStart(2, "0"));
      out = out.replace(/mm/gi, String(ymd.month).padStart(2, "0"));
      out = out.replace(/m/gi, String(ymd.month));
      out = out.replace(/dd/gi, String(ymd.day).padStart(2, "0"));
      out = out.replace(/d/gi, String(ymd.day));
      out = out.replace(/hh/gi, String(hms.hour).padStart(2, "0"));
      out = out.replace(/ss/gi, String(hms.second).padStart(2, "0"));
      return out;
    }
  }
  // Sections separated by ; : positive;negative;zero
  const sections = mask.split(";");
  let section = sections[0] ?? "General";
  let v = value;
  if (value < 0 && sections.length > 1) {
    section = sections[1] ?? section;
    v = Math.abs(value);
  } else if (value === 0 && sections.length > 2) {
    section = sections[2] ?? section;
  }
  if (/^general$/i.test(section.trim())) return numberToText(value);
  const percent = section.includes("%");
  if (percent) v = v * 100;
  const decimals = (() => {
    const dot = section.indexOf(".");
    if (dot < 0) return 0;
    const after = /^[0#?]+/.exec(section.slice(dot + 1))?.[0] ?? "";
    return after.length;
  })();
  const thousands = section.includes(",");
  const fixed = v.toFixed(decimals);
  const [intPartRaw, fracPart] = fixed.split(".");
  let intPart = intPartRaw;
  intPart = intPart ?? "0";
  if (thousands) {
    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  }
  // Preserve literal prefix/suffix characters (currency etc.).
  const prefix = /^[^0#.,%]*/.exec(section)?.[0] ?? "";
  const suffix = /[^0#.,%]*$/.exec(section)?.[0] ?? "";
  let body = fracPart !== undefined && decimals > 0 ? `${intPart}.${fracPart}` : intPart;
  if (percent) body += "%";
  const sign = value < 0 && sections.length <= 1 ? "-" : "";
  return `${sign}${prefix}${body}${suffix}`;
}

export const textFunctions: FunctionDef[] = [
  defineFunction({
    name: "CONCAT",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      let out = "";
      for (const a of args) {
        if (a.kind === "range") {
          const e = firstErrorInRange(a);
          if (e) return e;
          out += flattenText(a).join("");
        } else {
          if (a.kind === "error") return a;
          out += textOf(a);
        }
      }
      return str(out);
    },
  }),
  defineFunction({
    name: "CONCATENATE",
    args: [] as const,
    variadic: "value",
    impl: (_c, ...args) => {
      let out = "";
      for (const a of args) {
        if (a.kind === "error") return a;
        out += textOf(a);
      }
      return str(out);
    },
  }),
  defineFunction({
    name: "TEXTJOIN",
    args: ["string", "boolean"] as const,
    variadic: "any",
    impl: (_c, delim, ignoreEmpty, ...args) => {
      const parts: string[] = [];
      for (const a of args) {
        const values = a.kind === "range" ? a.values : [a];
        for (const v of values) {
          if (v.kind === "error") return v;
          const t = textOf(v);
          if (ignoreEmpty && (v.kind === "empty" || t === "")) continue;
          parts.push(t);
        }
      }
      return str(parts.join(delim));
    },
  }),
  defineFunction({
    name: "LEFT",
    args: ["string", "number"] as const,
    minArgs: 1,
    impl: (_c, s, n) => {
      const count = charCount(s, n);
      if (typeof count !== "number") return count;
      return str(s.slice(0, count));
    },
  }),
  defineFunction({
    name: "RIGHT",
    args: ["string", "number"] as const,
    minArgs: 1,
    impl: (_c, s, n) => {
      const count = charCount(s, n);
      if (typeof count !== "number") return count;
      return str(count === 0 ? "" : s.slice(-count));
    },
  }),
  defineFunction({
    name: "MID",
    args: ["string", "number", "number"] as const,
    impl: (_c, s, start, count) => {
      const sc = startAndCount(start, count);
      if (!("st" in sc)) return sc;
      return str(s.slice(sc.st - 1, sc.st - 1 + sc.ct));
    },
  }),
  ...unaryText(),
  defineFunction({
    name: "SUBSTITUTE",
    args: ["string", "string", "string", "number"] as const,
    minArgs: 3,
    impl: (_c, s, oldText, newText, instance) => {
      if (oldText === "") return str(s);
      if (instance === 0) return str(s.split(oldText).join(newText));
      const inst = intArg(instance);
      if (inst < 1) return VALUE_ERR;
      let idx = -1;
      let from = 0;
      for (let k = 0; k < inst; k += 1) {
        idx = s.indexOf(oldText, from);
        if (idx < 0) return str(s);
        from = idx + oldText.length;
      }
      return str(s.slice(0, idx) + newText + s.slice(idx + oldText.length));
    },
  }),
  defineFunction({
    name: "REPLACE",
    args: ["string", "number", "number", "string"] as const,
    impl: (_c, s, start, count, newText) => {
      const sc = startAndCount(start, count);
      if (!("st" in sc)) return sc;
      return str(s.slice(0, sc.st - 1) + newText + s.slice(sc.st - 1 + sc.ct));
    },
  }),
  defineFunction({
    name: "FIND",
    args: ["string", "string", "number"] as const,
    minArgs: 2,
    impl: (_c, find, within, start) => {
      const st = searchStart(within, start);
      if (typeof st !== "number") return st;
      const idx = within.indexOf(find, st - 1);
      return idx < 0 ? VALUE_ERR : num(idx + 1);
    },
  }),
  defineFunction({
    name: "SEARCH",
    args: ["string", "string", "number"] as const,
    minArgs: 2,
    impl: (_c, find, within, start) => {
      const st = searchStart(within, start);
      if (typeof st !== "number") return st;
      let pattern = "";
      for (let i = 0; i < find.length; i += 1) {
        const ch = find[i] ?? "";
        if (ch === "~" && i + 1 < find.length) {
          pattern += (find[i + 1] ?? "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          i += 1;
        } else if (ch === "*") pattern += ".*";
        else if (ch === "?") pattern += ".";
        else pattern += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      }
      const re = new RegExp(pattern, "i");
      const m = re.exec(within.slice(st - 1));
      return m ? num(st + m.index) : VALUE_ERR;
    },
  }),
  defineFunction({
    name: "EXACT",
    args: ["string", "string"] as const,
    impl: (_c, a, b) => ({ kind: "boolean", value: a === b }),
  }),
  defineFunction({
    name: "REPT",
    args: ["string", "number"] as const,
    impl: (_c, s, n) => {
      const count = intArg(n);
      if (count < 0) return VALUE_ERR;
      if (s.length * count > 32767) return VALUE_ERR;
      return str(s.repeat(count));
    },
  }),
  defineFunction({
    name: "CHAR",
    args: ["number"] as const,
    impl: (_c, n) => charFromCode(n, 255, String.fromCharCode),
  }),
  defineFunction({
    name: "UNICHAR",
    args: ["number"] as const,
    impl: (_c, n) => charFromCode(n, 0x10ffff, String.fromCodePoint),
  }),
  defineFunction({
    name: "TEXT",
    args: ["value", "string"] as const,
    impl: (_c, v, mask) => {
      if (v.kind === "error") return v;
      if (v.kind === "number") return str(formatWithMask(v.value, mask));
      if (v.kind === "string") return str(v.value);
      if (v.kind === "boolean") return str(v.value ? "TRUE" : "FALSE");
      return str(formatWithMask(0, mask));
    },
  }),
  defineFunction({
    name: "VALUE",
    args: ["value"] as const,
    impl: (_c, v) => {
      if (v.kind === "number") return v;
      if (v.kind === "string") {
        const n = parseNumberText(v.value);
        return n === undefined ? VALUE_ERR : num(n);
      }
      if (v.kind === "empty") return num(0);
      return VALUE_ERR;
    },
  }),
  defineFunction({
    name: "T",
    args: ["value"] as const,
    impl: (_c, v) => (v.kind === "string" ? v : str("")),
  }),
  defineFunction({
    name: "FIXED",
    args: ["number", "number", "boolean"] as const,
    minArgs: 1,
    impl: (_c, n, decimals, noCommas) => {
      const d = decimals === 0 ? 2 : intArg(decimals);
      let s = n.toFixed(Math.abs(d));
      if (d < 0) {
        const factor = Math.pow(10, -d);
        s = String(Math.round(n / factor) * factor);
      }
      if (!noCommas) s = groupThousands(s);
      return str(s);
    },
  }),
  defineFunction({
    name: "DOLLAR",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, n, decimals) => {
      const d = decimals === 0 ? 2 : intArg(decimals);
      const body = groupThousands(Math.abs(n).toFixed(Math.max(0, d)));
      return str(n < 0 ? `($${body})` : `$${body}`);
    },
  }),
];

export { scalarize, EMPTY };
