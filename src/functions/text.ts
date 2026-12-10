/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import {
  numberToText,
  parseNumberText,
  scalarize,
  toBoolean,
  toNumber,
  toText,
} from "@/engine/coercion";
import { serialToHms, serialToYmd } from "@/engine/dates";
import {
  EMPTY,
  makeRange,
  NA_ERR,
  num,
  str,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";
import type { Node } from "@/parser/ast";
import {
  defineFunction,
  defineLazyFunction,
  type EvalContext,
  type FunctionDef,
} from "@/functions/registry";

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

/**
 * Delimiter list from a scalar or array argument. A missing
 * argument yields no delimiters; an explicit empty string is a
 * delimiter that matches at every position.
 */
function delimiterList(ctx: EvalContext, node: Node | undefined): string[] | CellValue {
  if (!node || node.type === "missing") return [];
  const value = ctx.evaluate(node);
  if (value.kind === "error") return value;
  const cells = value.kind === "range" ? value.values : [value];
  const out: string[] = [];
  for (const cell of cells) {
    if (cell.kind === "error") return cell;
    out.push(textOf(cell));
  }
  return out;
}

/** A 0/1 mode argument; undefined when invalid. */
function binaryMode(ctx: EvalContext, node: Node | undefined): number | undefined {
  if (!node || node.type === "missing") return 0;
  const v = toNumber(scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol));
  if (v.kind !== "number") return undefined;
  const mode = Math.trunc(v.value);
  return mode === 0 || mode === 1 ? mode : undefined;
}

interface DelimiterHit {
  readonly start: number;
  readonly length: number;
}

/**
 * Non-overlapping delimiter occurrences in text order. At one
 * position the first matching delimiter in list order wins,
 * except that TEXTSPLIT prefers the longest match so a longer
 * delimiter is not shadowed by its own prefix.
 */
function findOccurrences(
  text: string,
  delimiters: readonly string[],
  caseInsensitive: boolean,
  longestWins: boolean,
): DelimiterHit[] {
  const haystack = caseInsensitive ? text.toLowerCase() : text;
  const needles = delimiters.map((d) => (caseInsensitive ? d.toLowerCase() : d));
  const hits: DelimiterHit[] = [];
  let pos = 0;
  while (pos <= text.length) {
    let best: DelimiterHit | undefined;
    for (const needle of needles) {
      if (needle === "") {
        best ??= { start: pos, length: 0 };
        continue;
      }
      const at = haystack.indexOf(needle, pos);
      if (at < 0) continue;
      if (
        !best ||
        at < best.start ||
        (at === best.start && longestWins && needle.length > best.length)
      ) {
        best = { start: at, length: needle.length };
      }
    }
    if (!best) break;
    hits.push(best);
    pos = best.start + Math.max(best.length, 1);
  }
  return hits;
}

/** Split one string by a delimiter list (empty list: no split). */
function splitBy(text: string, delimiters: readonly string[], caseInsensitive: boolean): string[] {
  if (delimiters.length === 0) return [text];
  if (delimiters.every((d) => d === "")) {
    // Character split counts UTF-16 code units, matching the
    // length semantics of the other text functions.
    const chars: string[] = [];
    for (let i = 0; i < text.length; i += 1) chars.push(text.charAt(i));
    return chars;
  }
  const hits = findOccurrences(text, delimiters, caseInsensitive, true);
  const parts: string[] = [];
  let start = 0;
  for (const hit of hits) {
    parts.push(text.slice(start, hit.start));
    start = hit.start + hit.length;
  }
  parts.push(text.slice(start));
  return parts;
}

function splitText(
  text: string,
  colDelims: readonly string[],
  rowDelims: readonly string[],
  ignoreEmpty: boolean,
  caseInsensitive: boolean,
  pad: CellValue,
): CellValue[][] {
  if (text === "") return [[str("")]];
  const rowTexts = splitBy(text, rowDelims, caseInsensitive);
  let grid = rowTexts.map((row) => splitBy(row, colDelims, caseInsensitive));
  if (ignoreEmpty) {
    grid = grid.map((row) => row.filter((cell) => cell !== "")).filter((row) => row.length > 0);
    if (grid.length === 0) grid = [[""]];
  }
  const width = Math.max(1, ...grid.map((row) => row.length));
  return grid.map((row) => {
    const cells: CellValue[] = row.map((cell) => str(cell));
    while (cells.length < width) cells.push(pad);
    return cells;
  });
}

function textBeforeAfter(before: boolean, ctx: EvalContext, args: readonly Node[]): EvalValue {
  const [textNode, delimNode, instanceNode, matchModeNode, matchEndNode, ifNotFoundNode] = args;
  if (!textNode || !delimNode) return VALUE_ERR;
  const delimiters = delimiterList(ctx, delimNode);
  if (!Array.isArray(delimiters)) return delimiters;
  if (delimiters.length === 0) return VALUE_ERR;
  let instance = 1;
  if (instanceNode && instanceNode.type !== "missing") {
    const v = toNumber(scalarize(ctx.evaluate(instanceNode), ctx.originRow, ctx.originCol));
    if (v.kind !== "number") return v.kind === "error" ? v : VALUE_ERR;
    instance = Math.trunc(v.value);
    if (instance === 0) return VALUE_ERR;
  }
  const matchMode = binaryMode(ctx, matchModeNode);
  const matchEnd = binaryMode(ctx, matchEndNode);
  if (matchMode === undefined || matchEnd === undefined) return VALUE_ERR;
  const one = (cell: CellValue): CellValue => {
    if (cell.kind === "error") return cell;
    const text = textOf(cell);
    const hits = findOccurrences(text, delimiters, matchMode === 1, false);
    const index = instance > 0 ? instance - 1 : hits.length + instance;
    const hit = hits[index];
    if (!hit) {
      if (matchEnd === 1) return str(before ? text : "");
      if (ifNotFoundNode && ifNotFoundNode.type !== "missing") {
        return scalarize(ctx.evaluate(ifNotFoundNode), ctx.originRow, ctx.originCol);
      }
      return NA_ERR;
    }
    return str(before ? text.slice(0, hit.start) : text.slice(hit.start + hit.length));
  };
  const textValue = ctx.evaluate(textNode);
  if (textValue.kind === "error") return textValue;
  if (textValue.kind !== "range" || textValue.rows * textValue.cols === 1) {
    return one(scalarize(textValue, ctx.originRow, ctx.originCol));
  }
  return makeRange(
    textValue.rows,
    textValue.cols,
    textValue.values.map(one),
    ctx.originRow,
    ctx.originCol,
  );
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

const MONTH_NAMES = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];
const WEEKDAY_NAMES = [
  "Sunday",
  "Monday",
  "Tuesday",
  "Wednesday",
  "Thursday",
  "Friday",
  "Saturday",
];

/**
 * Excel number-format support for TEXT(): date/time codes (including
 * month and weekday names, AM/PM, and elapsed [h]/[m]/[s]),
 * fraction formats, digit placeholders (0, #, ?), grouping, percent,
 * quoted literals, and positive;negative;zero sections.
 */
export function formatWithMask(value: number, mask: string): string {
  const sections = splitSections(mask);
  let section = sections[0] ?? "General";
  let v = value;
  if (value < 0 && sections.length > 1) {
    section = sections[1] ?? section;
    v = Math.abs(value);
  } else if (value === 0 && sections.length > 2) {
    section = sections[2] ?? section;
  }
  if (/^general$/i.test(section.trim())) return numberToText(value);
  const sign = value < 0 && sections.length <= 1 ? "-" : "";
  if (isDateTimeSection(section)) return sign + formatDateTime(v, section);
  return sign + formatNumeric(v, section);
}

/** Split a format into sections on ";" outside quoted literals. */
function splitSections(mask: string): string[] {
  const sections: string[] = [];
  let current = "";
  let quoted = false;
  for (const ch of mask) {
    if (ch === '"') quoted = !quoted;
    if (ch === ";" && !quoted) {
      sections.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  sections.push(current);
  return sections;
}

/** Remove quoted literals and bracketed color codes for code detection. */
function stripLiterals(section: string): string {
  return section
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[(red|blue|green|black|white|yellow|magenta|cyan)\]/gi, "");
}

function isDateTimeSection(section: string): boolean {
  const codes = stripLiterals(section).toLowerCase();
  return /y|d|h|s|am\/pm/.test(codes) || /mmmm|mmm|dddd|ddd/.test(codes);
}

function formatDateTime(value: number, section: string): string {
  // Serials below 1 are time-only; Excel renders their date parts
  // against day 0 (1899-12-31).
  const ymd = serialToYmd(value) ?? { year: 1900, month: 1, day: 0 };
  const hms = serialToHms(value);
  const elapsedHours = Math.floor(value * 24);
  const elapsedMinutes = Math.floor(value * 1440);
  const weekday = WEEKDAY_NAMES[(((Math.floor(value) - 1) % 7) + 7) % 7] ?? "";
  const monthName = MONTH_NAMES[ymd.month - 1] ?? "";
  const hasAmPm = /am\/pm/i.test(stripLiterals(section));
  const hour12 = hms.hour % 12 === 0 ? 12 : hms.hour % 12;

  // Tokenize into literal runs and code runs (longest codes first).
  type Tok = { kind: "lit"; text: string } | { kind: "code"; code: string };
  const tokens: Tok[] = [];
  let i = 0;
  while (i < section.length) {
    const ch = section[i] ?? "";
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      tokens.push({ kind: "lit", text: section.slice(i + 1, stop) });
      i = stop + 1;
      continue;
    }
    if (ch === "\\") {
      tokens.push({ kind: "lit", text: section[i + 1] ?? "" });
      i += 2;
      continue;
    }
    const rest = section.slice(i);
    const codeMatch =
      /^(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|am\/pm|\[h\]|\[m\]|\[s\])/i.exec(rest);
    if (codeMatch) {
      tokens.push({ kind: "code", code: (codeMatch[1] ?? "").toLowerCase() });
      i += (codeMatch[1] ?? "").length;
      continue;
    }
    tokens.push({ kind: "lit", text: ch });
    i += 1;
  }
  // m/mm means minutes when adjacent to h or s codes.
  const codeAt = (idx: number): string | undefined => {
    const t = tokens[idx];
    return t?.kind === "code" ? t.code : undefined;
  };
  let out = "";
  tokens.forEach((tok, idx) => {
    if (tok.kind === "lit") {
      out += tok.text;
      return;
    }
    const prev = codeAt(idx - 1) ?? codeAt(idx - 2);
    const next = codeAt(idx + 1) ?? codeAt(idx + 2);
    const isMinute =
      (tok.code === "m" || tok.code === "mm") &&
      (prev === "h" ||
        prev === "hh" ||
        prev === "[h]" ||
        next === "s" ||
        next === "ss" ||
        next === "[s]");
    switch (tok.code) {
      case "yyyy":
        out += String(ymd.year);
        break;
      case "yy":
        out += String(ymd.year % 100).padStart(2, "0");
        break;
      case "mmmm":
        out += monthName;
        break;
      case "mmm":
        out += monthName.slice(0, 3);
        break;
      case "mm":
        out += String(isMinute ? hms.minute : ymd.month).padStart(2, "0");
        break;
      case "m":
        out += String(isMinute ? hms.minute : ymd.month);
        break;
      case "dddd":
        out += weekday;
        break;
      case "ddd":
        out += weekday.slice(0, 3);
        break;
      case "dd":
        out += String(ymd.day).padStart(2, "0");
        break;
      case "d":
        out += String(ymd.day);
        break;
      case "hh":
        out += String(hasAmPm ? hour12 : hms.hour).padStart(2, "0");
        break;
      case "h":
        out += String(hasAmPm ? hour12 : hms.hour);
        break;
      case "ss":
        out += String(hms.second).padStart(2, "0");
        break;
      case "s":
        out += String(hms.second);
        break;
      case "am/pm":
        out += hms.hour < 12 ? "AM" : "PM";
        break;
      case "[h]":
        out += String(elapsedHours);
        break;
      case "[m]":
        out += String(elapsedMinutes);
        break;
      case "[s]":
        out += String(Math.floor(value * 86400));
        break;
      default:
        break;
    }
  });
  return out;
}
function formatNumeric(value: number, section: string): string {
  const codes = stripLiterals(section);
  if (codes.includes("/")) {
    const fraction = formatFraction(value, section);
    if (fraction !== undefined) return fraction;
  }
  const percent = codes.includes("%");
  return formatNumericCore(percent ? value * 100 : value, section, percent);
}

/** Map an index in the literal-stripped section back to the raw section. */
function indexInSection(section: string, strippedIndex: number): number {
  let stripped = 0;
  let i = 0;
  while (i < section.length) {
    const ch = section[i] ?? "";
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      i = end < 0 ? section.length : end + 1;
      continue;
    }
    if (ch === "\\") {
      i += 2;
      continue;
    }
    if (ch === "[") {
      const color = /^\[(red|blue|green|black|white|yellow|magenta|cyan)\]/i.exec(section.slice(i));
      if (color) {
        i += color[0].length;
        continue;
      }
    }
    if (stripped === strippedIndex) return i;
    stripped += 1;
    i += 1;
  }
  return i;
}

function unquote(text: string): string {
  return text
    .replace(/"([^"]*)"/g, "$1")
    .replace(/\\(.)/g, "$1")
    .replace(/\[(red|blue|green|black|white|yellow|magenta|cyan)\]/gi, "");
}

function formatNumericCore(v: number, section: string, percent: boolean): string {
  const codes = stripLiterals(section);
  const coreMatch = /[0#?][0#?,.]*[0#?]|[0#?]/.exec(codes);
  if (!coreMatch) return unquote(section);
  const core = coreMatch[0];
  const coreStart = indexInSection(section, coreMatch.index);
  const coreEnd = indexInSection(section, coreMatch.index + core.length);
  const prefix = unquote(section.slice(0, coreStart));
  const suffix = unquote(section.slice(coreEnd)).replace("%", "");
  const dot = core.indexOf(".");
  const intPattern = dot < 0 ? core : core.slice(0, dot);
  const fracPattern = dot < 0 ? "" : core.slice(dot + 1);
  const thousands = intPattern.includes(",");
  const decimals = fracPattern.length;
  const fixed = v.toFixed(decimals);
  const [intRaw = "0", fracRaw = ""] = fixed.split(".");
  // Integer part: 0 forces digits, ? pads with spaces, # shows none.
  const intDigits = intPattern.replace(/,/g, "");
  let intPart = intRaw.replace(/^0+(?=\d)/, "");
  if (intPart === "0" && !intDigits.includes("0") && !intDigits.includes("?")) intPart = "";
  const zeroPad = (intDigits.match(/0/g) ?? []).length;
  const spacePad = (intDigits.match(/\?/g) ?? []).length;
  if (intPart.length < zeroPad) intPart = intPart.padStart(zeroPad, "0");
  if (thousands && intPart !== "") {
    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  }
  if (intPart.length < zeroPad + spacePad) intPart = intPart.padStart(zeroPad + spacePad, " ");
  // Fraction part: 0 forces digits, ? pads trailing zeros as spaces,
  // # drops trailing zeros.
  let fracPart = "";
  for (let i = 0; i < decimals; i += 1) {
    const digit = fracRaw[i] ?? "0";
    const ph = fracPattern[i] ?? "#";
    if (digit !== "0" || ph === "0") fracPart += digit;
    else if (ph === "?") fracPart += " ";
    else break;
  }
  const body =
    decimals > 0 && (fracPart !== "" || fracPattern.includes("0"))
      ? `${intPart}.${fracPart}`
      : intPart;
  return `${prefix}${body}${percent ? "%" : ""}${suffix}`;
}

function formatFraction(value: number, section: string): string | undefined {
  const codes = stripLiterals(section);
  const m = /([0#?]+)?\s*([0#?]+)\/([0#?]+|[0-9]+)/.exec(codes);
  if (!m) return undefined;
  const intPattern = m[1];
  const numPattern = m[2] ?? "?";
  const denPattern = m[3] ?? "?";
  const fixedDen = /^[0-9]+$/.test(denPattern) ? Number.parseInt(denPattern, 10) : undefined;
  const maxDen = fixedDen ?? 10 ** denPattern.length - 1;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  let whole = intPattern !== undefined ? Math.floor(abs) : 0;
  const frac = abs - whole;
  // Best rational approximation with denominator <= maxDen.
  let bestNum = 0;
  let bestDen = 1;
  let bestErr = Number.POSITIVE_INFINITY;
  const dens =
    fixedDen !== undefined ? [fixedDen] : Array.from({ length: maxDen }, (_v, i) => i + 1);
  for (const den of dens) {
    const num = Math.round(frac * den);
    const err = Math.abs(frac - num / den);
    if (err < bestErr) {
      bestErr = err;
      bestNum = num;
      bestDen = den;
    }
  }
  if (bestNum === bestDen && bestDen !== 0) {
    whole += 1;
    bestNum = 0;
  }
  const pad = (n: number, pattern: string): string => {
    const s = String(n);
    if (pattern.includes("0")) return s.padStart(pattern.length, "0");
    if (pattern.includes("?")) return s.padStart(pattern.length, " ");
    return s;
  };
  const parts: string[] = [];
  if (intPattern !== undefined && (whole !== 0 || bestNum === 0)) {
    parts.push(pad(whole, intPattern));
  }
  if (bestNum !== 0) {
    const denText = pad(bestDen, denPattern);
    // Excel aligns the numerator to the denominator width when the
    // numerator pattern uses ? placeholders.
    const numText = numPattern.includes("?")
      ? String(bestNum).padStart(denText.length, " ")
      : pad(bestNum, numPattern);
    parts.push(`${numText}/${denText}`);
  }
  if (parts.length === 0) parts.push("0");
  return sign + parts.join(" ");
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
  defineLazyFunction({
    name: "TEXTSPLIT",
    minArgs: 2,
    maxArgs: 6,
    impl: (ctx, args) => {
      const [textNode, colNode, rowNode, ignoreNode, matchModeNode, padNode] = args;
      if (!textNode || !colNode) return VALUE_ERR;
      const colDelims = delimiterList(ctx, colNode);
      if (!Array.isArray(colDelims)) return colDelims;
      const rowDelims = delimiterList(ctx, rowNode);
      if (!Array.isArray(rowDelims)) return rowDelims;
      if (colDelims.length === 0 && rowDelims.length === 0) return VALUE_ERR;
      let ignoreEmpty = false;
      if (ignoreNode && ignoreNode.type !== "missing") {
        const v = toBoolean(scalarize(ctx.evaluate(ignoreNode), ctx.originRow, ctx.originCol));
        if (v.kind !== "boolean") return v.kind === "error" ? v : VALUE_ERR;
        ignoreEmpty = v.value;
      }
      const matchMode = binaryMode(ctx, matchModeNode);
      if (matchMode === undefined) return VALUE_ERR;
      const pad: CellValue =
        padNode && padNode.type !== "missing"
          ? scalarize(ctx.evaluate(padNode), ctx.originRow, ctx.originCol)
          : NA_ERR;
      const textValue = ctx.evaluate(textNode);
      if (textValue.kind === "error") return textValue;
      const texts = textValue.kind === "range" ? textValue.values : [textValue];
      const grids: CellValue[][] = [];
      let width = 1;
      for (const cell of texts) {
        if (cell.kind === "error") return cell;
        const grid = splitText(
          textOf(cell),
          colDelims,
          rowDelims,
          ignoreEmpty,
          matchMode === 1,
          pad,
        );
        width = Math.max(width, grid[0]?.length ?? 1);
        grids.push(...grid);
      }
      const values: CellValue[] = [];
      for (const row of grids) {
        values.push(...row);
        while (values.length % width !== 0) values.push(pad);
      }
      return makeRange(grids.length, width, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineLazyFunction({
    name: "TEXTBEFORE",
    minArgs: 2,
    maxArgs: 6,
    impl: (ctx, args) => textBeforeAfter(true, ctx, args),
  }),
  defineLazyFunction({
    name: "TEXTAFTER",
    minArgs: 2,
    maxArgs: 6,
    impl: (ctx, args) => textBeforeAfter(false, ctx, args),
  }),
];

export { scalarize, EMPTY };
