/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { parseNumberText, scalarize, toBoolean, toNumber, toText } from "@/engine/coercion";
import {
  EMPTY,
  makeRange,
  MAX_MATERIALIZED_CELLS,
  MAX_STRING_LENGTH,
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
import { formatWithMask } from "@/functions/text-format";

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
  const cells =
    value.kind === "range" ? value.values : [value.kind === "lambda" ? VALUE_ERR : value];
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
          if (a.kind === "lambda") return VALUE_ERR;
          out += textOf(a);
        }
        if (out.length > MAX_STRING_LENGTH) return VALUE_ERR;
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
        if (out.length > MAX_STRING_LENGTH) return VALUE_ERR;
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
      let total = 0;
      for (const a of args) {
        const values = a.kind === "range" ? a.values : [a.kind === "lambda" ? VALUE_ERR : a];
        for (const v of values) {
          if (v.kind === "error") return v;
          const t = textOf(v);
          if (ignoreEmpty && (v.kind === "empty" || t === "")) continue;
          total += t.length + delim.length;
          if (total > MAX_STRING_LENGTH) return VALUE_ERR;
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
      const texts =
        textValue.kind === "range"
          ? textValue.values
          : [textValue.kind === "lambda" ? VALUE_ERR : textValue];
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
        if (grids.length * width > MAX_MATERIALIZED_CELLS) return VALUE_ERR;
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
