/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel coercion and comparison semantics.
 *
 * - Arithmetic coerces text-numbers and booleans; empty acts as 0.
 * - Aggregate functions ignore text/booleans inside ranges but coerce
 *   direct scalar arguments.
 * - Comparison ordering: number < text < boolean (FALSE < TRUE); text
 *   comparison is case-insensitive; empty compares equal to 0 and to "".
 */
import { parseDateTimeText } from "@/engine/dates";
import {
  assertNever,
  bool,
  DIV0,
  EMPTY,
  err,
  NA_ERR,
  NUM_ERR,
  num,
  str,
  MAX_STRING_LENGTH,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
} from "@/engine/types";

export function isError(v: CellValue): boolean {
  return v.kind === "error";
}

// The integer and fraction digit runs must not be adjacent
// quantified groups over the same class (\d+\.?\d*): on a long
// digit run with a failing suffix, every split of the run between
// the two groups is retried, which is quadratic in attacker-
// controlled text. Grouping the dot with the fraction run leaves
// each split point failing in O(1).
const NUMBER_TEXT_RE = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

export function parseNumberText(text: string): number | undefined {
  const t = text.trim();
  if (t === "") return undefined;
  let body = t;
  let percent = false;
  if (body.endsWith("%")) {
    percent = true;
    body = body.slice(0, -1).trim();
  }
  // Thousands separators and currency symbols are accepted by Excel.
  body = body.replace(/[$€£¥,]/g, "");
  let negative = false;
  if (body.startsWith("(") && body.endsWith(")")) {
    negative = true;
    body = body.slice(1, -1);
  }
  if (!NUMBER_TEXT_RE.test(body)) return undefined;
  const n = Number(body);
  if (!Number.isFinite(n)) return undefined;
  const signed = negative ? -n : n;
  return percent ? signed / 100 : signed;
}

/** Coerce to number for arithmetic/scalar contexts. */
export function toNumber(v: CellValue): CellValue {
  switch (v.kind) {
    case "number":
      return v;
    case "empty":
      return num(0);
    case "boolean":
      return num(v.value ? 1 : 0);
    case "error":
      return v;
    case "string": {
      const n = parseNumberText(v.value);
      if (n !== undefined) return num(n);
      const d = parseDateTimeText(v.value);
      if (d !== undefined) return num(d);
      return VALUE_ERR;
    }
    default:
      return assertNever(v);
  }
}

export function toNumberOrError(v: CellValue): number | CellValue {
  const n = toNumber(v);
  return n.kind === "number" ? n.value : n;
}

/** General-format number to text, matching Excel's display rounding. */
export function numberToText(n: number): string {
  if (!Number.isFinite(n)) return "#NUM!";
  if (n === 0) return "0";
  const abs = Math.abs(n);
  if (abs >= 1e11 || (abs < 1e-4 && abs > 0)) {
    // Excel general format switches to scientific notation.
    const s = n.toExponential(5).replace(/\.?0+e/, "e");
    const [mantissa, exp] = s.split("e");
    const e = Number(exp);
    return `${mantissa}E${e >= 0 ? "+" : "-"}${String(Math.abs(e)).padStart(2, "0")}`;
  }
  // Round to 11 significant digits like Excel's general format.
  const rounded = Number(n.toPrecision(11));
  let s = String(rounded);
  if (s.includes("e") || s.includes("E")) {
    s = rounded.toFixed(10).replace(/\.?0+$/, "");
  }
  return s;
}

export function toText(v: CellValue): CellValue {
  switch (v.kind) {
    case "string":
      return v;
    case "number":
      return str(numberToText(v.value));
    case "boolean":
      return str(v.value ? "TRUE" : "FALSE");
    case "empty":
      return str("");
    case "error":
      return v;
    default:
      return assertNever(v);
  }
}

export function toBoolean(v: CellValue): CellValue {
  switch (v.kind) {
    case "boolean":
      return v;
    case "number":
      return bool(v.value !== 0);
    case "empty":
      return bool(false);
    case "error":
      return v;
    case "string": {
      const t = v.value.trim().toUpperCase();
      if (t === "TRUE") return bool(true);
      if (t === "FALSE") return bool(false);
      const n = parseNumberText(v.value);
      if (n !== undefined) return bool(n !== 0);
      return VALUE_ERR;
    }
    default:
      return assertNever(v);
  }
}

/** Type rank for Excel comparison ordering: number < text < boolean. */
const TYPE_RANK: Readonly<Record<CellValue["kind"], number>> = {
  number: 0,
  string: 1,
  boolean: 2,
  empty: 0,
  error: 3,
};

function typeRank(v: CellValue): number {
  return TYPE_RANK[v.kind];
}

/**
 * Excel comparison. Returns -1, 0, 1, or an error value.
 * Text compares case-insensitively; numbers never equal text/booleans.
 * Empty equals 0, "", and FALSE depending on the other operand's type.
 */
export function compareValues(a: CellValue, b: CellValue): number | CellValue {
  if (a.kind === "error") return a;
  if (b.kind === "error") return b;
  let x: CellValue = a;
  let y: CellValue = b;
  if (x.kind === "empty" && y.kind === "empty") return 0;
  if (x.kind === "empty") {
    x = y.kind === "string" ? str("") : y.kind === "boolean" ? bool(false) : num(0);
  }
  if (y.kind === "empty") {
    y = x.kind === "string" ? str("") : x.kind === "boolean" ? bool(false) : num(0);
  }
  const ra = typeRank(x);
  const rb = typeRank(y);
  if (ra !== rb) return ra < rb ? -1 : 1;
  switch (x.kind) {
    case "number": {
      const yv = (y as { value: number }).value;
      return x.value < yv ? -1 : x.value > yv ? 1 : 0;
    }
    case "string": {
      const yv = (y as { value: string }).value;
      const xs = x.value.toUpperCase();
      const ys = yv.toUpperCase();
      return xs < ys ? -1 : xs > ys ? 1 : 0;
    }
    case "boolean": {
      const yv = (y as { value: boolean }).value;
      return x.value === yv ? 0 : x.value ? 1 : -1;
    }
    case "empty":
    case "error":
      return 0;
  }
}

export function valuesEqual(a: CellValue, b: CellValue): boolean | CellValue {
  const c = compareValues(a, b);
  if (typeof c !== "number") return c;
  return c === 0;
}

/** Arithmetic operators; each returns a number or an error value. */
const ARITHMETIC_OPS = {
  "+": (a: number, b: number): number | CellValue => a + b,
  "-": (a: number, b: number): number | CellValue => a - b,
  "*": (a: number, b: number): number | CellValue => a * b,
  "/": (a: number, b: number): number | CellValue => (b === 0 ? DIV0 : a / b),
  "^": (a: number, b: number): number | CellValue => (a === 0 && b < 0 ? DIV0 : Math.pow(a, b)),
} as const;

export type ArithmeticOp = keyof typeof ARITHMETIC_OPS;

/** Arithmetic binary operations with Excel semantics. */
export function arithmetic(op: string, a: CellValue, b: CellValue): CellValue {
  if (a.kind === "error") return a;
  if (b.kind === "error") return b;
  const na = toNumberOrError(a);
  if (typeof na !== "number") return na;
  const nb = toNumberOrError(b);
  if (typeof nb !== "number") return nb;
  const fn = ARITHMETIC_OPS[op as ArithmeticOp] as
    ((x: number, y: number) => number | CellValue) | undefined;
  if (!fn) return VALUE_ERR;
  const r = fn(na, nb);
  if (typeof r !== "number") return r;
  if (Number.isNaN(r)) return NUM_ERR;
  if (!Number.isFinite(r)) return NUM_ERR;
  return num(r);
}

export function concatValues(a: CellValue, b: CellValue): CellValue {
  if (a.kind === "error") return a;
  if (b.kind === "error") return b;
  const ta = toText(a);
  if (ta.kind === "error") return ta;
  const tb = toText(b);
  if (tb.kind === "error") return tb;
  const left = (ta as { value: string }).value;
  const right = (tb as { value: string }).value;
  if (left.length + right.length > MAX_STRING_LENGTH) return VALUE_ERR;
  return str(left + right);
}

/** Comparison operators over the {@link compareValues} ordering. */
const COMPARISON_OPS = {
  "=": (c: number): boolean => c === 0,
  "<>": (c: number): boolean => c !== 0,
  "<": (c: number): boolean => c < 0,
  "<=": (c: number): boolean => c <= 0,
  ">": (c: number): boolean => c > 0,
  ">=": (c: number): boolean => c >= 0,
} as const;

export type ComparisonOp = keyof typeof COMPARISON_OPS;

export function compareOp(op: string, a: CellValue, b: CellValue): CellValue {
  const c = compareValues(a, b);
  if (typeof c !== "number") return c;
  const fn = COMPARISON_OPS[op as ComparisonOp] as ((n: number) => boolean) | undefined;
  return fn ? bool(fn(c)) : VALUE_ERR;
}

/**
 * Reduce a range to a scalar via implicit intersection with the formula's
 * origin cell; #VALUE! when the origin does not intersect the range.
 */
export function scalarize(v: EvalValue, originRow: number, originCol: number): CellValue {
  // A lambda has no scalar value: arithmetic on one is #VALUE!.
  if (v.kind === "lambda") return VALUE_ERR;
  if (v.kind !== "range") return v;
  const r = v;
  // A multi-area union has no single scalar value (Excel: #VALUE!).
  if (r.areas && r.areas.length > 1) return VALUE_ERR;
  if (r.rows === 1 && r.cols === 1) return r.values[0] ?? EMPTY;
  const localRow = originRow - r.originRow;
  const localCol = originCol - r.originCol;
  if (r.cols === 1 && localRow >= 0 && localRow < r.rows) {
    return r.values[localRow] ?? EMPTY;
  }
  if (r.rows === 1 && localCol >= 0 && localCol < r.cols) {
    return r.values[localCol] ?? EMPTY;
  }
  if (localRow >= 0 && localRow < r.rows && localCol >= 0 && localCol < r.cols) {
    return r.values[localRow * r.cols + localCol] ?? EMPTY;
  }
  return VALUE_ERR;
}

/** Collect numbers from arguments: ranges ignore text/booleans/empty. */
export function collectNumbers(args: readonly EvalValue[]): number[] | CellValue {
  const out: number[] = [];
  for (const a of args) {
    if (a.kind === "range") {
      for (const v of a.values) {
        if (v.kind === "error") return v;
        if (v.kind === "number") out.push(v.value);
      }
    } else if (a.kind === "error") {
      return a;
    } else if (a.kind === "lambda") {
      return VALUE_ERR;
    } else if (a.kind === "number") {
      out.push(a.value);
    } else if (a.kind === "empty") {
      // Direct empty scalar argument counts as 0 in e.g. SUM(A1) contexts
      // only when it is a literal reference result; Excel SUM ignores
      // empty cells even as direct arguments, so skip.
      continue;
    } else {
      const n = toNumberOrError(a);
      if (typeof n !== "number") return n;
      out.push(n);
    }
  }
  return out;
}

/**
 * Broadcast shape for array operations: each axis takes the maximum
 * length among range operands; a length-1 axis repeats. Positions past
 * a shorter operand's extent yield #N/A via {@link broadcastPick}.
 */
export function broadcastShape(values: readonly EvalValue[]): { rows: number; cols: number } {
  let rows = 1;
  let cols = 1;
  for (const v of values) {
    if (v.kind === "range") {
      rows = Math.max(rows, v.rows);
      cols = Math.max(cols, v.cols);
    }
  }
  return { rows, cols };
}

/** Element of a broadcast operand at (r, c); #N/A past its extent. */
export function broadcastPick(v: EvalValue, r: number, c: number): CellValue {
  if (v.kind === "lambda") return VALUE_ERR;
  if (v.kind !== "range") return v;
  const rr = v.rows === 1 ? 0 : r;
  const cc = v.cols === 1 ? 0 : c;
  if (rr >= v.rows || cc >= v.cols) return NA_ERR;
  return v.values[rr * v.cols + cc] ?? EMPTY;
}

/** Collect values for COUNT/COUNTA style aggregation. */ export function flattenValues(
  args: readonly EvalValue[],
): CellValue[] {
  const out: CellValue[] = [];
  for (const a of args) {
    if (a.kind === "range") out.push(...a.values);
    else if (a.kind === "lambda") out.push(VALUE_ERR);
    else out.push(a);
  }
  return out;
}

export function firstError(values: readonly CellValue[]): CellValue | undefined {
  for (const v of values) if (v.kind === "error") return v;
  return undefined;
}

export { err };
