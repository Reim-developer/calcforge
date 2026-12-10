/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Dynamic-array functions: FILTER, SORT, SORTBY, UNIQUE, SEQUENCE,
 * RANDARRAY, TAKE, DROP, HSTACK, VSTACK, TRANSPOSE. Each returns a
 * RangeValue that spills from the formula cell (see the workbook
 * spill rules), or a scalar error value.
 */
import { toBoolean, toNumber } from "@/engine/coercion";
import {
  CALC_ERR,
  EMPTY,
  makeRange,
  NA_ERR,
  num,
  SPILL_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";
import { defineArrayFunction, type EvalContext, type FunctionDef } from "@/functions/registry";

/** Largest array SEQUENCE/RANDARRAY will materialize. */
const MAX_ARRAY_CELLS = 8_388_608;

function at(range: RangeValue, r: number, c: number): CellValue {
  return range.values[r * range.cols + c] ?? EMPTY;
}

function rowOf(range: RangeValue, r: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = 0; c < range.cols; c += 1) out.push(at(range, r, c));
  return out;
}

function colOf(range: RangeValue, c: number): CellValue[] {
  const out: CellValue[] = [];
  for (let r = 0; r < range.rows; r += 1) out.push(at(range, r, c));
  return out;
}

/** Rows of the array, or columns when byCol is set. */
function linesOf(array: RangeValue, byCol: boolean): CellValue[][] {
  const lines: CellValue[][] = [];
  if (byCol) {
    for (let c = 0; c < array.cols; c += 1) lines.push(colOf(array, c));
  } else {
    for (let r = 0; r < array.rows; r += 1) lines.push(rowOf(array, r));
  }
  return lines;
}

/** Reassemble lines (from {@link linesOf}) into a range. */
function rangeFromLines(
  ctx: EvalContext,
  lines: readonly CellValue[][],
  rows: number,
  cols: number,
  byCol: boolean,
): RangeValue {
  const values: CellValue[] = [];
  if (byCol) {
    for (let r = 0; r < rows; r += 1) {
      for (const line of lines) values.push(line[r] ?? EMPTY);
    }
  } else {
    for (const line of lines) values.push(...line);
  }
  return makeRange(rows, cols, values, ctx.originRow, ctx.originCol);
}

interface SortKey {
  readonly direction: 1 | -1;
  readonly keyAt: (lineIndex: number) => CellValue;
}

/** Stable-sort line indices by the given keys, first key dominant. */
function sortIndices(count: number, keys: readonly SortKey[]): number[] {
  const order = Array.from({ length: count }, (_v, i) => i);
  order.sort((a, b) => {
    for (const key of keys) {
      const cmp = compareForSort(key.keyAt(a), key.keyAt(b), key.direction);
      if (cmp !== 0) return cmp;
    }
    return 0;
  });
  return order;
}

/** Equality key with Excel comparison semantics (text case-insensitive). */
function cellKey(v: CellValue): string {
  switch (v.kind) {
    case "number":
      return `n:${v.value === 0 ? 0 : v.value}`;
    case "string":
      return `s:${v.value.toLowerCase()}`;
    case "boolean":
      return `b:${v.value ? 1 : 0}`;
    case "error":
      return `e:${v.code}`;
    case "empty":
      return "n:0";
  }
}

function sortRank(v: CellValue): number {
  switch (v.kind) {
    case "number":
      return 0;
    case "string":
      return 1;
    case "boolean":
      return 2;
    case "error":
      return 3;
    case "empty":
      return 4;
  }
}

/** Ascending Excel sort comparison; blanks sort last in both directions. */
function compareForSort(a: CellValue, b: CellValue, direction: 1 | -1): number {
  const aEmpty = a.kind === "empty";
  const bEmpty = b.kind === "empty";
  if (aEmpty && bEmpty) return 0;
  if (aEmpty) return 1;
  if (bEmpty) return -1;
  const ra = sortRank(a);
  const rb = sortRank(b);
  if (ra !== rb) return direction * (ra - rb);
  let cmp = 0;
  if (a.kind === "number" && b.kind === "number") {
    cmp = a.value < b.value ? -1 : a.value > b.value ? 1 : 0;
  } else if (a.kind === "string" && b.kind === "string") {
    const la = a.value.toLowerCase();
    const lb = b.value.toLowerCase();
    cmp = la < lb ? -1 : la > lb ? 1 : 0;
  } else if (a.kind === "boolean" && b.kind === "boolean") {
    cmp = a.value === b.value ? 0 : a.value ? 1 : -1;
  }
  return direction * cmp;
}

/** Parse an optional argument; EMPTY yields the default. */
function optArg<T>(
  v: EvalValue,
  fallback: T,
  convert: (cell: CellValue) => T | CellValue,
): T | CellValue {
  if (v.kind !== "range" && v.kind === "empty") return fallback;
  if (v.kind === "range") {
    if (v.rows * v.cols !== 1) return VALUE_ERR;
    const first = v.values[0] ?? EMPTY;
    if (first.kind === "empty") return fallback;
    return convert(first);
  }
  if (v.kind === "lambda") return VALUE_ERR;
  return convert(v);
}

function optNumber(v: EvalValue, fallback: number): number | CellValue {
  return optArg(v, fallback, (cell) => {
    const n = toNumber(cell);
    return n.kind === "number" ? n.value : n;
  });
}

function optBoolean(v: EvalValue, fallback: boolean): boolean | CellValue {
  return optArg(v, fallback, (cell) => {
    const b = toBoolean(cell);
    return b.kind === "boolean" ? b.value : b;
  });
}

/** Flatten a scalar-or-array numeric argument to a list. */
function numberList(v: EvalValue): number[] | CellValue {
  const cells = v.kind === "range" ? v.values : [v.kind === "lambda" ? VALUE_ERR : v];
  const out: number[] = [];
  for (const cell of cells) {
    const n = toNumber(cell);
    if (n.kind !== "number") return n;
    out.push(n.value);
  }
  return out;
}

function isError(v: unknown): v is CellValue {
  return typeof v === "object" && v !== null && "kind" in v && v.kind === "error";
}

export const arrayFunctions: FunctionDef[] = [
  defineArrayFunction({
    name: "FILTER",
    args: ["range", "range", "any"] as const,
    minArgs: 2,
    impl: (ctx, array, include, ifEmpty) => {
      const rowMode = include.cols === 1 && include.rows === array.rows;
      const colMode = !rowMode && include.rows === 1 && include.cols === array.cols;
      if (!rowMode && !colMode) return VALUE_ERR;
      const keep: boolean[] = [];
      const vector = rowMode ? colOf(include, 0) : rowOf(include, 0);
      for (const cell of vector) {
        const b = toBoolean(cell);
        if (b.kind !== "boolean") return b;
        keep.push(b.value);
      }
      const values: CellValue[] = [];
      let kept = 0;
      if (rowMode) {
        for (let r = 0; r < array.rows; r += 1) {
          if (!keep[r]) continue;
          kept += 1;
          values.push(...rowOf(array, r));
        }
        if (kept === 0) return filterEmpty(ifEmpty);
        return makeRange(kept, array.cols, values, ctx.originRow, ctx.originCol);
      }
      for (let c = 0; c < array.cols; c += 1) {
        if (keep[c]) kept += 1;
      }
      if (kept === 0) return filterEmpty(ifEmpty);
      for (let r = 0; r < array.rows; r += 1) {
        for (let c = 0; c < array.cols; c += 1) {
          if (keep[c]) values.push(at(array, r, c));
        }
      }
      return makeRange(array.rows, kept, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineArrayFunction({
    name: "SORT",
    args: ["range", "any", "any", "any"] as const,
    minArgs: 1,
    impl: (ctx, array, sortIndex, sortOrder, byColArg) => {
      const byCol = optBoolean(byColArg, false);
      if (isError(byCol)) return byCol;
      const indices = sortIndex.kind === "empty" ? [1] : numberList(sortIndex);
      if (isError(indices)) return indices;
      const orders = sortOrder.kind === "empty" ? [1] : numberList(sortOrder);
      if (isError(orders)) return orders;
      if (indices.length === 0 || orders.length === 0) return VALUE_ERR;
      const keys: { index: number; direction: 1 | -1 }[] = [];
      const limit = byCol ? array.rows : array.cols;
      for (let i = 0; i < indices.length; i += 1) {
        const rawIndex = indices[i] ?? 0;
        const index = Math.trunc(rawIndex);
        if (index < 1 || index > limit) return VALUE_ERR;
        const rawOrder = orders[Math.min(i, orders.length - 1)] ?? 1;
        if (rawOrder !== 1 && rawOrder !== -1) return VALUE_ERR;
        keys.push({ index: index - 1, direction: rawOrder });
      }
      if (orders.length !== 1 && orders.length !== indices.length) return VALUE_ERR;
      const lines = linesOf(array, byCol);
      const order = sortIndices(
        lines.length,
        keys.map((key) => ({
          direction: key.direction,
          keyAt: (i: number) => lines[i]?.[key.index] ?? EMPTY,
        })),
      );
      return rangeFromLines(
        ctx,
        order.map((i) => lines[i] ?? []),
        array.rows,
        array.cols,
        byCol,
      );
    },
  }),
  defineArrayFunction({
    name: "SORTBY",
    args: ["range"] as const,
    variadic: "any",
    minArgs: 2,
    impl: (ctx, array, ...rest) => {
      interface Key {
        readonly values: CellValue[];
        readonly direction: 1 | -1;
      }
      const keys: Key[] = [];
      let rowMode: boolean | undefined;
      for (let i = 0; i < rest.length; i += 2) {
        const byArg = rest[i];
        if (byArg?.kind !== "range") return VALUE_ERR;
        const orderArg = rest[i + 1];
        let direction: 1 | -1 = 1;
        if (orderArg !== undefined) {
          const order = optNumber(orderArg, 1);
          if (isError(order)) return order;
          if (order !== 1 && order !== -1) return VALUE_ERR;
          direction = order;
        }
        const isRowVector = byArg.cols === 1 && byArg.rows === array.rows;
        const isColVector = byArg.rows === 1 && byArg.cols === array.cols;
        if (!isRowVector && !isColVector) return VALUE_ERR;
        const mode = isRowVector;
        if (rowMode === undefined) rowMode = mode;
        else if (rowMode !== mode) return VALUE_ERR;
        keys.push({ values: mode ? colOf(byArg, 0) : rowOf(byArg, 0), direction });
      }
      if (keys.length === 0 || rowMode === undefined) return VALUE_ERR;
      const order = sortIndices(
        rowMode ? array.rows : array.cols,
        keys.map((key) => ({
          direction: key.direction,
          keyAt: (i: number) => key.values[i] ?? EMPTY,
        })),
      );
      const values: CellValue[] = [];
      if (rowMode) {
        for (const r of order) values.push(...rowOf(array, r));
      } else {
        for (let r = 0; r < array.rows; r += 1) {
          for (const c of order) values.push(at(array, r, c));
        }
      }
      return makeRange(array.rows, array.cols, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineArrayFunction({
    name: "UNIQUE",
    args: ["range", "any", "any"] as const,
    minArgs: 1,
    impl: (ctx, array, byColArg, exactlyOnceArg) => {
      const byCol = optBoolean(byColArg, false);
      if (isError(byCol)) return byCol;
      const exactlyOnce = optBoolean(exactlyOnceArg, false);
      if (isError(exactlyOnce)) return exactlyOnce;
      const lines = linesOf(array, byCol);
      const counts = new Map<string, number>();
      const keys = lines.map((line) => line.map(cellKey).join("\u0001"));
      for (const key of keys) counts.set(key, (counts.get(key) ?? 0) + 1);
      const seen = new Set<string>();
      const kept: CellValue[][] = [];
      for (let i = 0; i < lines.length; i += 1) {
        const key = keys[i] ?? "";
        if (exactlyOnce) {
          if (counts.get(key) === 1) kept.push(lines[i] ?? []);
        } else if (!seen.has(key)) {
          seen.add(key);
          kept.push(lines[i] ?? []);
        }
      }
      if (kept.length === 0) return CALC_ERR;
      return byCol
        ? rangeFromLines(ctx, kept, array.rows, kept.length, true)
        : rangeFromLines(ctx, kept, kept.length, array.cols, false);
    },
  }),
  defineArrayFunction({
    name: "SEQUENCE",
    args: ["any", "any", "any", "any"] as const,
    minArgs: 1,
    impl: (ctx, rowsArg, colsArg, startArg, stepArg) => {
      const rows = optNumber(rowsArg, Number.NaN);
      if (isError(rows)) return rows;
      const cols = optNumber(colsArg, 1);
      if (isError(cols)) return cols;
      const start = optNumber(startArg, 1);
      if (isError(start)) return start;
      const step = optNumber(stepArg, 1);
      if (isError(step)) return step;
      const r = Math.trunc(rows);
      const c = Math.trunc(cols);
      if (!Number.isFinite(r) || !Number.isFinite(c) || r < 1 || c < 1) return VALUE_ERR;
      if (r * c > MAX_ARRAY_CELLS) return SPILL_ERR;
      const values: CellValue[] = [];
      for (let i = 0; i < r * c; i += 1) values.push(num(start + i * step));
      return makeRange(r, c, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineArrayFunction({
    name: "RANDARRAY",
    args: ["any", "any", "any", "any", "any"] as const,
    minArgs: 0,
    volatile: true,
    impl: (ctx, rowsArg, colsArg, minArg, maxArg, integerArg) => {
      const rows = optNumber(rowsArg, 1);
      if (isError(rows)) return rows;
      const cols = optNumber(colsArg, 1);
      if (isError(cols)) return cols;
      const min = optNumber(minArg, 0);
      if (isError(min)) return min;
      const max = optNumber(maxArg, 1);
      if (isError(max)) return max;
      const integer = optBoolean(integerArg, false);
      if (isError(integer)) return integer;
      const r = Math.trunc(rows);
      const c = Math.trunc(cols);
      if (!Number.isFinite(r) || !Number.isFinite(c) || r < 1 || c < 1) return VALUE_ERR;
      if (min > max) return VALUE_ERR;
      if (r * c > MAX_ARRAY_CELLS) return SPILL_ERR;
      const lo = integer ? Math.floor(min) : min;
      const hi = integer ? Math.floor(max) : max;
      if (integer && hi < lo) return VALUE_ERR;
      const values: CellValue[] = [];
      for (let i = 0; i < r * c; i += 1) {
        const u = ctx.random();
        values.push(num(integer ? lo + Math.floor(u * (hi - lo + 1)) : lo + u * (hi - lo)));
      }
      return makeRange(r, c, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineArrayFunction({
    name: "TAKE",
    args: ["range", "any", "any"] as const,
    minArgs: 2,
    impl: (ctx, array, rowsArg, colsArg) => {
      const rows = optNumber(rowsArg, Number.NaN);
      if (isError(rows)) return rows;
      const cols = optNumber(colsArg, array.cols);
      if (isError(cols)) return cols;
      const r = Math.trunc(rows);
      const c = Math.trunc(cols);
      if (!Number.isFinite(r) || !Number.isFinite(c) || r === 0 || c === 0) return CALC_ERR;
      const takeRows = Math.min(Math.abs(r), array.rows);
      const takeCols = Math.min(Math.abs(c), array.cols);
      const r0 = r > 0 ? 0 : array.rows - takeRows;
      const c0 = c > 0 ? 0 : array.cols - takeCols;
      const values: CellValue[] = [];
      for (let i = 0; i < takeRows; i += 1) {
        for (let j = 0; j < takeCols; j += 1) values.push(at(array, r0 + i, c0 + j));
      }
      return makeRange(takeRows, takeCols, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineArrayFunction({
    name: "DROP",
    args: ["range", "any", "any"] as const,
    minArgs: 2,
    impl: (ctx, array, rowsArg, colsArg) => {
      const rows = optNumber(rowsArg, Number.NaN);
      if (isError(rows)) return rows;
      const cols = optNumber(colsArg, 0);
      if (isError(cols)) return cols;
      const r = Math.trunc(rows);
      const c = Math.trunc(cols);
      if (!Number.isFinite(r) || !Number.isFinite(c)) return VALUE_ERR;
      const outRows = array.rows - Math.abs(r);
      const outCols = array.cols - Math.abs(c);
      if (outRows <= 0 || outCols <= 0) return CALC_ERR;
      const r0 = r > 0 ? r : 0;
      const c0 = c > 0 ? c : 0;
      const values: CellValue[] = [];
      for (let i = 0; i < outRows; i += 1) {
        for (let j = 0; j < outCols; j += 1) values.push(at(array, r0 + i, c0 + j));
      }
      return makeRange(outRows, outCols, values, ctx.originRow, ctx.originCol);
    },
  }),
  defineArrayFunction({
    name: "HSTACK",
    args: ["range"] as const,
    variadic: "range",
    minArgs: 1,
    impl: (ctx, ...arrays) => stackArrays(ctx, arrays, true),
  }),
  defineArrayFunction({
    name: "VSTACK",
    args: ["range"] as const,
    variadic: "range",
    minArgs: 1,
    impl: (ctx, ...arrays) => stackArrays(ctx, arrays, false),
  }),
  defineArrayFunction({
    name: "TRANSPOSE",
    args: ["range"] as const,
    impl: (ctx, array) => {
      const values: CellValue[] = [];
      for (let c = 0; c < array.cols; c += 1) {
        for (let r = 0; r < array.rows; r += 1) values.push(at(array, r, c));
      }
      return makeRange(array.cols, array.rows, values, ctx.originRow, ctx.originCol);
    },
  }),
];

function filterEmpty(ifEmpty: EvalValue): EvalValue {
  if (ifEmpty.kind === "range") return ifEmpty;
  if (ifEmpty.kind === "empty") return CALC_ERR;
  return ifEmpty;
}

/**
 * Stack arrays along one axis, padding the other axis with #N/A:
 * horizontal stacking aligns rows, vertical stacking aligns columns.
 */
function stackArrays(
  ctx: EvalContext,
  arrays: readonly RangeValue[],
  horizontal: boolean,
): RangeValue {
  const rows = horizontal
    ? Math.max(...arrays.map((a) => a.rows))
    : arrays.reduce((sum, a) => sum + a.rows, 0);
  const cols = horizontal
    ? arrays.reduce((sum, a) => sum + a.cols, 0)
    : Math.max(...arrays.map((a) => a.cols));
  const values: CellValue[] = [];
  if (horizontal) {
    for (let r = 0; r < rows; r += 1) {
      for (const a of arrays) {
        for (let c = 0; c < a.cols; c += 1) {
          values.push(r < a.rows ? at(a, r, c) : NA_ERR);
        }
      }
    }
  } else {
    for (const a of arrays) {
      for (let r = 0; r < a.rows; r += 1) {
        for (let c = 0; c < cols; c += 1) {
          values.push(c < a.cols ? at(a, r, c) : NA_ERR);
        }
      }
    }
  }
  return makeRange(rows, cols, values, ctx.originRow, ctx.originCol);
}
