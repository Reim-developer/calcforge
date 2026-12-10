/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { broadcastPick, broadcastShape, collectNumbers, flattenValues } from "@/engine/coercion";
import {
  asRange,
  DIV0,
  EMPTY,
  makeRange,
  NA_ERR,
  num,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";
import { compileCriteria, type CriteriaPredicate } from "@/functions/criteria";
import {
  defineFunction,
  defineLazyFunction,
  type EvalContext,
  type FunctionDef,
} from "@/functions/registry";
import type { Node } from "@/parser/ast";

function mean(xs: readonly number[]): number {
  return xs.reduce((a, b) => a + b, 0) / xs.length;
}

function variance(xs: readonly number[], sample: boolean): number {
  const m = mean(xs);
  const ss = xs.reduce((a, b) => a + (b - m) * (b - m), 0);
  return ss / (sample ? xs.length - 1 : xs.length);
}

interface CriteriaInput {
  /** Flattened cells per criteria range (union areas unpadded). */
  readonly ranges: readonly (readonly CellValue[])[];
  /** Raw criteria arguments (scalars or arrays to broadcast). */
  readonly criteria: readonly EvalValue[];
  /** Shape of the first criteria range, for SUMIF resizing. */
  readonly shape: { readonly rows: number; readonly cols: number };
  /** True when any criteria range is a multi-area union. */
  readonly hasAreas: boolean;
}

/** Flatten a range to its cells, dropping union padding. */
function rangeCells(range: RangeValue): CellValue[] {
  if (!range.areas || range.areas.length <= 1) return [...range.values];
  const out: CellValue[] = [];
  for (const area of range.areas) {
    for (let r = 0; r < area.rows; r += 1) {
      for (let c = 0; c < area.cols; c += 1) {
        out.push(range.values[area.offset + r * range.cols + c] ?? EMPTY);
      }
    }
  }
  return out;
}

function criteriaInput(
  ctx: EvalContext,
  args: readonly Node[],
  offset: number,
  end: number = args.length,
): CriteriaInput | CellValue {
  if ((end - offset) % 2 !== 0) return VALUE_ERR;
  const ranges: (readonly CellValue[])[] = [];
  const criteria: EvalValue[] = [];
  let shape: { rows: number; cols: number } | undefined;
  let hasAreas = false;
  for (let i = offset; i + 1 < end; i += 2) {
    const rangeNode = args[i];
    const critNode = args[i + 1];
    if (!rangeNode || !critNode) return VALUE_ERR;
    const rangeEval = ctx.evaluate(rangeNode);
    if (rangeEval.kind === "error") return rangeEval;
    const range: RangeValue = asRange(rangeEval, ctx.originRow, ctx.originCol);
    const cells = rangeCells(range);
    const areas = range.areas !== undefined && range.areas.length > 1;
    if (shape === undefined) {
      shape = { rows: range.rows, cols: range.cols };
    } else if (!areas && !hasAreas && (range.rows !== shape.rows || range.cols !== shape.cols)) {
      // Excel requires equal dimensions, not merely equal sizes.
      return VALUE_ERR;
    } else if (cells.length !== (ranges[0]?.length ?? 0)) {
      return VALUE_ERR;
    }
    hasAreas = hasAreas || areas;
    const critEval = ctx.evaluate(critNode);
    if (critEval.kind === "error") return critEval;
    ranges.push(cells);
    criteria.push(critEval);
  }
  if (shape === undefined || ranges.length === 0) return VALUE_ERR;
  return { ranges, criteria, shape, hasAreas };
}

function matchingIndices(input: CriteriaInput, predicates: readonly CriteriaPredicate[]): number[] {
  const size = input.ranges[0]?.length ?? 0;
  const out: number[] = [];
  for (let i = 0; i < size; i += 1) {
    let ok = true;
    for (let p = 0; p < predicates.length; p += 1) {
      const predicate = predicates[p];
      const v = input.ranges[p]?.[i] ?? EMPTY;
      if (!predicate?.(v)) {
        ok = false;
        break;
      }
    }
    if (ok) out.push(i);
  }
  return out;
}

/**
 * Run a criteria aggregation. Array criteria broadcast element-wise
 * (COUNTIF(range, {">1",">2"}) spills one result per criterion);
 * scalar criteria produce a scalar.
 */
function criteriaAggregate(
  ctx: EvalContext,
  input: CriteriaInput,
  aggregate: (indices: number[]) => CellValue,
): EvalValue {
  const shape = broadcastShape(input.criteria);
  const runAt = (r: number, c: number): CellValue => {
    const predicates: CriteriaPredicate[] = [];
    for (const crit of input.criteria) {
      const picked = broadcastPick(crit, r, c);
      if (picked.kind === "error") return picked;
      predicates.push(compileCriteria(picked));
    }
    return aggregate(matchingIndices(input, predicates));
  };
  if (shape.rows * shape.cols === 1) return runAt(0, 0);
  const values: CellValue[] = [];
  for (let r = 0; r < shape.rows; r += 1) {
    for (let c = 0; c < shape.cols; c += 1) values.push(runAt(r, c));
  }
  return makeRange(shape.rows, shape.cols, values, ctx.originRow, ctx.originCol);
}

/**
 * Cells of a SUMIF/AVERAGEIF sum range aligned to the criteria
 * positions. A reference sum range resizes to the criteria shape
 * from its top-left cell (Excel semantics); an array sum range is
 * indexed positionally, missing positions reading as empty.
 */
function resizedSumCells(
  ctx: EvalContext,
  node: Node,
  input: CriteriaInput,
): readonly CellValue[] | CellValue {
  const ref = ctx.resolveRef(node);
  if (ref && !input.hasAreas) {
    const rect = ctx.readRange(
      ref.sheet,
      ref.startRow,
      ref.startCol,
      ref.startRow + input.shape.rows - 1,
      ref.startCol + input.shape.cols - 1,
    );
    if (rect.kind !== "range") return rect.kind === "lambda" ? VALUE_ERR : rect;
    return rangeCells(rect);
  }
  const evaluated = ctx.evaluate(node);
  if (evaluated.kind === "error") return evaluated;
  return rangeCells(asRange(evaluated, ctx.originRow, ctx.originCol));
}

/**
 * Cells of an IFS sum range: dimensions must match the criteria
 * ranges exactly, otherwise #VALUE!.
 */
function strictSumCells(
  ctx: EvalContext,
  node: Node,
  input: CriteriaInput,
): readonly CellValue[] | CellValue {
  const evaluated = ctx.evaluate(node);
  if (evaluated.kind === "error") return evaluated;
  const range: RangeValue = asRange(evaluated, ctx.originRow, ctx.originCol);
  const cells = rangeCells(range);
  const areas = range.areas !== undefined && range.areas.length > 1;
  if (
    !areas &&
    !input.hasAreas &&
    (range.rows !== input.shape.rows || range.cols !== input.shape.cols)
  ) {
    return VALUE_ERR;
  }
  if (cells.length !== (input.ranges[0]?.length ?? 0)) return VALUE_ERR;
  return cells;
}

function sumAt(cells: readonly CellValue[], indices: readonly number[]): CellValue {
  let total = 0;
  for (const i of indices) {
    const v = cells[i] ?? EMPTY;
    if (v.kind === "error") return v;
    if (v.kind === "number") total += v.value;
  }
  return num(total);
}

function averageAt(cells: readonly CellValue[], indices: readonly number[]): CellValue {
  const xs: number[] = [];
  for (const i of indices) {
    const v = cells[i] ?? EMPTY;
    if (v.kind === "error") return v;
    if (v.kind === "number") xs.push(v.value);
  }
  return xs.length === 0 ? DIV0 : num(mean(xs));
}

function extremeAt(
  cells: readonly CellValue[],
  indices: readonly number[],
  pick: (a: number, b: number) => number,
): CellValue {
  let best: number | undefined;
  for (const i of indices) {
    const v = cells[i] ?? EMPTY;
    if (v.kind === "error") return v;
    if (v.kind === "number") best = best === undefined ? v.value : pick(best, v.value);
  }
  return num(best ?? 0);
}

export const statisticalFunctions: FunctionDef[] = [
  defineLazyFunction({
    name: "SUBTOTAL",
    minArgs: 2,
    impl: (ctx, args) => {
      const codeNode = args[0];
      if (!codeNode) return VALUE_ERR;
      const codeEval = ctx.evaluate(codeNode);
      const codeValue = codeEval.kind === "range" ? (codeEval.values[0] ?? EMPTY) : codeEval;
      if (codeValue.kind === "error") return codeValue;
      if (codeValue.kind !== "number") return VALUE_ERR;
      const code = Math.trunc(codeValue.value);
      const base = code >= 101 && code <= 111 ? code - 100 : code;
      if (base < 1 || base > 11) return VALUE_ERR;
      // Collect values, excluding cells whose formula is a nested
      // SUBTOTAL (Excel's nesting rule). The 1xx codes additionally
      // ignore hidden rows; this engine has no hidden-row model, so
      // they coincide with the base codes.
      const values: CellValue[] = [];
      for (let i = 1; i < args.length; i += 1) {
        const argNode = args[i];
        if (!argNode) continue;
        const ref = ctx.resolveRef(argNode);
        if (ref) {
          for (let r = ref.startRow; r <= ref.endRow; r += 1) {
            for (let c = ref.startCol; c <= ref.endCol; c += 1) {
              const formula = ctx.formulaAt(ref.sheet, r, c);
              if (formula !== undefined && /^\s*SUBTOTAL\s*\(/i.test(formula)) continue;
              const cell = ctx.readRange(ref.sheet, r, c, r, c);
              values.push(
                cell.kind === "range"
                  ? (cell.values[0] ?? EMPTY)
                  : cell.kind === "lambda"
                    ? VALUE_ERR
                    : cell,
              );
            }
          }
        } else {
          const evaluated = ctx.evaluate(argNode);
          if (evaluated.kind === "range") values.push(...evaluated.values);
          else values.push(evaluated.kind === "lambda" ? VALUE_ERR : evaluated);
        }
      }
      if (base === 3) {
        return num(values.filter((v) => v.kind !== "empty").length);
      }
      const xs = collectNumbers([
        asRange(
          {
            kind: "range",
            rows: values.length,
            cols: 1,
            values,
            originRow: 1,
            originCol: 1,
            sheet: undefined,
          },
          1,
          1,
        ),
      ]);
      if (!Array.isArray(xs)) return xs;
      switch (base) {
        case 1:
          return xs.length === 0 ? DIV0 : num(mean(xs));
        case 2:
          return num(xs.length);
        case 4:
          return num(xs.length === 0 ? 0 : Math.max(...xs));
        case 5:
          return num(xs.length === 0 ? 0 : Math.min(...xs));
        case 6:
          return num(xs.reduce((a, b) => a * b, 1));
        case 7:
          return xs.length < 2 ? DIV0 : num(Math.sqrt(variance(xs, true)));
        case 8:
          return xs.length === 0 ? DIV0 : num(Math.sqrt(variance(xs, false)));
        case 9:
          return num(xs.reduce((a, b) => a + b, 0));
        case 10:
          return xs.length < 2 ? DIV0 : num(variance(xs, true));
        case 11:
          return xs.length === 0 ? DIV0 : num(variance(xs, false));
        default:
          return VALUE_ERR;
      }
    },
  }),
  defineFunction({
    name: "AVERAGE",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length === 0 ? DIV0 : num(mean(xs));
    },
  }),
  defineFunction({
    name: "MIN",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return num(xs.length === 0 ? 0 : Math.min(...xs));
    },
  }),
  defineFunction({
    name: "MAX",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return num(xs.length === 0 ? 0 : Math.max(...xs));
    },
  }),
  defineFunction({
    name: "MEDIAN",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      if (xs.length === 0) return DIV0;
      const sorted = [...xs].sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      return num(
        sorted.length % 2 === 1
          ? (sorted[mid] ?? 0)
          : ((sorted[mid - 1] ?? 0) + (sorted[mid] ?? 0)) / 2,
      );
    },
  }),
  defineFunction({
    name: "MODE",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      const counts = new Map<number, number>();
      for (const x of xs) counts.set(x, (counts.get(x) ?? 0) + 1);
      let best: number | undefined;
      let bestCount = 1;
      for (const [v, c] of counts) {
        if (c > bestCount) {
          bestCount = c;
          best = v;
        }
      }
      return best === undefined ? NA_ERR : num(best);
    },
  }),
  defineFunction({
    name: "COUNT",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      let count = 0;
      for (const a of args) {
        if (a.kind === "range") {
          for (const v of a.values) if (v.kind === "number") count += 1;
        } else if (a.kind === "number") count += 1;
        else if (a.kind === "boolean") count += 1;
        else if (a.kind === "string" && a.value.trim() !== "" && !Number.isNaN(Number(a.value)))
          count += 1;
      }
      return num(count);
    },
  }),
  defineFunction({
    name: "COUNTA",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      let count = 0;
      for (const v of flattenValues(args)) {
        if (v.kind !== "empty") count += 1;
      }
      return num(count);
    },
  }),
  defineFunction({
    name: "COUNTBLANK",
    args: ["range"] as const,
    impl: (_c, range) => {
      let count = 0;
      for (const v of range.values) {
        if (v.kind === "empty" || (v.kind === "string" && v.value === "")) count += 1;
      }
      return num(count);
    },
  }),
  defineLazyFunction({
    name: "COUNTIF",
    minArgs: 2,
    maxArgs: 2,
    impl: (ctx, args) => {
      const input = criteriaInput(ctx, args, 0);
      if (!("ranges" in input)) return input;
      return criteriaAggregate(ctx, input, (idx) => num(idx.length));
    },
  }),
  defineLazyFunction({
    name: "COUNTIFS",
    minArgs: 2,
    impl: (ctx, args) => {
      const input = criteriaInput(ctx, args, 0);
      if (!("ranges" in input)) return input;
      return criteriaAggregate(ctx, input, (idx) => num(idx.length));
    },
  }),
  defineLazyFunction({
    name: "SUMIF",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const input = criteriaInput(ctx, args, 0, 2);
      if (!("ranges" in input)) return input;
      const sumNode = args[2];
      const cells = sumNode ? resizedSumCells(ctx, sumNode, input) : input.ranges[0];
      if (cells === undefined) return VALUE_ERR;
      if ("kind" in cells) return cells;
      return criteriaAggregate(ctx, input, (idx) => sumAt(cells, idx));
    },
  }),
  defineLazyFunction({
    name: "SUMIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const sumNode = args[0];
      if (!sumNode) return VALUE_ERR;
      const input = criteriaInput(ctx, args, 1);
      if (!("ranges" in input)) return input;
      const cells = strictSumCells(ctx, sumNode, input);
      if ("kind" in cells) return cells;
      return criteriaAggregate(ctx, input, (idx) => sumAt(cells, idx));
    },
  }),
  defineLazyFunction({
    name: "AVERAGEIF",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const input = criteriaInput(ctx, args, 0, 2);
      if (!("ranges" in input)) return input;
      const avgNode = args[2];
      const cells = avgNode ? resizedSumCells(ctx, avgNode, input) : input.ranges[0];
      if (cells === undefined) return VALUE_ERR;
      if ("kind" in cells) return cells;
      return criteriaAggregate(ctx, input, (idx) => averageAt(cells, idx));
    },
  }),
  defineLazyFunction({
    name: "AVERAGEIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const avgNode = args[0];
      if (!avgNode) return VALUE_ERR;
      const input = criteriaInput(ctx, args, 1);
      if (!("ranges" in input)) return input;
      const cells = strictSumCells(ctx, avgNode, input);
      if ("kind" in cells) return cells;
      return criteriaAggregate(ctx, input, (idx) => averageAt(cells, idx));
    },
  }),
  defineLazyFunction({
    name: "MAXIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const maxNode = args[0];
      if (!maxNode) return VALUE_ERR;
      const input = criteriaInput(ctx, args, 1);
      if (!("ranges" in input)) return input;
      const cells = strictSumCells(ctx, maxNode, input);
      if ("kind" in cells) return cells;
      return criteriaAggregate(ctx, input, (idx) => extremeAt(cells, idx, Math.max));
    },
  }),
  defineLazyFunction({
    name: "MINIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const minNode = args[0];
      if (!minNode) return VALUE_ERR;
      const input = criteriaInput(ctx, args, 1);
      if (!("ranges" in input)) return input;
      const cells = strictSumCells(ctx, minNode, input);
      if ("kind" in cells) return cells;
      return criteriaAggregate(ctx, input, (idx) => extremeAt(cells, idx, Math.min));
    },
  }),
  defineFunction({
    name: "STDEV.S",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length < 2 ? DIV0 : num(Math.sqrt(variance(xs, true)));
    },
  }),
  defineFunction({
    name: "STDEV.P",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length === 0 ? DIV0 : num(Math.sqrt(variance(xs, false)));
    },
  }),
  defineFunction({
    name: "VAR.S",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length < 2 ? DIV0 : num(variance(xs, true));
    },
  }),
  defineFunction({
    name: "VAR.P",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = collectNumbers(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length === 0 ? DIV0 : num(variance(xs, false));
    },
  }),
  defineFunction({
    name: "LARGE",
    args: ["range", "number"] as const,
    impl: (_c, range, k) => {
      const xs: number[] = [];
      for (const v of range.values) {
        if (v.kind === "error") return v;
        if (v.kind === "number") xs.push(v.value);
      }
      const rank = Math.trunc(k);
      if (rank < 1 || rank > xs.length) return { kind: "error", code: "#NUM!" };
      xs.sort((a, b) => b - a);
      return num(xs[rank - 1] ?? 0);
    },
  }),
  defineFunction({
    name: "SMALL",
    args: ["range", "number"] as const,
    impl: (_c, range, k) => {
      const xs: number[] = [];
      for (const v of range.values) {
        if (v.kind === "error") return v;
        if (v.kind === "number") xs.push(v.value);
      }
      const rank = Math.trunc(k);
      if (rank < 1 || rank > xs.length) return { kind: "error", code: "#NUM!" };
      xs.sort((a, b) => a - b);
      return num(xs[rank - 1] ?? 0);
    },
  }),
  defineFunction({
    name: "RANK.EQ",
    args: ["number", "range", "number"] as const,
    minArgs: 2,
    impl: (_c, target, range, order) => {
      const xs: number[] = [];
      for (const v of range.values) {
        if (v.kind === "error") return v;
        if (v.kind === "number") xs.push(v.value);
      }
      if (!xs.includes(target)) return NA_ERR;
      const descending = order === 0;
      const sorted = [...xs].sort((a, b) => (descending ? b - a : a - b));
      return num(sorted.indexOf(target) + 1);
    },
  }),
  defineFunction({
    name: "PERCENTILE.INC",
    args: ["range", "number"] as const,
    impl: (_c, range, k) => {
      const xs: number[] = [];
      for (const v of range.values) {
        if (v.kind === "error") return v;
        if (v.kind === "number") xs.push(v.value);
      }
      if (xs.length === 0 || k < 0 || k > 1) return { kind: "error", code: "#NUM!" };
      xs.sort((a, b) => a - b);
      const pos = k * (xs.length - 1);
      const lo = Math.floor(pos);
      const hi = Math.ceil(pos);
      const frac = pos - lo;
      return num((xs[lo] ?? 0) + frac * ((xs[hi] ?? 0) - (xs[lo] ?? 0)));
    },
  }),
];
