/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { flattenValues } from "../engine/coercion.js";
import {
  DIV0,
  EMPTY,
  NA_ERR,
  num,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "../engine/types.js";
import { compileCriteria } from "./criteria.js";
import { defineFunction, defineLazyFunction, type FunctionDef } from "./registry.js";

function numbersFrom(args: readonly EvalValue[]): number[] | CellValue {
  const out: number[] = [];
  for (const a of args) {
    if (a.kind === "range") {
      for (const v of a.values) {
        if (v.kind === "error") return v;
        if (v.kind === "number") out.push(v.value);
      }
    } else if (a.kind === "error") return a;
    else if (a.kind === "number") out.push(a.value);
    else if (a.kind === "boolean") out.push(a.value ? 1 : 0);
    else if (a.kind === "string") {
      const n = Number(a.value);
      if (a.value.trim() === "" || Number.isNaN(n)) return VALUE_ERR;
      out.push(n);
    }
  }
  return out;
}

function mean(xs: readonly number[]): number {
  return xs.reduce((a, b) => a + b, 0) / xs.length;
}

function variance(xs: readonly number[], sample: boolean): number {
  const m = mean(xs);
  const ss = xs.reduce((a, b) => a + (b - m) * (b - m), 0);
  return ss / (sample ? xs.length - 1 : xs.length);
}

interface CriteriaPair {
  readonly range: RangeValue;
  readonly predicate: (v: CellValue) => boolean;
}

function criteriaPairs(
  ctx: Parameters<Parameters<typeof defineLazyFunction>[0]["impl"]>[0],
  args: readonly Parameters<Parameters<typeof defineLazyFunction>[0]["impl"]>[1][number][],
  offset: number,
): CriteriaPair[] | CellValue {
  const pairs: CriteriaPair[] = [];
  for (let i = offset; i + 1 < args.length; i += 2) {
    const rangeNode = args[i];
    const critNode = args[i + 1];
    if (!rangeNode || !critNode) return VALUE_ERR;
    const rangeEval = ctx.evaluate(rangeNode);
    if (rangeEval.kind === "error") return rangeEval;
    const range: RangeValue =
      rangeEval.kind === "range"
        ? rangeEval
        : {
            kind: "range",
            rows: 1,
            cols: 1,
            values: [rangeEval],
            originRow: ctx.originRow,
            originCol: ctx.originCol,
            sheet: undefined,
          };
    const critEval = ctx.evaluate(critNode);
    const crit: CellValue = critEval.kind === "range" ? (critEval.values[0] ?? EMPTY) : critEval;
    if (crit.kind === "error") return crit;
    pairs.push({ range, predicate: compileCriteria(crit) });
  }
  return pairs;
}

function matchingIndices(pairs: readonly CriteriaPair[]): number[] | CellValue {
  const first = pairs[0];
  if (!first) return VALUE_ERR;
  const size = first.range.rows * first.range.cols;
  for (const p of pairs) {
    if (p.range.rows * p.range.cols !== size) return VALUE_ERR;
  }
  const out: number[] = [];
  for (let i = 0; i < size; i += 1) {
    let ok = true;
    for (const p of pairs) {
      const v = p.range.values[i] ?? EMPTY;
      if (!p.predicate(v)) {
        ok = false;
        break;
      }
    }
    if (ok) out.push(i);
  }
  return out;
}

export const statisticalFunctions: FunctionDef[] = [
  defineFunction({
    name: "AVERAGE",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length === 0 ? DIV0 : num(mean(xs));
    },
  }),
  defineFunction({
    name: "MIN",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
      if (!Array.isArray(xs)) return xs;
      return num(xs.length === 0 ? 0 : Math.min(...xs));
    },
  }),
  defineFunction({
    name: "MAX",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
      if (!Array.isArray(xs)) return xs;
      return num(xs.length === 0 ? 0 : Math.max(...xs));
    },
  }),
  defineFunction({
    name: "MEDIAN",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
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
      const xs = numbersFrom(args);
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
      const pairs = criteriaPairs(ctx, args, 0);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      return Array.isArray(idx) ? num(idx.length) : idx;
    },
  }),
  defineLazyFunction({
    name: "COUNTIFS",
    minArgs: 2,
    impl: (ctx, args) => {
      const pairs = criteriaPairs(ctx, args, 0);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      return Array.isArray(idx) ? num(idx.length) : idx;
    },
  }),
  defineLazyFunction({
    name: "SUMIF",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const pairs = criteriaPairs(ctx, args, 0);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      if (!Array.isArray(idx)) return idx;
      const sumRangeNode = args[2];
      const first = pairs[0];
      if (!first) return VALUE_ERR;
      let sumRange = first.range;
      if (sumRangeNode) {
        const ev = ctx.evaluate(sumRangeNode);
        if (ev.kind === "error") return ev;
        if (ev.kind === "range") sumRange = ev;
      }
      let total = 0;
      for (const i of idx) {
        const v = sumRange.values[i];
        if (v?.kind === "error") return v;
        if (v?.kind === "number") total += v.value;
      }
      return num(total);
    },
  }),
  defineLazyFunction({
    name: "SUMIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const sumNode = args[0];
      if (!sumNode) return VALUE_ERR;
      const sumEval = ctx.evaluate(sumNode);
      if (sumEval.kind === "error") return sumEval;
      const sumRange: RangeValue =
        sumEval.kind === "range"
          ? sumEval
          : {
              kind: "range",
              rows: 1,
              cols: 1,
              values: [sumEval],
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            };
      const pairs = criteriaPairs(ctx, args, 1);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      if (!Array.isArray(idx)) return idx;
      let total = 0;
      for (const i of idx) {
        const v = sumRange.values[i];
        if (v?.kind === "error") return v;
        if (v?.kind === "number") total += v.value;
      }
      return num(total);
    },
  }),
  defineLazyFunction({
    name: "AVERAGEIF",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const pairs = criteriaPairs(ctx, args, 0);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      if (!Array.isArray(idx)) return idx;
      const avgNode = args[2];
      const first = pairs[0];
      if (!first) return VALUE_ERR;
      let avgRange = first.range;
      if (avgNode) {
        const ev = ctx.evaluate(avgNode);
        if (ev.kind === "error") return ev;
        if (ev.kind === "range") avgRange = ev;
      }
      const xs: number[] = [];
      for (const i of idx) {
        const v = avgRange.values[i];
        if (v?.kind === "error") return v;
        if (v?.kind === "number") xs.push(v.value);
      }
      return xs.length === 0 ? DIV0 : num(mean(xs));
    },
  }),
  defineLazyFunction({
    name: "AVERAGEIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const avgNode = args[0];
      if (!avgNode) return VALUE_ERR;
      const avgEval = ctx.evaluate(avgNode);
      if (avgEval.kind === "error") return avgEval;
      const avgRange: RangeValue =
        avgEval.kind === "range"
          ? avgEval
          : {
              kind: "range",
              rows: 1,
              cols: 1,
              values: [avgEval],
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            };
      const pairs = criteriaPairs(ctx, args, 1);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      if (!Array.isArray(idx)) return idx;
      const xs: number[] = [];
      for (const i of idx) {
        const v = avgRange.values[i];
        if (v?.kind === "error") return v;
        if (v?.kind === "number") xs.push(v.value);
      }
      return xs.length === 0 ? DIV0 : num(mean(xs));
    },
  }),
  defineLazyFunction({
    name: "MAXIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const maxNode = args[0];
      if (!maxNode) return VALUE_ERR;
      const ev = ctx.evaluate(maxNode);
      if (ev.kind === "error") return ev;
      const range: RangeValue =
        ev.kind === "range"
          ? ev
          : {
              kind: "range",
              rows: 1,
              cols: 1,
              values: [ev],
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            };
      const pairs = criteriaPairs(ctx, args, 1);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      if (!Array.isArray(idx)) return idx;
      let best: number | undefined;
      for (const i of idx) {
        const v = range.values[i];
        if (v?.kind === "number") best = best === undefined ? v.value : Math.max(best, v.value);
      }
      return num(best ?? 0);
    },
  }),
  defineLazyFunction({
    name: "MINIFS",
    minArgs: 3,
    impl: (ctx, args) => {
      const minNode = args[0];
      if (!minNode) return VALUE_ERR;
      const ev = ctx.evaluate(minNode);
      if (ev.kind === "error") return ev;
      const range: RangeValue =
        ev.kind === "range"
          ? ev
          : {
              kind: "range",
              rows: 1,
              cols: 1,
              values: [ev],
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            };
      const pairs = criteriaPairs(ctx, args, 1);
      if (!Array.isArray(pairs)) return pairs;
      const idx = matchingIndices(pairs);
      if (!Array.isArray(idx)) return idx;
      let best: number | undefined;
      for (const i of idx) {
        const v = range.values[i];
        if (v?.kind === "number") best = best === undefined ? v.value : Math.min(best, v.value);
      }
      return num(best ?? 0);
    },
  }),
  defineFunction({
    name: "STDEV.S",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length < 2 ? DIV0 : num(Math.sqrt(variance(xs, true)));
    },
  }),
  defineFunction({
    name: "STDEV.P",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length === 0 ? DIV0 : num(Math.sqrt(variance(xs, false)));
    },
  }),
  defineFunction({
    name: "VAR.S",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
      if (!Array.isArray(xs)) return xs;
      return xs.length < 2 ? DIV0 : num(variance(xs, true));
    },
  }),
  defineFunction({
    name: "VAR.P",
    args: [] as const,
    variadic: "any",
    impl: (_c, ...args) => {
      const xs = numbersFrom(args);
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
