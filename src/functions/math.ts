/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { DIV0, NUM_ERR, num, VALUE_ERR, type CellValue } from "../engine/types.js";
import { defineFunction, type FunctionDef } from "./registry.js";

function finite(n: number): CellValue {
  return Number.isFinite(n) ? num(n) : NUM_ERR;
}

/** Excel ROUND: half away from zero, with binary-representation care. */
export function roundHalfAway(value: number, digits: number): number {
  const factor = Math.pow(10, digits);
  const scaled = value * factor;
  // Excel rounds based on the decimal representation users see; nudge by a
  // relative epsilon so 2.675 (stored as 2.67499999...) rounds to 2.68.
  const nudged = scaled + Math.sign(scaled) * Math.abs(scaled) * 1e-12;
  return (Math.sign(nudged) * Math.round(Math.abs(nudged))) / factor;
}

function truncToward(value: number, digits: number): number {
  const factor = Math.pow(10, digits);
  return Math.trunc(value * factor) / factor;
}

export const mathFunctions: FunctionDef[] = [
  defineFunction({
    name: "SUM",
    args: [] as const,
    variadic: "numbers",
    impl: (_ctx, ...groups) => num(groups.flat().reduce((a, b) => a + b, 0)),
  }),
  defineFunction({
    name: "PRODUCT",
    args: [] as const,
    variadic: "numbers",
    impl: (_ctx, ...groups) => {
      const all = groups.flat();
      return num(all.length === 0 ? 0 : all.reduce((a, b) => a * b, 1));
    },
  }),
  defineFunction({
    name: "SUMPRODUCT",
    args: ["range"] as const,
    variadic: "range",
    impl: (_ctx, first, ...rest) => {
      const ranges = [first, ...rest];
      const size = first.rows * first.cols;
      for (const r of ranges) {
        if (r.rows * r.cols !== size) return VALUE_ERR;
      }
      let total = 0;
      for (let i = 0; i < size; i += 1) {
        let prod = 1;
        for (const r of ranges) {
          const v = r.values[i];
          if (v?.kind === "error") return v;
          prod *= v?.kind === "number" ? v.value : 0;
        }
        total += prod;
      }
      return finite(total);
    },
  }),
  defineFunction({
    name: "SUMSQ",
    args: [] as const,
    variadic: "numbers",
    impl: (_ctx, ...groups) => num(groups.flat().reduce((a, b) => a + b * b, 0)),
  }),
  defineFunction({ name: "ABS", args: ["number"] as const, impl: (_c, n) => num(Math.abs(n)) }),
  defineFunction({ name: "SIGN", args: ["number"] as const, impl: (_c, n) => num(Math.sign(n)) }),
  defineFunction({ name: "INT", args: ["number"] as const, impl: (_c, n) => num(Math.floor(n)) }),
  defineFunction({
    name: "TRUNC",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, n, digits) => num(truncToward(n, Math.trunc(digits))),
  }),
  defineFunction({
    name: "ROUND",
    args: ["number", "number"] as const,
    impl: (_c, n, digits) => finite(roundHalfAway(n, Math.trunc(digits))),
  }),
  defineFunction({
    name: "ROUNDUP",
    args: ["number", "number"] as const,
    impl: (_c, n, digits) => {
      const f = Math.pow(10, Math.trunc(digits));
      return finite((Math.sign(n) * Math.ceil(Math.abs(n) * f)) / f);
    },
  }),
  defineFunction({
    name: "ROUNDDOWN",
    args: ["number", "number"] as const,
    impl: (_c, n, digits) => num(truncToward(n, Math.trunc(digits))),
  }),
  defineFunction({
    name: "MROUND",
    args: ["number", "number"] as const,
    impl: (_c, n, multiple) => {
      if (multiple === 0) return num(0);
      if (Math.sign(n) !== Math.sign(multiple) && n !== 0) return NUM_ERR;
      return finite(roundHalfAway(n / multiple, 0) * multiple);
    },
  }),
  defineFunction({
    name: "CEILING",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, n, significance) => {
      const sig = significance === 0 ? 1 : significance;
      if (n === 0) return num(0);
      if (Math.sign(n) !== Math.sign(sig)) return NUM_ERR;
      return finite(Math.ceil(n / sig) * sig);
    },
  }),
  defineFunction({
    name: "FLOOR",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, n, significance) => {
      const sig = significance === 0 ? 1 : significance;
      if (n === 0) return num(0);
      if (Math.sign(n) !== Math.sign(sig)) return NUM_ERR;
      return finite(Math.floor(n / sig) * sig);
    },
  }),
  defineFunction({
    name: "MOD",
    args: ["number", "number"] as const,
    impl: (_c, n, d) => {
      if (d === 0) return DIV0;
      const r = n - d * Math.floor(n / d);
      return finite(r);
    },
  }),
  defineFunction({
    name: "QUOTIENT",
    args: ["number", "number"] as const,
    impl: (_c, n, d) => (d === 0 ? DIV0 : num(Math.trunc(n / d))),
  }),
  defineFunction({
    name: "POWER",
    args: ["number", "number"] as const,
    impl: (_c, n, p) => {
      if (n === 0 && p < 0) return DIV0;
      return finite(Math.pow(n, p));
    },
  }),
  defineFunction({
    name: "SQRT",
    args: ["number"] as const,
    impl: (_c, n) => (n < 0 ? NUM_ERR : num(Math.sqrt(n))),
  }),
  defineFunction({ name: "EXP", args: ["number"] as const, impl: (_c, n) => finite(Math.exp(n)) }),
  defineFunction({
    name: "LN",
    args: ["number"] as const,
    impl: (_c, n) => (n <= 0 ? NUM_ERR : num(Math.log(n))),
  }),
  defineFunction({
    name: "LOG",
    args: ["number", "number"] as const,
    minArgs: 1,
    impl: (_c, n, base) => {
      const b = base === 0 ? 10 : base;
      if (n <= 0 || b <= 0 || b === 1) return NUM_ERR;
      return finite(Math.log(n) / Math.log(b));
    },
  }),
  defineFunction({
    name: "LOG10",
    args: ["number"] as const,
    impl: (_c, n) => (n <= 0 ? NUM_ERR : num(Math.log10(n))),
  }),
  defineFunction({ name: "PI", args: [] as const, impl: () => num(Math.PI) }),
  defineFunction({
    name: "FACT",
    args: ["number"] as const,
    impl: (_c, n) => {
      const k = Math.trunc(n);
      if (k < 0) return NUM_ERR;
      let r = 1;
      for (let i = 2; i <= k; i += 1) r *= i;
      return finite(r);
    },
  }),
  defineFunction({
    name: "GCD",
    args: [] as const,
    variadic: "numbers",
    impl: (_c, ...groups) => {
      const all = groups.flat().map((x) => Math.abs(Math.trunc(x)));
      if (all.length === 0) return num(0);
      const gcd2 = (a: number, b: number): number => (b === 0 ? a : gcd2(b, a % b));
      return num(all.reduce(gcd2));
    },
  }),
  defineFunction({
    name: "LCM",
    args: [] as const,
    variadic: "numbers",
    impl: (_c, ...groups) => {
      const all = groups.flat().map((x) => Math.abs(Math.trunc(x)));
      if (all.length === 0) return num(0);
      const gcd2 = (a: number, b: number): number => (b === 0 ? a : gcd2(b, a % b));
      return finite(all.reduce((a, b) => (a / gcd2(a, b)) * b));
    },
  }),
  defineFunction({
    name: "EVEN",
    args: ["number"] as const,
    impl: (_c, n) => num(Math.sign(n) * Math.ceil(Math.abs(n) / 2) * 2),
  }),
  defineFunction({
    name: "ODD",
    args: ["number"] as const,
    impl: (_c, n) => {
      const a = Math.ceil(Math.abs(n));
      return num(Math.sign(n || 1) * (a % 2 === 0 ? a + 1 : a));
    },
  }),
  defineFunction({
    name: "SIN",
    args: ["number"] as const,
    impl: (_c, n) => finite(Math.sin(n)),
  }),
  defineFunction({
    name: "COS",
    args: ["number"] as const,
    impl: (_c, n) => finite(Math.cos(n)),
  }),
  defineFunction({
    name: "TAN",
    args: ["number"] as const,
    impl: (_c, n) => finite(Math.tan(n)),
  }),
  defineFunction({
    name: "RAND",
    args: [] as const,
    volatile: true,
    impl: (ctx) => num(ctx.random()),
  }),
  defineFunction({
    name: "RANDBETWEEN",
    args: ["number", "number"] as const,
    volatile: true,
    impl: (ctx, lo, hi) => {
      const a = Math.ceil(lo);
      const b = Math.floor(hi);
      if (a > b) return NUM_ERR;
      return num(a + Math.floor(ctx.random() * (b - a + 1)));
    },
  }),
];
