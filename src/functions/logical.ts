/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { compareValues, scalarize, toBoolean } from "../engine/coercion.js";
import { bool, EMPTY, NA_ERR, VALUE_ERR, type CellValue } from "../engine/types.js";
import { defineFunction, defineLazyFunction, type FunctionDef } from "./registry.js";

function evalScalar(
  ctx: Parameters<Parameters<typeof defineLazyFunction>[0]["impl"]>[0],
  node: Parameters<Parameters<typeof defineLazyFunction>[0]["impl"]>[1][number],
): CellValue {
  return scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol);
}

function toBoolValue(v: CellValue): CellValue {
  return toBoolean(v);
}

export const logicalFunctions: FunctionDef[] = [
  defineLazyFunction({
    name: "IF",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const condNode = args[0];
      if (!condNode) return VALUE_ERR;
      const cond = toBoolValue(evalScalar(ctx, condNode));
      if (cond.kind === "error") return cond;
      if (cond.kind === "boolean" && cond.value) {
        const t = args[1];
        return t ? evalScalar(ctx, t) : VALUE_ERR;
      }
      const f = args[2];
      return f ? evalScalar(ctx, f) : bool(false);
    },
  }),
  defineLazyFunction({
    name: "IFS",
    minArgs: 2,
    impl: (ctx, args) => {
      for (let i = 0; i + 1 < args.length; i += 2) {
        const condNode = args[i];
        const valNode = args[i + 1];
        if (!condNode || !valNode) return VALUE_ERR;
        const cond = toBoolValue(evalScalar(ctx, condNode));
        if (cond.kind === "error") return cond;
        if (cond.kind === "boolean" && cond.value) return evalScalar(ctx, valNode);
      }
      return NA_ERR;
    },
  }),
  defineLazyFunction({
    name: "IFERROR",
    minArgs: 2,
    maxArgs: 2,
    impl: (ctx, args) => {
      const v = args[0] ? evalScalar(ctx, args[0]) : EMPTY;
      if (v.kind === "error") {
        const fb = args[1];
        return fb ? evalScalar(ctx, fb) : VALUE_ERR;
      }
      return v;
    },
  }),
  defineLazyFunction({
    name: "IFNA",
    minArgs: 2,
    maxArgs: 2,
    impl: (ctx, args) => {
      const v = args[0] ? evalScalar(ctx, args[0]) : EMPTY;
      if (v.kind === "error" && v.code === "#N/A") {
        const fb = args[1];
        return fb ? evalScalar(ctx, fb) : VALUE_ERR;
      }
      return v;
    },
  }),
  defineLazyFunction({
    name: "SWITCH",
    minArgs: 3,
    impl: (ctx, args) => {
      const exprNode = args[0];
      if (!exprNode) return VALUE_ERR;
      const expr = evalScalar(ctx, exprNode);
      if (expr.kind === "error") return expr;
      const hasDefault = args.length % 2 === 0;
      const pairsEnd = hasDefault ? args.length - 1 : args.length;
      for (let i = 1; i + 1 < pairsEnd; i += 2) {
        const caseNode = args[i];
        const resultNode = args[i + 1];
        if (!caseNode || !resultNode) return VALUE_ERR;
        const caseVal = evalScalar(ctx, caseNode);
        if (caseVal.kind === "error") return caseVal;
        const cmp = compareValues(expr, caseVal);
        if (typeof cmp !== "number") return cmp;
        if (cmp === 0) return evalScalar(ctx, resultNode);
      }
      if (hasDefault) {
        const d = args[args.length - 1];
        return d ? evalScalar(ctx, d) : VALUE_ERR;
      }
      return NA_ERR;
    },
  }),
  defineLazyFunction({
    name: "CHOOSE",
    minArgs: 2,
    impl: (ctx, args) => {
      const idxNode = args[0];
      if (!idxNode) return VALUE_ERR;
      const idxVal = evalScalar(ctx, idxNode);
      if (idxVal.kind === "error") return idxVal;
      const n = idxVal.kind === "number" ? Math.trunc(idxVal.value) : Number.NaN;
      if (!Number.isFinite(n) || n < 1 || n > args.length - 1) return VALUE_ERR;
      const chosen = args[n];
      return chosen ? evalScalar(ctx, chosen) : VALUE_ERR;
    },
  }),
  defineFunction({
    name: "AND",
    args: [] as const,
    variadic: "any",
    impl: (_ctx, ...args) => {
      let saw = false;
      let result = true;
      for (const a of args) {
        const values = a.kind === "range" ? a.values : [a];
        for (const v of values) {
          if (v.kind === "error") return v;
          if (v.kind === "empty") continue;
          if (a.kind === "range" && v.kind === "string") continue;
          const b = toBoolean(v);
          if (b.kind === "error") return b;
          saw = true;
          if (b.kind === "boolean" && !b.value) result = false;
        }
      }
      if (!saw) return VALUE_ERR;
      return bool(result);
    },
  }),
  defineFunction({
    name: "OR",
    args: [] as const,
    variadic: "any",
    impl: (_ctx, ...args) => {
      let saw = false;
      let result = false;
      for (const a of args) {
        const values = a.kind === "range" ? a.values : [a];
        for (const v of values) {
          if (v.kind === "error") return v;
          if (v.kind === "empty") continue;
          if (a.kind === "range" && v.kind === "string") continue;
          const b = toBoolean(v);
          if (b.kind === "error") return b;
          saw = true;
          if (b.kind === "boolean" && b.value) result = true;
        }
      }
      if (!saw) return VALUE_ERR;
      return bool(result);
    },
  }),
  defineFunction({
    name: "XOR",
    args: [] as const,
    variadic: "any",
    impl: (_ctx, ...args) => {
      let saw = false;
      let count = 0;
      for (const a of args) {
        const values = a.kind === "range" ? a.values : [a];
        for (const v of values) {
          if (v.kind === "error") return v;
          if (v.kind === "empty") continue;
          if (a.kind === "range" && v.kind === "string") continue;
          const b = toBoolean(v);
          if (b.kind === "error") return b;
          saw = true;
          if (b.kind === "boolean" && b.value) count += 1;
        }
      }
      if (!saw) return VALUE_ERR;
      return bool(count % 2 === 1);
    },
  }),
  defineFunction({
    name: "NOT",
    args: ["boolean"] as const,
    impl: (_c, b) => bool(!b),
  }),
  defineFunction({ name: "TRUE", args: [] as const, impl: () => bool(true) }),
  defineFunction({ name: "FALSE", args: [] as const, impl: () => bool(false) }),
  defineFunction({ name: "NA", args: [] as const, impl: () => NA_ERR }),
];
