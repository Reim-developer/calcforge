/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { scalarize } from "@/engine/coercion";
import { bool, CALC_ERR, EMPTY, num, type CellValue } from "@/engine/types";
import { defineFunction, defineLazyFunction, type FunctionDef } from "@/functions/registry";

function evalScalar(
  ctx: Parameters<Parameters<typeof defineLazyFunction>[0]["impl"]>[0],
  node: Parameters<Parameters<typeof defineLazyFunction>[0]["impl"]>[1][number] | undefined,
): CellValue {
  if (!node) return EMPTY;
  return scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol);
}

export const infoFunctions: FunctionDef[] = [
  defineLazyFunction({
    name: "ISERROR",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => bool(evalScalar(ctx, args[0]).kind === "error"),
  }),
  defineLazyFunction({
    name: "ISERR",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const v = evalScalar(ctx, args[0]);
      return bool(v.kind === "error" && v.code !== "#N/A");
    },
  }),
  defineLazyFunction({
    name: "ISNA",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const v = evalScalar(ctx, args[0]);
      return bool(v.kind === "error" && v.code === "#N/A");
    },
  }),
  defineLazyFunction({
    name: "ISNUMBER",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => bool(evalScalar(ctx, args[0]).kind === "number"),
  }),
  defineLazyFunction({
    name: "ISTEXT",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => bool(evalScalar(ctx, args[0]).kind === "string"),
  }),
  defineLazyFunction({
    name: "ISLOGICAL",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => bool(evalScalar(ctx, args[0]).kind === "boolean"),
  }),
  defineLazyFunction({
    name: "ISBLANK",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => bool(evalScalar(ctx, args[0]).kind === "empty"),
  }),
  defineLazyFunction({
    name: "ISREF",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const node = args[0];
      return bool(node !== undefined && ctx.resolveRef(node) !== undefined);
    },
  }),
  defineLazyFunction({
    name: "TYPE",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const node = args[0];
      if (!node) return num(1);
      const v = ctx.evaluate(node);
      if (v.kind === "range") return num(64);
      switch (v.kind) {
        case "number":
          return num(1);
        case "string":
          return num(2);
        case "boolean":
          return num(4);
        case "error":
          return num(16);
        case "lambda":
          return CALC_ERR;
        case "empty":
          return num(1);
        default:
          return num(1);
      }
    },
  }),
  defineFunction({
    name: "N",
    args: ["value"] as const,
    impl: (_c, v) => {
      switch (v.kind) {
        case "number":
          return v;
        case "boolean":
          return num(v.value ? 1 : 0);
        case "error":
          return v;
        case "empty":
        case "string":
          return num(0);
      }
    },
  }),
  defineLazyFunction({
    name: "ERROR.TYPE",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const v = evalScalar(ctx, args[0]);
      if (v.kind !== "error") return NA_VALUE;
      const map: Record<string, number> = {
        "#NULL!": 1,
        "#DIV/0!": 2,
        "#VALUE!": 3,
        "#REF!": 4,
        "#NAME?": 5,
        "#NUM!": 6,
        "#N/A": 7,
      };
      return num(map[v.code] ?? 7);
    },
  }),
  defineFunction({
    name: "ISNONTEXT",
    args: ["value"] as const,
    impl: (_c, v) => bool(v.kind !== "string"),
  }),
];

const NA_VALUE: CellValue = { kind: "error", code: "#N/A" };
