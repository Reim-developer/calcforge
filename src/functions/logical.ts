/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import {
  broadcastPick,
  broadcastShape,
  compareValues,
  scalarize,
  toBoolean,
} from "../engine/coercion";
import {
  bool,
  EMPTY,
  NA_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "../engine/types";
import { defineFunction, defineLazyFunction, type EvalContext, type FunctionDef } from "./registry";

function evalScalar(ctx: EvalContext, node: Parameters<EvalContext["evaluate"]>[0]): CellValue {
  return scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol);
}

function isArray(v: EvalValue): boolean {
  return v.kind === "range" && v.rows * v.cols > 1;
}

function makeRange(ctx: EvalContext, rows: number, cols: number, values: CellValue[]): RangeValue {
  return {
    kind: "range",
    rows,
    cols,
    values,
    originRow: ctx.originRow,
    originCol: ctx.originCol,
    sheet: undefined,
  };
}

/**
 * Element-wise evaluation over broadcast operands: pick receives the
 * broadcast elements in operand order and returns the result element.
 */
function broadcastMap(
  ctx: EvalContext,
  operands: readonly EvalValue[],
  pick: (elements: readonly CellValue[]) => CellValue,
): RangeValue {
  const { rows, cols } = broadcastShape(operands);
  const values: CellValue[] = [];
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) {
      values.push(pick(operands.map((v) => broadcastPick(v, r, c))));
    }
  }
  return makeRange(ctx, rows, cols, values);
}

export const logicalFunctions: FunctionDef[] = [
  defineLazyFunction({
    name: "IF",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const condNode = args[0];
      if (!condNode) return VALUE_ERR;
      const condEval = ctx.evaluate(condNode);
      const trueNode = args[1];
      const falseNode = args[2];
      if (!isArray(condEval)) {
        const cond = toBoolean(scalarize(condEval, ctx.originRow, ctx.originCol));
        if (cond.kind === "error") return cond;
        if (cond.kind === "boolean" && cond.value) {
          return trueNode ? evalScalar(ctx, trueNode) : VALUE_ERR;
        }
        return falseNode ? evalScalar(ctx, falseNode) : bool(false);
      }
      const trueEval: EvalValue = trueNode ? ctx.evaluate(trueNode) : VALUE_ERR;
      const falseEval: EvalValue = falseNode ? ctx.evaluate(falseNode) : bool(false);
      return broadcastMap(ctx, [condEval, trueEval, falseEval], ([cond, t, f]) => {
        const b = toBoolean(cond ?? EMPTY);
        if (b.kind !== "boolean") return b;
        return b.value ? (t ?? EMPTY) : (f ?? EMPTY);
      });
    },
  }),
  defineLazyFunction({
    name: "IFS",
    minArgs: 2,
    impl: (ctx, args) => {
      const pairs: { cond: EvalValue; value: EvalValue }[] = [];
      let anyArray = false;
      for (let i = 0; i + 1 < args.length; i += 2) {
        const condNode = args[i];
        const valNode = args[i + 1];
        if (!condNode || !valNode) return VALUE_ERR;
        const cond = ctx.evaluate(condNode);
        const value = ctx.evaluate(valNode);
        if (isArray(cond) || isArray(value)) anyArray = true;
        pairs.push({ cond, value });
      }
      if (!anyArray) {
        for (const pair of pairs) {
          const cond = toBoolean(scalarize(pair.cond, ctx.originRow, ctx.originCol));
          if (cond.kind === "error") return cond;
          if (cond.kind === "boolean" && cond.value) {
            return scalarize(pair.value, ctx.originRow, ctx.originCol);
          }
        }
        return NA_ERR;
      }
      const operands: EvalValue[] = [];
      for (const pair of pairs) operands.push(pair.cond, pair.value);
      return broadcastMap(ctx, operands, (elements) => {
        for (let i = 0; i < pairs.length; i += 1) {
          const cond = toBoolean(elements[i * 2] ?? EMPTY);
          if (cond.kind !== "boolean") return cond;
          if (cond.value) return elements[i * 2 + 1] ?? EMPTY;
        }
        return NA_ERR;
      });
    },
  }),
  defineLazyFunction({
    name: "IFERROR",
    minArgs: 2,
    maxArgs: 2,
    impl: (ctx, args) => {
      const valueNode = args[0];
      const fallbackNode = args[1];
      if (!valueNode || !fallbackNode) return VALUE_ERR;
      const value = ctx.evaluate(valueNode);
      if (!isArray(value)) {
        const v = scalarize(value, ctx.originRow, ctx.originCol);
        return v.kind === "error" ? evalScalar(ctx, fallbackNode) : v;
      }
      const fallback = ctx.evaluate(fallbackNode);
      return broadcastMap(ctx, [value, fallback], ([v, fb]) =>
        v?.kind === "error" ? (fb ?? EMPTY) : (v ?? EMPTY),
      );
    },
  }),
  defineLazyFunction({
    name: "IFNA",
    minArgs: 2,
    maxArgs: 2,
    impl: (ctx, args) => {
      const valueNode = args[0];
      const fallbackNode = args[1];
      if (!valueNode || !fallbackNode) return VALUE_ERR;
      const value = ctx.evaluate(valueNode);
      if (!isArray(value)) {
        const v = scalarize(value, ctx.originRow, ctx.originCol);
        return v.kind === "error" && v.code === "#N/A" ? evalScalar(ctx, fallbackNode) : v;
      }
      const fallback = ctx.evaluate(fallbackNode);
      return broadcastMap(ctx, [value, fallback], ([v, fb]) =>
        v?.kind === "error" && v.code === "#N/A" ? (fb ?? EMPTY) : (v ?? EMPTY),
      );
    },
  }),
  defineLazyFunction({
    name: "SWITCH",
    minArgs: 3,
    impl: (ctx, args) => {
      const exprNode = args[0];
      if (!exprNode) return VALUE_ERR;
      const hasDefault = args.length % 2 === 0;
      const pairsEnd = hasDefault ? args.length - 1 : args.length;
      const expr = ctx.evaluate(exprNode);
      const cases: { match: EvalValue; result: EvalValue }[] = [];
      let anyArray = isArray(expr);
      for (let i = 1; i + 1 < pairsEnd; i += 2) {
        const caseNode = args[i];
        const resultNode = args[i + 1];
        if (!caseNode || !resultNode) return VALUE_ERR;
        const match = ctx.evaluate(caseNode);
        const result = ctx.evaluate(resultNode);
        if (isArray(match) || isArray(result)) anyArray = true;
        cases.push({ match, result });
      }
      const defaultNode = hasDefault ? args[args.length - 1] : undefined;
      const defaultEval: EvalValue | undefined = defaultNode
        ? ctx.evaluate(defaultNode)
        : undefined;
      if (defaultEval && isArray(defaultEval)) anyArray = true;
      const pickOne = (
        exprV: CellValue,
        caseVs: readonly CellValue[],
        resultVs: readonly CellValue[],
        defaultV: CellValue | undefined,
      ): CellValue => {
        if (exprV.kind === "error") return exprV;
        for (let i = 0; i < caseVs.length; i += 1) {
          const caseVal = caseVs[i] ?? EMPTY;
          if (caseVal.kind === "error") return caseVal;
          const cmp = compareValues(exprV, caseVal);
          if (typeof cmp !== "number") return cmp;
          if (cmp === 0) return resultVs[i] ?? EMPTY;
        }
        return defaultV ?? NA_ERR;
      };
      if (!anyArray) {
        return pickOne(
          scalarize(expr, ctx.originRow, ctx.originCol),
          cases.map((c) => scalarize(c.match, ctx.originRow, ctx.originCol)),
          cases.map((c) => scalarize(c.result, ctx.originRow, ctx.originCol)),
          defaultEval ? scalarize(defaultEval, ctx.originRow, ctx.originCol) : undefined,
        );
      }
      const operands: EvalValue[] = [expr];
      for (const c of cases) operands.push(c.match, c.result);
      if (defaultEval) operands.push(defaultEval);
      return broadcastMap(ctx, operands, (elements) => {
        const caseVs: CellValue[] = [];
        const resultVs: CellValue[] = [];
        for (let i = 0; i < cases.length; i += 1) {
          caseVs.push(elements[1 + i * 2] ?? EMPTY);
          resultVs.push(elements[2 + i * 2] ?? EMPTY);
        }
        const defaultV = defaultEval ? elements[elements.length - 1] : undefined;
        return pickOne(elements[0] ?? EMPTY, caseVs, resultVs, defaultV);
      });
    },
  }),
  defineLazyFunction({
    name: "CHOOSE",
    minArgs: 2,
    impl: (ctx, args) => {
      const idxNode = args[0];
      if (!idxNode) return VALUE_ERR;
      const idxEval = ctx.evaluate(idxNode);
      const pickOne = (idxVal: CellValue, choices: readonly CellValue[]): CellValue => {
        if (idxVal.kind === "error") return idxVal;
        const n = idxVal.kind === "number" ? Math.trunc(idxVal.value) : Number.NaN;
        if (!Number.isFinite(n) || n < 1 || n > choices.length) return VALUE_ERR;
        return choices[n - 1] ?? VALUE_ERR;
      };
      if (!isArray(idxEval)) {
        const idxVal = scalarize(idxEval, ctx.originRow, ctx.originCol);
        if (idxVal.kind === "error") return idxVal;
        const n = idxVal.kind === "number" ? Math.trunc(idxVal.value) : Number.NaN;
        if (!Number.isFinite(n) || n < 1 || n > args.length - 1) return VALUE_ERR;
        const chosen = args[n];
        return chosen ? evalScalar(ctx, chosen) : VALUE_ERR;
      }
      const choices: EvalValue[] = [];
      for (let i = 1; i < args.length; i += 1) {
        const node = args[i];
        choices.push(node ? ctx.evaluate(node) : VALUE_ERR);
      }
      return broadcastMap(ctx, [idxEval, ...choices], (elements) =>
        pickOne(elements[0] ?? EMPTY, elements.slice(1)),
      );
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
