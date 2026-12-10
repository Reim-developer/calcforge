/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * LET, LAMBDA, ISOMITTED, and the higher-order array functions
 * MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY.
 *
 * LET binds names sequentially in a lexical environment; LAMBDA
 * creates a closure over the environment in force where it is
 * evaluated. The higher-order functions apply a lambda element by
 * element: an error result occupies its own position and the
 * remaining elements still compute.
 */
import { lambdaShape, letShape, type Node } from "@/parser/ast";
import { broadcastPick, broadcastShape, scalarize, toNumber } from "@/engine/coercion";
import { Environment, isOmitted, type LambdaValue } from "@/engine/environment";
import {
  asRange,
  bool,
  CALC_ERR,
  EMPTY,
  makeRange,
  NAME_ERR,
  num,
  SPILL_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";
import { defineLazyFunction, type EvalContext, type FunctionDef } from "@/functions/registry";

/** Largest array the higher-order functions will materialize. */
const MAX_ARRAY_CELLS = 8_388_608;

/** Excel's LAMBDA parameter limit. */
const MAX_LAMBDA_PARAMS = 253;

function evaluateIn(ctx: EvalContext, node: Node, env: Environment): EvalValue {
  return ctx.evaluateIn ? ctx.evaluateIn(node, env) : ctx.evaluate(node);
}

function invoke(
  ctx: EvalContext,
  lambda: LambdaValue,
  args: readonly (EvalValue | undefined)[],
): EvalValue {
  return ctx.invokeLambda ? ctx.invokeLambda(lambda, args) : VALUE_ERR;
}

/** Evaluate an argument that must be a lambda. */
function lambdaArg(ctx: EvalContext, node: Node | undefined): LambdaValue | CellValue {
  if (!node) return VALUE_ERR;
  const v = ctx.evaluate(node);
  if (v.kind === "error") return v;
  return v.kind === "lambda" ? v : VALUE_ERR;
}

/** Evaluate an argument as an array (scalars promote to 1x1). */
function arrayArg(ctx: EvalContext, node: Node | undefined): RangeValue | CellValue {
  if (!node) return VALUE_ERR;
  const v = ctx.evaluate(node);
  if (v.kind === "error") return v;
  if (v.kind === "lambda") return VALUE_ERR;
  return asRange(v, ctx.originRow, ctx.originCol);
}

/** Whether a lambda accepts exactly n positional arguments. */
function lambdaAccepts(lambda: LambdaValue, n: number): boolean {
  if (n > lambda.params.length) return false;
  for (let i = n; i < lambda.params.length; i += 1) {
    if (!lambda.params[i]?.optional) return false;
  }
  return true;
}

/**
 * One array element produced by a lambda: scalars pass through,
 * errors occupy their position, a 1x1 array unwraps, and a lambda
 * or larger array result is #CALC!.
 */
function elementResult(v: EvalValue): CellValue {
  if (v.kind === "lambda") return CALC_ERR;
  if (v.kind === "range") {
    return v.rows === 1 && v.cols === 1 ? (v.values[0] ?? EMPTY) : CALC_ERR;
  }
  return v;
}

/**
 * One BYROW/BYCOL element: like elementResult, except a multi-value
 * array result is #VALUE! (Excel) rather than #CALC!.
 */
function byRowColResult(v: EvalValue): CellValue {
  if (v.kind === "range" && !(v.rows === 1 && v.cols === 1)) return VALUE_ERR;
  return elementResult(v);
}

const letFn = defineLazyFunction({
  name: "LET",
  minArgs: 3,
  impl: (ctx, args) => {
    const shape = letShape(args);
    if (!shape) return VALUE_ERR;
    let env = ctx.env ?? Environment.empty();
    for (const binding of shape.bindings) {
      if (binding.name === "") return NAME_ERR;
      let value = evaluateIn(ctx, binding.value, env);
      // LET evaluates every binding (Excel semantics): a scalar
      // error result propagates even when the name is never read.
      // An array binding that merely contains errors binds fine.
      if (value.kind === "error") return value;
      if (value.kind === "lambda") {
        // A LET-bound lambda may call itself by name: the binding
        // is in scope inside its own LAMBDA value.
        value = value.env.withSelf(binding.name, value);
      }
      env = env.child([[binding.name, { value, isParam: false }]]);
    }
    return evaluateIn(ctx, shape.body, env);
  },
});

const lambdaFn = defineLazyFunction({
  name: "LAMBDA",
  minArgs: 1,
  impl: (ctx, args) => {
    const shape = lambdaShape(args);
    if (!shape) return VALUE_ERR;
    if (shape.params.length > MAX_LAMBDA_PARAMS) return VALUE_ERR;
    const seen = new Set<string>();
    for (const param of shape.params) {
      if (param.name === "") return NAME_ERR;
      const key = param.name.toUpperCase();
      if (seen.has(key)) return VALUE_ERR;
      seen.add(key);
    }
    if (ctx.makeLambda) return ctx.makeLambda(shape.params, shape.body);
    return {
      kind: "lambda",
      params: shape.params,
      body: shape.body,
      env: ctx.env ?? Environment.empty(),
      sheet: ctx.sheet,
      originRow: ctx.originRow,
      originCol: ctx.originCol,
      volatileBody: false,
      source: undefined,
    };
  },
});

const isOmittedFn = defineLazyFunction({
  name: "ISOMITTED",
  minArgs: 1,
  maxArgs: 1,
  impl: (ctx, args) => {
    const node = args[0];
    if (node?.type !== "name") return VALUE_ERR;
    const binding = ctx.env?.lookup(node.name);
    if (!binding?.isParam) return VALUE_ERR;
    return bool(isOmitted(binding.value));
  },
});

const mapFn = defineLazyFunction({
  name: "MAP",
  minArgs: 2,
  impl: (ctx, args) => {
    const lambda = lambdaArg(ctx, args[args.length - 1]);
    if (lambda.kind !== "lambda") return lambda;
    const arrays: RangeValue[] = [];
    for (let i = 0; i + 1 < args.length; i += 1) {
      const array = arrayArg(ctx, args[i]);
      if (array.kind !== "range") return array;
      arrays.push(array);
    }
    if (!lambdaAccepts(lambda, arrays.length)) return VALUE_ERR;
    const { rows, cols } = broadcastShape(arrays);
    if (rows * cols > MAX_ARRAY_CELLS) return SPILL_ERR;
    const values: CellValue[] = [];
    for (let r = 0; r < rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        const elementArgs = arrays.map((a) => broadcastPick(a, r, c));
        values.push(elementResult(invoke(ctx, lambda, elementArgs)));
      }
    }
    return makeRange(rows, cols, values, ctx.originRow, ctx.originCol);
  },
});

function foldArgs(
  ctx: EvalContext,
  args: readonly Node[],
): { initial: EvalValue; array: RangeValue; lambda: LambdaValue } | CellValue {
  const initialNode = args[0];
  if (!initialNode) return VALUE_ERR;
  const initial = ctx.evaluate(initialNode);
  if (initial.kind === "error") return initial;
  const array = arrayArg(ctx, args[1]);
  if (array.kind !== "range") return array;
  const lambda = lambdaArg(ctx, args[2]);
  if (lambda.kind !== "lambda") return lambda;
  if (!lambdaAccepts(lambda, 2)) return VALUE_ERR;
  return { initial, array, lambda };
}

const reduceFn = defineLazyFunction({
  name: "REDUCE",
  minArgs: 3,
  maxArgs: 3,
  impl: (ctx, args) => {
    const folded = foldArgs(ctx, args);
    if (!("lambda" in folded)) return folded;
    let acc = folded.initial;
    for (const element of folded.array.values) {
      acc = invoke(ctx, folded.lambda, [acc, element]);
    }
    return acc;
  },
});

const scanFn = defineLazyFunction({
  name: "SCAN",
  minArgs: 3,
  maxArgs: 3,
  impl: (ctx, args) => {
    const folded = foldArgs(ctx, args);
    if (!("lambda" in folded)) return folded;
    const accs: EvalValue[] = [];
    let acc = folded.initial;
    for (const element of folded.array.values) {
      acc = invoke(ctx, folded.lambda, [acc, element]);
      accs.push(acc);
    }
    if (accs.every((a) => a.kind !== "range" && a.kind !== "lambda")) {
      const values = accs.map((a) => elementResult(a));
      return makeRange(folded.array.rows, folded.array.cols, values, ctx.originRow, ctx.originCol);
    }
    // Array accumulators stack vertically, one block per element.
    const blocks = accs.map((a) =>
      a.kind === "range" ? a : makeRange(1, 1, [elementResult(a)], ctx.originRow, ctx.originCol),
    );
    const cols = Math.max(...blocks.map((b) => b.cols));
    const totalRows = blocks.reduce((sum, b) => sum + b.rows, 0);
    if (totalRows * cols > MAX_ARRAY_CELLS) return SPILL_ERR;
    const values: CellValue[] = [];
    for (const block of blocks) {
      for (let r = 0; r < block.rows; r += 1) {
        for (let c = 0; c < cols; c += 1) {
          values.push(c < block.cols ? (block.values[r * block.cols + c] ?? EMPTY) : EMPTY);
        }
      }
    }
    return makeRange(totalRows, cols, values, ctx.originRow, ctx.originCol);
  },
});

const byRowFn = defineLazyFunction({
  name: "BYROW",
  minArgs: 2,
  maxArgs: 2,
  impl: (ctx, args) => {
    const array = arrayArg(ctx, args[0]);
    if (array.kind !== "range") return array;
    const lambda = lambdaArg(ctx, args[1]);
    if (lambda.kind !== "lambda") return lambda;
    if (!lambdaAccepts(lambda, 1)) return VALUE_ERR;
    const values: CellValue[] = [];
    for (let r = 0; r < array.rows; r += 1) {
      const rowValues: CellValue[] = [];
      for (let c = 0; c < array.cols; c += 1) {
        rowValues.push(array.values[r * array.cols + c] ?? EMPTY);
      }
      const row = makeRange(
        1,
        array.cols,
        rowValues,
        array.originRow + r,
        array.originCol,
        array.sheet,
      );
      const result = invoke(ctx, lambda, [row]);
      values.push(byRowColResult(result));
    }
    return makeRange(array.rows, 1, values, ctx.originRow, ctx.originCol);
  },
});

const byColFn = defineLazyFunction({
  name: "BYCOL",
  minArgs: 2,
  maxArgs: 2,
  impl: (ctx, args) => {
    const array = arrayArg(ctx, args[0]);
    if (array.kind !== "range") return array;
    const lambda = lambdaArg(ctx, args[1]);
    if (lambda.kind !== "lambda") return lambda;
    if (!lambdaAccepts(lambda, 1)) return VALUE_ERR;
    const values: CellValue[] = [];
    for (let c = 0; c < array.cols; c += 1) {
      const colValues: CellValue[] = [];
      for (let r = 0; r < array.rows; r += 1) {
        colValues.push(array.values[r * array.cols + c] ?? EMPTY);
      }
      const col = makeRange(
        array.rows,
        1,
        colValues,
        array.originRow,
        array.originCol + c,
        array.sheet,
      );
      const result = invoke(ctx, lambda, [col]);
      values.push(byRowColResult(result));
    }
    return makeRange(1, array.cols, values, ctx.originRow, ctx.originCol);
  },
});

function dimensionArg(ctx: EvalContext, node: Node | undefined): number | CellValue {
  if (!node) return VALUE_ERR;
  const v = scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol);
  if (v.kind === "error") return v;
  const n = toNumber(v);
  return n.kind === "number" ? Math.trunc(n.value) : n;
}

const makeArrayFn = defineLazyFunction({
  name: "MAKEARRAY",
  minArgs: 3,
  maxArgs: 3,
  impl: (ctx, args) => {
    const rows = dimensionArg(ctx, args[0]);
    if (typeof rows !== "number") return rows;
    const cols = dimensionArg(ctx, args[1]);
    if (typeof cols !== "number") return cols;
    if (rows < 1 || cols < 1 || rows * cols > MAX_ARRAY_CELLS) return VALUE_ERR;
    const lambda = lambdaArg(ctx, args[2]);
    if (lambda.kind !== "lambda") return lambda;
    if (!lambdaAccepts(lambda, 2)) return VALUE_ERR;
    const values: CellValue[] = [];
    for (let r = 0; r < rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        values.push(elementResult(invoke(ctx, lambda, [num(r + 1), num(c + 1)])));
      }
    }
    return makeRange(rows, cols, values, ctx.originRow, ctx.originCol);
  },
});

export const lambdaFunctions: readonly FunctionDef[] = [
  letFn,
  lambdaFn,
  isOmittedFn,
  mapFn,
  reduceFn,
  scanFn,
  byRowFn,
  byColFn,
  makeArrayFn,
];
