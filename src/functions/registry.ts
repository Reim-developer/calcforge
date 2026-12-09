/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Typed function registry. Each function declares its argument kinds as a
 * const tuple; the implementation signature is derived from that tuple, so
 * a mismatched implementation is a compile error.
 *
 * Argument kinds:
 * - "number"  coerced scalar number (errors propagate)
 * - "string"  coerced scalar text
 * - "boolean" coerced scalar boolean
 * - "value"   scalar CellValue, uncoerced (range reduced by intersection)
 * - "range"   RangeValue (scalar promoted to 1x1)
 * - "any"     EvalValue as evaluated
 * - "numbers" all numbers collected from the argument (range-aware)
 *
 * Variadic functions declare a trailing "..." kind via `variadic`.
 * Lazy functions receive unevaluated argument nodes plus an evaluator.
 */
import {
  broadcastPick,
  broadcastShape,
  scalarize,
  toBoolean,
  toNumber,
  toText,
} from "../engine/coercion.js";
import type { Node } from "../parser/ast.js";
import { sharedInterner } from "../parser/interner.js";
import {
  EMPTY,
  NAME_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "../engine/types.js";

export type ArgKind = "number" | "string" | "boolean" | "value" | "range" | "any" | "numbers";

export type ArgValue<K extends ArgKind> = K extends "number"
  ? number
  : K extends "string"
    ? string
    : K extends "boolean"
      ? boolean
      : K extends "value"
        ? CellValue
        : K extends "range"
          ? RangeValue
          : K extends "numbers"
            ? readonly number[]
            : EvalValue;

export type ArgValues<S extends readonly ArgKind[]> = {
  readonly [I in keyof S]: ArgValue<S[I]>;
};

export interface EvalContext {
  /** Sheet the formula lives on. */
  readonly sheet: string;
  readonly originRow: number;
  readonly originCol: number;
  /** Current time source for volatile functions. */
  readonly now: () => Date;
  /** Random source in [0,1) for RAND family. */
  readonly random: () => number;
  /** Evaluate a node (used by lazy functions and reference functions). */
  readonly evaluate: (node: Node) => EvalValue;
  /** Resolve a reference/range node to its coordinates, if it is one. */
  readonly resolveRef: (node: Node) =>
    | {
        readonly sheet: string;
        readonly startRow: number;
        readonly startCol: number;
        readonly endRow: number;
        readonly endCol: number;
      }
    | undefined;
  /** Read a rectangular block of values from a sheet. */
  readonly readRange: (
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ) => RangeValue;
}

export interface FunctionDef {
  readonly name: string;
  readonly minArgs: number;
  readonly maxArgs: number;
  readonly volatile: boolean;
  readonly invoke: (ctx: EvalContext, args: readonly Node[]) => EvalValue;
}

export interface SpecBase<S extends readonly ArgKind[]> {
  readonly name: string;
  readonly args: S;
  readonly minArgs?: number;
  readonly variadic?: ArgKind;
  readonly volatile?: boolean;
}

export type Impl<S extends readonly ArgKind[], V extends ArgKind | undefined> = V extends ArgKind
  ? (ctx: EvalContext, ...args: [...ArgValues<S>, ...ArgValue<V>[]]) => CellValue
  : (ctx: EvalContext, ...args: ArgValues<S>) => CellValue;

/**
 * Define a spreadsheet function with a typed signature. The argument
 * kinds tuple determines the implementation parameter types.
 *
 * @example
 * ```ts
 * const double = defineFunction({
 *   name: "DOUBLE",
 *   args: ["number"] as const,
 *   impl: (_ctx, n) => num(n * 2),
 * });
 * ```
 */
export function defineFunction<
  S extends readonly ArgKind[],
  V extends ArgKind | undefined = undefined,
>(spec: SpecBase<S> & { readonly variadic?: V; readonly impl: Impl<S, V> }): FunctionDef {
  const kinds = spec.args;
  const minArgs = spec.minArgs ?? kinds.length;
  const maxArgs = spec.variadic ? Number.POSITIVE_INFINITY : kinds.length;
  return {
    name: spec.name.toUpperCase(),
    minArgs,
    maxArgs,
    volatile: spec.volatile ?? false,
    invoke: (ctx, argNodes) => {
      if (argNodes.length < minArgs || argNodes.length > maxArgs) return VALUE_ERR;
      const impl = spec.impl as (ctx: EvalContext, ...args: unknown[]) => CellValue;
      const evaluated: EvalValue[] = argNodes.map((node) =>
        node.type === "missing" ? EMPTY : ctx.evaluate(node),
      );
      const kindAt = (i: number): ArgKind => (i < kinds.length ? kinds[i] : spec.variadic) ?? "any";
      // Array lifting: when a scalar-kind argument evaluates to a range
      // larger than 1x1, the function applies element-wise with Excel
      // broadcasting and returns an array.
      const liftIndices: number[] = [];
      for (let i = 0; i < evaluated.length; i += 1) {
        const v = evaluated[i];
        if (v && isScalarKind(kindAt(i)) && v.kind === "range" && v.rows * v.cols > 1) {
          liftIndices.push(i);
        }
      }
      if (liftIndices.length === 0) {
        const values: unknown[] = [];
        for (let i = 0; i < evaluated.length; i += 1) {
          const converted = convertFromEval(ctx, evaluated[i] ?? EMPTY, kindAt(i));
          if (isCellError(converted)) return converted;
          values.push(converted);
        }
        for (let i = evaluated.length; i < kinds.length; i += 1) {
          values.push(missingValue(kinds[i] ?? "any"));
        }
        return impl(ctx, ...values);
      }
      const shape = broadcastShape(liftIndices.map((i) => evaluated[i] ?? EMPTY));
      const preconverted = new Map<number, unknown>();
      for (let i = 0; i < evaluated.length; i += 1) {
        if (liftIndices.includes(i)) continue;
        const converted = convertFromEval(ctx, evaluated[i] ?? EMPTY, kindAt(i));
        if (isCellError(converted)) return converted;
        preconverted.set(i, converted);
      }
      const values: CellValue[] = [];
      for (let r = 0; r < shape.rows; r += 1) {
        for (let c = 0; c < shape.cols; c += 1) {
          const args: unknown[] = [];
          let elementError: CellValue | undefined;
          for (let i = 0; i < evaluated.length; i += 1) {
            if (liftIndices.includes(i)) {
              const picked = broadcastPick(evaluated[i] ?? EMPTY, r, c);
              const converted = convertScalar(picked, kindAt(i));
              if (isCellError(converted)) {
                elementError = converted;
                break;
              }
              args.push(converted);
            } else {
              args.push(preconverted.get(i));
            }
          }
          if (elementError) {
            values.push(elementError);
            continue;
          }
          for (let i = evaluated.length; i < kinds.length; i += 1) {
            args.push(missingValue(kinds[i] ?? "any"));
          }
          values.push(impl(ctx, ...args));
        }
      }
      return {
        kind: "range",
        rows: shape.rows,
        cols: shape.cols,
        values,
        originRow: ctx.originRow,
        originCol: ctx.originCol,
        sheet: undefined,
      } satisfies RangeValue;
    },
  };
}

function isScalarKind(kind: ArgKind): boolean {
  return kind === "number" || kind === "string" || kind === "boolean" || kind === "value";
}

/** Convert one scalar element per its declared kind; errors stay values. */
function convertScalar(v: CellValue, kind: ArgKind): unknown {
  switch (kind) {
    case "value":
      return v;
    case "number": {
      const n = toNumber(v);
      return n.kind === "number" ? n.value : n;
    }
    case "string": {
      const t = toText(v);
      return t.kind === "string" ? t.value : t;
    }
    case "boolean": {
      const b = toBoolean(v);
      return b.kind === "boolean" ? b.value : b;
    }
    case "any":
    case "range":
    case "numbers":
      return v;
  }
}

/**
 * Define a function returning an array (dynamic-array functions).
 * Arguments convert per declared kinds without lifting; the
 * implementation returns a RangeValue or a scalar/error CellValue.
 */
export function defineArrayFunction<
  S extends readonly ArgKind[],
  V extends ArgKind | undefined = undefined,
>(
  spec: SpecBase<S> & {
    readonly variadic?: V;
    readonly impl: (
      ctx: EvalContext,
      ...args: V extends ArgKind ? [...ArgValues<S>, ...ArgValue<V>[]] : ArgValues<S>
    ) => EvalValue;
  },
): FunctionDef {
  const kinds = spec.args;
  const minArgs = spec.minArgs ?? kinds.length;
  const maxArgs = spec.variadic ? Number.POSITIVE_INFINITY : kinds.length;
  return {
    name: spec.name.toUpperCase(),
    minArgs,
    maxArgs,
    volatile: spec.volatile ?? false,
    invoke: (ctx, argNodes) => {
      if (argNodes.length < minArgs || argNodes.length > maxArgs) return VALUE_ERR;
      const values: unknown[] = [];
      for (let i = 0; i < argNodes.length; i += 1) {
        const kind = (i < kinds.length ? kinds[i] : spec.variadic) ?? "any";
        const node = argNodes[i] ?? { type: "missing" as const };
        const converted = convertArg(ctx, node, kind);
        if (isCellError(converted)) return converted;
        values.push(converted);
      }
      for (let i = argNodes.length; i < kinds.length; i += 1) {
        values.push(missingValue(kinds[i] ?? "any"));
      }
      const impl = spec.impl as (ctx: EvalContext, ...args: unknown[]) => EvalValue;
      return impl(ctx, ...values);
    },
  };
}

export function defineLazyFunction(spec: {
  readonly name: string;
  readonly minArgs: number;
  readonly maxArgs?: number;
  readonly volatile?: boolean;
  readonly impl: (ctx: EvalContext, args: readonly Node[]) => EvalValue;
}): FunctionDef {
  return {
    name: spec.name.toUpperCase(),
    minArgs: spec.minArgs,
    maxArgs: spec.maxArgs ?? Number.POSITIVE_INFINITY,
    volatile: spec.volatile ?? false,
    invoke: (ctx, args) => {
      if (args.length < spec.minArgs || args.length > (spec.maxArgs ?? Number.POSITIVE_INFINITY)) {
        return VALUE_ERR;
      }
      return spec.impl(ctx, args);
    },
  };
}

function isCellError(v: unknown): v is CellValue {
  return typeof v === "object" && v !== null && (v as CellValue).kind === "error";
}

function missingValue(kind: ArgKind): unknown {
  switch (kind) {
    case "number":
      return 0;
    case "string":
      return "";
    case "boolean":
      return false;
    case "range":
      return {
        kind: "range",
        rows: 1,
        cols: 1,
        values: [EMPTY],
        originRow: 1,
        originCol: 1,
        sheet: undefined,
      } satisfies RangeValue;
    case "numbers":
      return [];
    case "value":
      return EMPTY;
    case "any":
      return EMPTY;
  }
}

function convertArg(ctx: EvalContext, node: Node, kind: ArgKind): unknown {
  if (node.type === "missing") return missingValue(kind);
  return convertFromEval(ctx, ctx.evaluate(node), kind);
}

function convertFromEval(ctx: EvalContext, evaluated: EvalValue, kind: ArgKind): unknown {
  switch (kind) {
    case "any":
      return evaluated;
    case "range": {
      if (evaluated.kind === "range") return evaluated;
      if (evaluated.kind === "error") return evaluated;
      return {
        kind: "range",
        rows: 1,
        cols: 1,
        values: [evaluated],
        originRow: ctx.originRow,
        originCol: ctx.originCol,
        sheet: undefined,
      } satisfies RangeValue;
    }
    case "numbers": {
      if (evaluated.kind === "range") {
        const out: number[] = [];
        for (const v of evaluated.values) {
          if (v.kind === "error") return v;
          if (v.kind === "number") out.push(v.value);
        }
        return out;
      }
      if (evaluated.kind === "error") return evaluated;
      if (evaluated.kind === "number") return [evaluated.value];
      if (evaluated.kind === "empty") return [];
      const n = toNumber(evaluated);
      return n.kind === "number" ? [n.value] : n;
    }
    case "value": {
      return scalarize(evaluated, ctx.originRow, ctx.originCol);
    }
    case "number": {
      const s = scalarize(evaluated, ctx.originRow, ctx.originCol);
      const n = toNumber(s);
      return n.kind === "number" ? n.value : n;
    }
    case "string": {
      const s = scalarize(evaluated, ctx.originRow, ctx.originCol);
      const t = toText(s);
      return t.kind === "string" ? t.value : t;
    }
    case "boolean": {
      const s = scalarize(evaluated, ctx.originRow, ctx.originCol);
      const b = toBoolean(s);
      return b.kind === "boolean" ? b.value : b;
    }
  }
}

export class FunctionRegistry {
  private readonly defs = new Map<string, FunctionDef>();
  private readonly byId = new Map<number, FunctionDef>();

  register(def: FunctionDef): this {
    this.defs.set(def.name, def);
    this.byId.set(sharedInterner.internFunction(def.name), def);
    return this;
  }

  registerAll(defs: readonly FunctionDef[]): this {
    for (const d of defs) this.register(d);
    return this;
  }

  get(name: string): FunctionDef | undefined {
    return this.defs.get(name.toUpperCase());
  }

  has(name: string): boolean {
    return this.defs.has(name.toUpperCase());
  }

  names(): string[] {
    return [...this.defs.keys()].sort();
  }

  call(ctx: EvalContext, name: string, args: readonly Node[]): EvalValue {
    const def = this.get(name);
    if (!def) return NAME_ERR;
    return def.invoke(ctx, args);
  }

  /** Dispatch by interned function-name id (the parser fast path). */
  callById(ctx: EvalContext, nameId: number, args: readonly Node[]): EvalValue {
    const def = this.byId.get(nameId);
    if (!def) return NAME_ERR;
    return def.invoke(ctx, args);
  }

  isVolatile(name: string): boolean {
    return this.get(name)?.volatile ?? false;
  }

  isVolatileId(nameId: number): boolean {
    return this.byId.get(nameId)?.volatile ?? false;
  }
}
