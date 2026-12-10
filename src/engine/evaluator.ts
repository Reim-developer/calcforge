/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { normalizeRange, parseA1, parseR1C1, type RangeCoord } from "@/parser/address";
import type { BinaryOp, LambdaParam, Node, Precedents } from "@/parser/ast";
import { letShape } from "@/parser/ast";
import {
  arithmetic,
  broadcastPick,
  broadcastShape,
  compareOp,
  concatValues,
  scalarize,
  toBoolean,
  toNumber,
} from "@/engine/coercion";
import {
  Environment,
  isOmitted,
  OMITTED,
  type Binding,
  type LambdaValue,
} from "@/engine/environment";
import type { EvalContext, FunctionRegistry } from "@/functions/registry";
import {
  ReferenceResolver,
  type ReferenceReader,
  type ResolvedRef,
} from "@/engine/reference-resolver";
import {
  bool,
  CALC_ERR,
  CYCLE_ERR,
  EMPTY,
  makeRange,
  MAX_MATERIALIZED_CELLS,
  NAME_ERR,
  num,
  REF_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeArea,
  type RangeValue,
} from "@/engine/types";

/** Binary operator dispatch: one handler per {@link BinaryOp}. */
const BINARY_HANDLERS: Readonly<Record<BinaryOp, (a: CellValue, b: CellValue) => CellValue>> = {
  "+": (a, b) => arithmetic("+", a, b),
  "-": (a, b) => arithmetic("-", a, b),
  "*": (a, b) => arithmetic("*", a, b),
  "/": (a, b) => arithmetic("/", a, b),
  "^": (a, b) => arithmetic("^", a, b),
  "&": concatValues,
  "=": (a, b) => compareOp("=", a, b),
  "<>": (a, b) => compareOp("<>", a, b),
  "<": (a, b) => compareOp("<", a, b),
  "<=": (a, b) => compareOp("<=", a, b),
  ">": (a, b) => compareOp(">", a, b),
  ">=": (a, b) => compareOp(">=", a, b),
};

export interface WorkbookReader extends ReferenceReader {
  getCellValue(sheet: string, row: number, col: number): CellValue;
  /** A cell's value as an EvalValue: its lambda when it holds one. */
  getCellEvalValue(sheet: string, row: number, col: number): EvalValue;
  hasSheet(sheet: string): boolean;
  /** Formula text at a cell, if it holds one. */
  formulaAt(sheet: string, row: number, col: number): string | undefined;
  /**
   * Read a rectangular range. Implementations may exploit sparsity:
   * cells without records are empty unless a spill covers them.
   * A range beyond the materialization cap reads as #VALUE!.
   */
  readRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): EvalValue;
}

/**
 * Maximum nested lambda invocations. Deeper recursion returns
 * #CALC! instead of overflowing the host stack. The limit sits
 * well under the depth at which the evaluator's own call stack
 * would overflow (measured: 300 nested invocations evaluate
 * cleanly, 384 overflow), leaving margin for deeper expression
 * shapes and smaller host stacks.
 */
export const MAX_LAMBDA_DEPTH = 256;

/** Per-cell-evaluation collection state (dynamic precedents, volatility). */
export interface DynamicFrame {
  readonly collected: Precedents[];
  /** Set when a volatile-bodied lambda was invoked during the frame. */
  volatileInvoked: boolean;
}

/** Registry functions whose results are arrays (dynamic arrays). */
const ARRAY_RESULT_FUNCTIONS: ReadonlySet<string> = new Set([
  "SEQUENCE",
  "RANDARRAY",
  "FILTER",
  "SORT",
  "SORTBY",
  "UNIQUE",
  "TAKE",
  "DROP",
  "HSTACK",
  "VSTACK",
  "TRANSPOSE",
  "MAP",
  "SCAN",
  "BYROW",
  "BYCOL",
  "MAKEARRAY",
  "TEXTSPLIT",
  "INDEX",
  "OFFSET",
  "INDIRECT",
  "XLOOKUP",
  "REDUCE",
]);

/** Functions returning one of their branch arguments. */
const BRANCH_FUNCTIONS: ReadonlySet<string> = new Set([
  "IF",
  "IFS",
  "CHOOSE",
  "SWITCH",
  "IFERROR",
  "IFNA",
]);

export class Evaluator {
  /** Stack of dynamic-collection frames, one per cell evaluation. */
  private readonly dynamicStack: DynamicFrame[] = [];

  /** Memoized couldReturnArray results, keyed by AST node. */
  private readonly arrayCapableCache = new WeakMap<Node, boolean>();

  private readonly resolver: ReferenceResolver;

  constructor(
    private readonly reader: WorkbookReader,
    private readonly registry: FunctionRegistry,
  ) {
    this.resolver = new ReferenceResolver(reader, (node, ctx) => this.evaluate(node, ctx));
  }

  /**
   * Whether a formula can evaluate to a multi-cell array (and so
   * spill). Static and conservative: scalar-known registry
   * functions are scalar, unknown call names (named lambdas,
   * custom functions) may return arrays, and operators broadcast
   * array operands. Used to order potential spill anchors before
   * the cells that might read their projections.
   */
  couldReturnArray(node: Node): boolean {
    const cached = this.arrayCapableCache.get(node);
    if (cached !== undefined) return cached;
    const result = this.computeCouldReturnArray(node);
    this.arrayCapableCache.set(node, result);
    return result;
  }

  private computeCouldReturnArray(node: Node): boolean {
    switch (node.type) {
      case "array":
      case "range":
      case "range3d":
      case "spillref":
      case "structuredref":
      case "name":
      case "intersect":
      case "invoke":
        return true;
      case "literal":
      case "reference":
      case "missing":
      case "error":
        return false;
      case "union":
        return node.parts.some((part) => this.couldReturnArray(part));
      case "unary":
        return this.couldReturnArray(node.operand);
      case "binary":
        return this.couldReturnArray(node.left) || this.couldReturnArray(node.right);
      case "call": {
        const name = node.name.toUpperCase();
        if (name === "LAMBDA") return false;
        if (name === "LET") {
          const shape = letShape(node.args);
          return shape ? this.couldReturnArray(shape.body) : true;
        }
        if (ARRAY_RESULT_FUNCTIONS.has(name)) return true;
        if (BRANCH_FUNCTIONS.has(name)) {
          return node.args.slice(1).some((arg) => this.couldReturnArray(arg));
        }
        // Unknown names resolve to named lambdas or custom
        // functions, whose results may be arrays.
        return !this.registry.has(name);
      }
    }
  }

  /** Begin collecting dynamic precedents for one cell evaluation. */
  beginDynamicCollection(): DynamicFrame {
    const frame: DynamicFrame = { collected: [], volatileInvoked: false };
    this.dynamicStack.push(frame);
    return frame;
  }

  /** End a collection begun by {@link beginDynamicCollection}. */
  endDynamicCollection(frame: DynamicFrame): void {
    if (this.dynamicStack[this.dynamicStack.length - 1] === frame) {
      this.dynamicStack.pop();
    }
  }

  makeContext(
    sheet: string,
    originRow: number,
    originCol: number,
    now: () => Date,
    random: () => number,
    env: Environment = Environment.empty(),
    callDepth = 0,
  ): EvalContext {
    const ctx: EvalContext = {
      sheet,
      originRow,
      originCol,
      now,
      random,
      env,
      callDepth,
      evaluate: (node) => this.evaluate(node, ctx),
      evaluateIn: (node, innerEnv) =>
        this.evaluate(
          node,
          this.makeContext(sheet, originRow, originCol, now, random, innerEnv, callDepth),
        ),
      invokeLambda: (lambda, args) => this.invokeLambda(lambda, args, ctx),
      makeLambda: (params, body) => this.makeLambda(params, body, ctx),
      resolveRef: (node) => this.resolver.resolveRefCtx(node, ctx),
      readRange: (s, sr, sc, er, ec) => this.readRange(s, sr, sc, er, ec),
      formulaAt: (s, r, c) => this.reader.formulaAt(s, r, c),
      noteDynamicPrecedents: (p) => {
        this.dynamicStack[this.dynamicStack.length - 1]?.collected.push(p);
      },
    };
    return ctx;
  }

  /** Create a lambda value capturing the context's environment. */
  makeLambda(params: readonly LambdaParam[], body: Node, ctx: EvalContext): LambdaValue {
    return {
      kind: "lambda",
      params,
      body,
      env: ctx.env ?? Environment.empty(),
      sheet: ctx.sheet,
      originRow: ctx.originRow,
      originCol: ctx.originCol,
      volatileBody: this.bodyIsVolatile(body),
      source: undefined,
    };
  }

  /** Whether a lambda body contains a volatile function call. */
  private bodyIsVolatile(body: Node): boolean {
    let found = false;
    const walk = (n: Node): void => {
      if (found) return;
      switch (n.type) {
        case "call":
          if (this.registry.isVolatileId(n.nameId)) found = true;
          for (const a of n.args) walk(a);
          break;
        case "invoke":
          walk(n.callee);
          for (const a of n.args) walk(a);
          break;
        case "unary":
          walk(n.operand);
          break;
        case "binary":
        case "intersect":
          walk(n.left);
          walk(n.right);
          break;
        case "union":
          for (const p of n.parts) walk(p);
          break;
        case "array":
          for (const r of n.rows) for (const c of r) walk(c);
          break;
        case "literal":
        case "reference":
        case "range":
        case "range3d":
        case "structuredref":
        case "spillref":
        case "name":
        case "missing":
        case "error":
          break;
      }
    };
    walk(body);
    return found;
  }

  /**
   * Invoke a lambda: bind parameters in a child of the captured
   * environment and evaluate the body there. An undefined argument
   * binds an optional parameter as omitted; a missing required
   * parameter or excess arguments are #VALUE!. Recursion deeper
   * than {@link MAX_LAMBDA_DEPTH} is #CALC!.
   */
  invokeLambda(
    lambda: LambdaValue,
    args: readonly (EvalValue | undefined)[],
    ctx: EvalContext,
  ): EvalValue {
    const depth = ctx.callDepth ?? 0;
    if (depth >= MAX_LAMBDA_DEPTH) return CALC_ERR;
    if (args.length > lambda.params.length) return VALUE_ERR;
    const bindings: [string, Binding][] = [];
    for (let i = 0; i < lambda.params.length; i += 1) {
      const param = lambda.params[i];
      if (!param) return VALUE_ERR;
      const arg = args[i];
      if (arg === undefined) {
        if (!param.optional) return VALUE_ERR;
        bindings.push([param.name, { value: OMITTED, isParam: true }]);
      } else {
        bindings.push([param.name, { value: arg, isParam: true }]);
      }
    }
    if (lambda.volatileBody) {
      const frame = this.dynamicStack[this.dynamicStack.length - 1];
      if (frame) frame.volatileInvoked = true;
    }
    const bodyCtx = this.makeContext(
      lambda.sheet,
      lambda.originRow,
      lambda.originCol,
      ctx.now,
      ctx.random,
      lambda.env.child(bindings),
      depth + 1,
    );
    return this.evaluate(lambda.body, bodyCtx);
  }

  /** Invoke a lambda with unevaluated argument nodes. */
  private invokeWithNodes(
    lambda: LambdaValue,
    argNodes: readonly Node[],
    ctx: EvalContext,
  ): EvalValue {
    const args = argNodes.map((node) =>
      node.type === "missing" ? undefined : this.evaluate(node, ctx),
    );
    return this.invokeLambda(lambda, args, ctx);
  }

  resolveRef(
    node: Node,
    currentSheet: string,
    originRow: number,
    originCol: number,
  ): ResolvedRef | undefined {
    const ctx = this.makeContext(currentSheet, originRow, originCol, () => new Date(), Math.random);
    return this.resolver.resolveRefCtx(node, ctx);
  }

  /** OFFSET rectangle from its argument nodes, or an error value. */
  offsetRect(args: readonly Node[], ctx: EvalContext): ResolvedRef | CellValue {
    return this.resolver.offsetRect(args, ctx);
  }

  /** Parsed INDIRECT target node, registering its dynamic precedents. */
  indirectTarget(args: readonly Node[], ctx: EvalContext): Node | undefined {
    return this.resolver.indirectTarget(args, ctx);
  }

  readRange(sheet: string, sr: number, sc: number, er: number, ec: number): EvalValue {
    return this.reader.readRangeValues(sheet, sr, sc, er, ec);
  }

  evaluate(node: Node, ctx: EvalContext): EvalValue {
    switch (node.type) {
      case "literal":
        return node.value;
      case "error":
        return node.value;
      case "missing":
        return EMPTY;
      case "reference": {
        const wanted = node.sheet ?? ctx.sheet;
        const sheet = this.reader.resolveSheetName(wanted);
        if (sheet === undefined) return REF_ERR;
        return this.reader.getCellEvalValue(sheet, node.coord.row, node.coord.col);
      }
      case "range": {
        const r: RangeCoord = normalizeRange(node.range);
        const sheet = this.reader.resolveSheetName(r.sheet ?? ctx.sheet) ?? r.sheet ?? ctx.sheet;
        return this.readRange(sheet, r.startRow, r.startCol, r.endRow, r.endCol);
      }
      case "range3d": {
        const span = this.reader.sheetSpan(node.sheetFrom, node.sheetTo);
        if (span === undefined) return REF_ERR;
        const r: RangeCoord = normalizeRange(node.range);
        // Stack the per-sheet rectangles sheet-major: rows are
        // span.length * rectRows. Aggregate functions iterate every
        // value, matching Excel 3D semantics.
        const rectRows = r.endRow - r.startRow + 1;
        const rectCols = r.endCol - r.startCol + 1;
        if (span.length * rectRows * rectCols > MAX_MATERIALIZED_CELLS) return VALUE_ERR;
        const values: CellValue[] = [];
        for (const sheet of span) {
          const part = this.readRange(sheet, r.startRow, r.startCol, r.endRow, r.endCol);
          if (part.kind !== "range") return part.kind === "lambda" ? VALUE_ERR : part;
          for (const v of part.values) values.push(v);
        }
        return makeRange(span.length * rectRows, rectCols, values, r.startRow, r.startCol);
      }
      case "spillref": {
        const wanted = node.sheet ?? ctx.sheet;
        const sheet = this.reader.resolveSheetName(wanted);
        if (sheet === undefined) return REF_ERR;
        return this.reader.getSpillRange(sheet, node.coord.row, node.coord.col);
      }
      case "name": {
        const binding = ctx.env?.lookup(node.name);
        if (binding) return isOmitted(binding.value) ? EMPTY : binding.value;
        const v = this.reader.resolveName(node.name);
        return v ?? NAME_ERR;
      }
      case "structuredref": {
        const resolved = this.reader.resolveStructuredRef(
          node.table,
          node.specifiers,
          node.columnFrom,
          node.columnTo,
          ctx.sheet,
          ctx.originRow,
          ctx.originCol,
        );
        if ("kind" in resolved) return resolved;
        return this.readRange(
          resolved.sheet,
          resolved.startRow,
          resolved.startCol,
          resolved.endRow,
          resolved.endCol,
        );
      }
      case "intersect": {
        const rects = this.resolver.intersectRects(node, ctx);
        if (!Array.isArray(rects)) return rects;
        return this.stackRects(rects);
      }
      case "union": {
        return this.evaluateUnion(node.parts, ctx);
      }
      case "array": {
        const rows = node.rows.length;
        const cols = Math.max(0, ...node.rows.map((r) => r.length));
        if (rows * cols > MAX_MATERIALIZED_CELLS) return VALUE_ERR;
        const values: CellValue[] = [];
        for (const rowNodes of node.rows) {
          for (let c = 0; c < cols; c += 1) {
            const cell = rowNodes[c];
            if (!cell) {
              values.push(VALUE_ERR);
              continue;
            }
            values.push(scalarize(this.evaluate(cell, ctx), ctx.originRow, ctx.originCol));
          }
        }
        return makeRange(rows, cols, values, ctx.originRow, ctx.originCol);
      }
      case "unary": {
        const operandEval = this.evaluate(node.operand, ctx);
        if (operandEval.kind === "lambda") return VALUE_ERR;
        if (operandEval.kind === "range" && operandEval.areas && operandEval.areas.length > 1) {
          return VALUE_ERR;
        }
        const applyUnary = (operand: CellValue): CellValue => {
          if (operand.kind === "error") return operand;
          if (node.op === "%") {
            const n = toNumber(operand);
            return n.kind === "number" ? num(n.value / 100) : n;
          }
          if (node.op === "-") {
            const n = toNumber(operand);
            return n.kind === "number" ? num(-n.value) : n;
          }
          return toNumber(operand);
        };
        if (operandEval.kind === "range") {
          return {
            ...operandEval,
            values: operandEval.values.map(applyUnary),
          };
        }
        return applyUnary(operandEval);
      }
      case "binary": {
        const leftEval = this.evaluate(node.left, ctx);
        const rightEval = this.evaluate(node.right, ctx);
        if (leftEval.kind === "lambda" || rightEval.kind === "lambda") return VALUE_ERR;
        const multiArea = (v: EvalValue): boolean =>
          v.kind === "range" && v.areas !== undefined && v.areas.length > 1;
        if (multiArea(leftEval) || multiArea(rightEval)) return VALUE_ERR;
        const applyBinary = BINARY_HANDLERS[node.op];
        if (leftEval.kind === "range" || rightEval.kind === "range") {
          // Array broadcasting: scalar operands repeat; a length-1 axis
          // repeats; mismatched extents pad with #N/A.
          const { rows, cols } = broadcastShape([leftEval, rightEval]);
          const values: CellValue[] = [];
          for (let r = 0; r < rows; r += 1) {
            for (let c = 0; c < cols; c += 1) {
              values.push(
                applyBinary(broadcastPick(leftEval, r, c), broadcastPick(rightEval, r, c)),
              );
            }
          }
          const origin =
            leftEval.kind === "range"
              ? leftEval
              : rightEval.kind === "range"
                ? rightEval
                : undefined;
          return makeRange(
            rows,
            cols,
            values,
            origin?.originRow ?? ctx.originRow,
            origin?.originCol ?? ctx.originCol,
            origin?.sheet,
          );
        }
        return applyBinary(leftEval, rightEval);
      }
      case "call": {
        return this.resolveCall(node, ctx);
      }
      case "invoke": {
        const callee = this.evaluate(node.callee, ctx);
        if (callee.kind === "error") return callee;
        if (callee.kind !== "lambda") return VALUE_ERR;
        return this.invokeWithNodes(callee, node.args, ctx);
      }
      default:
        return VALUE_ERR;
    }
  }

  /**
   * Call resolution order: a lexical binding (LET/LAMBDA local)
   * shadows everything; then registry functions; then a defined
   * name holding a lambda; then a cell reference holding a lambda
   * (A1(5)). Invoking a non-lambda value is #VALUE!; an unknown
   * name is #NAME?.
   */
  private resolveCall(node: Extract<Node, { type: "call" }>, ctx: EvalContext): EvalValue {
    const binding = ctx.env?.lookup(node.name);
    if (binding) {
      if (isOmitted(binding.value) || binding.value.kind !== "lambda") return VALUE_ERR;
      return this.invokeWithNodes(binding.value, node.args, ctx);
    }
    if (this.registry.has(node.name)) {
      return this.registry.callById(ctx, node.nameId, node.args);
    }
    const named = this.reader.resolveName(node.name);
    if (named !== undefined) {
      return named.kind === "lambda" ? this.invokeWithNodes(named, node.args, ctx) : VALUE_ERR;
    }
    const refCoord =
      parseA1(node.name)?.coord ??
      parseR1C1(node.name, { row: ctx.originRow as never, col: ctx.originCol as never });
    if (refCoord) {
      const v = this.reader.getCellEvalValue(ctx.sheet, refCoord.row, refCoord.col);
      return v.kind === "lambda" ? this.invokeWithNodes(v, node.args, ctx) : VALUE_ERR;
    }
    return NAME_ERR;
  }

  /** Read rectangles and stack them vertically as one range. */
  private stackRects(rects: readonly ResolvedRef[]): EvalValue {
    const blocks: RangeValue[] = [];
    for (const r of rects) {
      const block = this.readRange(r.sheet, r.startRow, r.startCol, r.endRow, r.endCol);
      if (block.kind === "error") return block;
      if (block.kind !== "range") return VALUE_ERR;
      blocks.push(block);
    }
    return stackBlocks(blocks);
  }

  private evaluateUnion(parts: readonly Node[], ctx: EvalContext): EvalValue {
    const blocks: RangeValue[] = [];
    for (const part of parts) {
      const rects = this.resolver.refRects(part, ctx);
      if (!Array.isArray(rects)) return rects;
      for (const r of rects) {
        const block = this.readRange(r.sheet, r.startRow, r.startCol, r.endRow, r.endCol);
        if (block.kind === "error") return block;
        if (block.kind !== "range") return VALUE_ERR;
        blocks.push(block);
      }
    }
    return stackBlocks(blocks);
  }

  evaluateScalar(node: Node, ctx: EvalContext): CellValue {
    return scalarize(this.evaluate(node, ctx), ctx.originRow, ctx.originCol);
  }
}

export { bool, CYCLE_ERR, toBoolean };

/**
 * Stack range blocks vertically into one multi-area range. Narrower
 * blocks are padded with empty cells; area metadata records each
 * block's shape so INDEX can select an area.
 */
function stackBlocks(blocks: readonly RangeValue[]): EvalValue {
  const [first] = blocks;
  if (!first) return VALUE_ERR;
  if (blocks.length === 1) return first;
  const cols = Math.max(...blocks.map((b) => b.cols));
  const totalRows = blocks.reduce((sum, b) => sum + b.rows, 0);
  if (totalRows * cols > MAX_MATERIALIZED_CELLS) return VALUE_ERR;
  const values: CellValue[] = [];
  const areas: RangeArea[] = [];
  for (const block of blocks) {
    areas.push({ rows: block.rows, cols: block.cols, offset: values.length });
    for (let r = 0; r < block.rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        values.push(c < block.cols ? (block.values[r * block.cols + c] ?? EMPTY) : EMPTY);
      }
    }
  }
  return makeRange(
    values.length / cols,
    cols,
    values,
    first.originRow,
    first.originCol,
    first.sheet,
    areas,
  );
}
