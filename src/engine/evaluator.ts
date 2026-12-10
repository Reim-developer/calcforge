/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { normalizeRange, type RangeCoord } from "@/parser/address";
import type { BinaryOp, Node, Precedents } from "@/parser/ast";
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
import type { EvalContext, FunctionRegistry } from "@/functions/registry";
import {
  ReferenceResolver,
  type ReferenceReader,
  type ResolvedRef,
} from "@/engine/reference-resolver";
import {
  bool,
  CYCLE_ERR,
  EMPTY,
  makeRange,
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
  hasSheet(sheet: string): boolean;
  /** Formula text at a cell, if it holds one. */
  formulaAt(sheet: string, row: number, col: number): string | undefined;
  /**
   * Read a rectangular range. Implementations may exploit sparsity:
   * cells without records are empty unless a spill covers them.
   */
  readRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): RangeValue;
}

export class Evaluator {
  /** Stack of dynamic-precedent collectors, one per cell evaluation. */
  private readonly dynamicStack: Precedents[][] = [];

  private readonly resolver: ReferenceResolver;

  constructor(
    private readonly reader: WorkbookReader,
    private readonly registry: FunctionRegistry,
  ) {
    this.resolver = new ReferenceResolver(reader, (node, ctx) => this.evaluate(node, ctx));
  }

  /** Begin collecting dynamic precedents for one cell evaluation. */
  beginDynamicCollection(): Precedents[] {
    const collected: Precedents[] = [];
    this.dynamicStack.push(collected);
    return collected;
  }

  /** End a collection begun by {@link beginDynamicCollection}. */
  endDynamicCollection(collected: Precedents[]): void {
    if (this.dynamicStack[this.dynamicStack.length - 1] === collected) {
      this.dynamicStack.pop();
    }
  }

  makeContext(
    sheet: string,
    originRow: number,
    originCol: number,
    now: () => Date,
    random: () => number,
  ): EvalContext {
    const ctx: EvalContext = {
      sheet,
      originRow,
      originCol,
      now,
      random,
      evaluate: (node) => this.evaluate(node, ctx),
      resolveRef: (node) => this.resolver.resolveRefCtx(node, ctx),
      readRange: (s, sr, sc, er, ec) => this.readRange(s, sr, sc, er, ec),
      formulaAt: (s, r, c) => this.reader.formulaAt(s, r, c),
      noteDynamicPrecedents: (p) => {
        this.dynamicStack[this.dynamicStack.length - 1]?.push(p);
      },
    };
    return ctx;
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

  readRange(sheet: string, sr: number, sc: number, er: number, ec: number): RangeValue {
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
        return this.reader.getCellValue(sheet, node.coord.row, node.coord.col);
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
        const values: CellValue[] = [];
        for (const sheet of span) {
          const part = this.readRange(sheet, r.startRow, r.startCol, r.endRow, r.endCol);
          for (const v of part.values) values.push(v);
        }
        const rectRows = r.endRow - r.startRow + 1;
        const rectCols = r.endCol - r.startCol + 1;
        return makeRange(span.length * rectRows, rectCols, values, r.startRow, r.startCol);
      }
      case "spillref": {
        const wanted = node.sheet ?? ctx.sheet;
        const sheet = this.reader.resolveSheetName(wanted);
        if (sheet === undefined) return REF_ERR;
        return this.reader.getSpillRange(sheet, node.coord.row, node.coord.col);
      }
      case "name": {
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
        return this.registry.callById(ctx, node.nameId, node.args);
      }
      default:
        return VALUE_ERR;
    }
  }

  /** Read rectangles and stack them vertically as one range. */
  private stackRects(rects: readonly ResolvedRef[]): EvalValue {
    const blocks = rects.map((r) =>
      this.readRange(r.sheet, r.startRow, r.startCol, r.endRow, r.endCol),
    );
    return stackBlocks(blocks);
  }

  private evaluateUnion(parts: readonly Node[], ctx: EvalContext): EvalValue {
    const blocks: RangeValue[] = [];
    for (const part of parts) {
      const rects = this.resolver.refRects(part, ctx);
      if (!Array.isArray(rects)) return rects;
      for (const r of rects) {
        blocks.push(this.readRange(r.sheet, r.startRow, r.startCol, r.endRow, r.endCol));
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
