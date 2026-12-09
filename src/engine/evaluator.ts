/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { normalizeRange, type RangeCoord } from "@/parser/address";
import type { BinaryOp, Node, Precedents, StructuredSpecifier } from "@/parser/ast";
import {
  arithmetic,
  broadcastPick,
  broadcastShape,
  compareOp,
  concatValues,
  scalarize,
  toBoolean,
  toNumber,
} from "./coercion";
import type { EvalContext, FunctionRegistry } from "@/functions/registry";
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
  type RangeValue,
} from "./types";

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

export interface WorkbookReader {
  getCellValue(sheet: string, row: number, col: number): CellValue;
  hasSheet(sheet: string): boolean;
  /** Canonical sheet name for a case-insensitive lookup, if it exists. */
  resolveSheetName(sheet: string): string | undefined;
  /**
   * Sheets covered by a 3D span SheetFrom:SheetTo, in workbook order
   * (endpoints may be written in either order). Undefined when either
   * endpoint does not exist.
   */
  sheetSpan(sheetFrom: string, sheetTo: string): string[] | undefined;
  resolveName(name: string): EvalValue | undefined;
  /**
   * Resolve a spill-range reference (A1#): the anchor's active spill
   * range, #SPILL! when the anchor's spill is blocked, #REF! when the
   * anchor holds no spill.
   */
  getSpillRange(sheet: string, row: number, col: number): EvalValue;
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
  /**
   * Resolve a structured reference to a rectangle, or an error value
   * (#REF! for unknown table/column or a missing totals row, #VALUE!
   * for a this-row reference outside the data body).
   */
  resolveStructuredRef(
    table: string | undefined,
    specifiers: readonly StructuredSpecifier[],
    columnFrom: string | undefined,
    columnTo: string | undefined,
    ctxSheet: string,
    ctxRow: number,
    ctxCol: number,
  ):
    | {
        readonly sheet: string;
        readonly startRow: number;
        readonly startCol: number;
        readonly endRow: number;
        readonly endCol: number;
      }
    | CellValue;
}

export class Evaluator {
  /** Stack of dynamic-precedent collectors, one per cell evaluation. */
  private readonly dynamicStack: Precedents[][] = [];

  constructor(
    private readonly reader: WorkbookReader,
    private readonly registry: FunctionRegistry,
  ) {}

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
      resolveRef: (node) => this.resolveRef(node, sheet, originRow, originCol),
      readRange: (s, sr, sc, er, ec) => this.readRange(s, sr, sc, er, ec),
      formulaAt: (s, r, c) => this.reader.formulaAt(s, r, c),
    };
    return ctx;
  }

  resolveRef(
    node: Node,
    currentSheet: string,
    originRow: number,
    originCol: number,
  ):
    | { sheet: string; startRow: number; startCol: number; endRow: number; endCol: number }
    | undefined {
    if (node.type === "reference") {
      return {
        sheet:
          this.reader.resolveSheetName(node.sheet ?? currentSheet) ?? node.sheet ?? currentSheet,
        startRow: node.coord.row,
        startCol: node.coord.col,
        endRow: node.coord.row,
        endCol: node.coord.col,
      };
    }
    if (node.type === "range") {
      const r = normalizeRange(node.range);
      return {
        sheet: this.reader.resolveSheetName(r.sheet ?? currentSheet) ?? r.sheet ?? currentSheet,
        startRow: r.startRow,
        startCol: r.startCol,
        endRow: r.endRow,
        endCol: r.endCol,
      };
    }
    if (node.type === "spillref") {
      const sheet =
        this.reader.resolveSheetName(node.sheet ?? currentSheet) ?? node.sheet ?? currentSheet;
      const spill = this.reader.getSpillRange(sheet, node.coord.row, node.coord.col);
      if (spill.kind !== "range") return undefined;
      return {
        sheet,
        startRow: node.coord.row,
        startCol: node.coord.col,
        endRow: node.coord.row + spill.rows - 1,
        endCol: node.coord.col + spill.cols - 1,
      };
    }
    if (node.type === "name") {
      return undefined;
    }
    if (node.type === "structuredref") {
      const resolved = this.reader.resolveStructuredRef(
        node.table,
        node.specifiers,
        node.columnFrom,
        node.columnTo,
        currentSheet,
        originRow,
        originCol,
      );
      return "kind" in resolved ? undefined : resolved;
    }
    return undefined;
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

  evaluateScalar(node: Node, ctx: EvalContext): CellValue {
    return scalarize(this.evaluate(node, ctx), ctx.originRow, ctx.originCol);
  }
}

export { bool, CYCLE_ERR, toBoolean };
