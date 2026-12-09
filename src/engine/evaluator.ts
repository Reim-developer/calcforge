/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { normalizeRange, type RangeCoord } from "../parser/address.js";
import type { Node } from "../parser/ast.js";
import {
  arithmetic,
  broadcastPick,
  broadcastShape,
  compareOp,
  concatValues,
  scalarize,
  toBoolean,
  toNumber,
} from "./coercion.js";
import type { EvalContext, FunctionRegistry } from "../functions/registry.js";
import {
  bool,
  CYCLE_ERR,
  EMPTY,
  NAME_ERR,
  num,
  REF_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "./types.js";

export interface WorkbookReader {
  getCellValue(sheet: string, row: number, col: number): CellValue;
  hasSheet(sheet: string): boolean;
  /** Canonical sheet name for a case-insensitive lookup, if it exists. */
  resolveSheetName(sheet: string): string | undefined;
  resolveName(name: string): EvalValue | undefined;
  /**
   * Resolve a spill-range reference (A1#): the anchor's active spill
   * range, #SPILL! when the anchor's spill is blocked, #REF! when the
   * anchor holds no spill.
   */
  getSpillRange(sheet: string, row: number, col: number): EvalValue;
}

export class Evaluator {
  constructor(
    private readonly reader: WorkbookReader,
    private readonly registry: FunctionRegistry,
  ) {}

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
      resolveRef: (node) => this.resolveRef(node, sheet),
      readRange: (s, sr, sc, er, ec) => this.readRange(s, sr, sc, er, ec),
    };
    return ctx;
  }

  resolveRef(
    node: Node,
    currentSheet: string,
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
    return undefined;
  }

  readRange(sheet: string, sr: number, sc: number, er: number, ec: number): RangeValue {
    const rows = er - sr + 1;
    const cols = ec - sc + 1;
    const values: CellValue[] = [];
    if (!this.reader.hasSheet(sheet)) {
      for (let i = 0; i < rows * cols; i += 1) values.push(REF_ERR);
      return { kind: "range", rows, cols, values, originRow: sr, originCol: sc, sheet };
    }
    for (let r = sr; r <= er; r += 1) {
      for (let c = sc; c <= ec; c += 1) {
        values.push(this.reader.getCellValue(sheet, r, c));
      }
    }
    return { kind: "range", rows, cols, values, originRow: sr, originCol: sc, sheet };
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
        const applyBinary = (left: CellValue, right: CellValue): CellValue => {
          switch (node.op) {
            case "&":
              return concatValues(left, right);
            case "=":
            case "<>":
            case "<":
            case "<=":
            case ">":
            case ">=":
              return compareOp(node.op, left, right);
            case "+":
            case "-":
            case "*":
            case "/":
            case "^":
              return arithmetic(node.op, left, right);
          }
        };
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
          return {
            kind: "range",
            rows,
            cols,
            values,
            originRow: origin?.originRow ?? ctx.originRow,
            originCol: origin?.originCol ?? ctx.originCol,
            sheet: origin?.sheet,
          };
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
