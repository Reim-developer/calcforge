/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { MAX_COL, MAX_ROW, normalizeRange, type RangeCoord } from "@/parser/address";
import type { BinaryOp, Node, Precedents, StructuredSpecifier } from "@/parser/ast";
import { collectPrecedents } from "@/parser/ast";
import { parseFormula } from "@/parser/parser";
import {
  arithmetic,
  broadcastPick,
  broadcastShape,
  compareOp,
  concatValues,
  scalarize,
  toBoolean,
  toNumber,
  toText,
} from "@/engine/coercion";
import type { EvalContext, FunctionRegistry } from "@/functions/registry";
import {
  bool,
  CYCLE_ERR,
  EMPTY,
  makeRange,
  NAME_ERR,
  NULL_ERR,
  num,
  REF_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeArea,
  type RangeValue,
} from "@/engine/types";

/** A resolved rectangular reference on one sheet. */
export interface ResolvedRef {
  readonly sheet: string;
  readonly startRow: number;
  readonly startCol: number;
  readonly endRow: number;
  readonly endCol: number;
}

/**
 * Shift and resize a reference rectangle (OFFSET semantics). Returns
 * undefined when the result leaves the sheet bounds or a dimension is
 * not positive.
 */
export function computeOffsetRect(
  base: ResolvedRef,
  rows: number,
  cols: number,
  height: number,
  width: number,
): ResolvedRef | undefined {
  const startRow = base.startRow + rows;
  const startCol = base.startCol + cols;
  const endRow = startRow + height - 1;
  const endCol = startCol + width - 1;
  if (height < 1 || width < 1) return undefined;
  if (startRow < 1 || startCol < 1 || endRow > MAX_ROW || endCol > MAX_COL) return undefined;
  return { sheet: base.sheet, startRow, startCol, endRow, endCol };
}

/** Node types that can denote a reference (INDIRECT and ref operators). */
export function isReferenceLike(node: Node): boolean {
  switch (node.type) {
    case "reference":
    case "range":
    case "range3d":
    case "spillref":
    case "structuredref":
    case "name":
    case "intersect":
    case "union":
      return true;
    case "call":
      return node.name === "OFFSET" || node.name === "INDIRECT" || node.name === "INDEX";
    case "literal":
    case "unary":
    case "binary":
    case "array":
    case "missing":
    case "error":
      return false;
  }
}

/**
 * Parse INDIRECT reference text. In R1C1 mode (`a1` false) the text
 * must use R1C1 notation. Returns undefined for text that is not a
 * valid reference.
 */
export function parseIndirectText(
  text: string,
  a1: boolean,
  originRow: number,
  originCol: number,
): Node | undefined {
  const trimmed = text.trim();
  if (trimmed === "") return undefined;
  if (!a1) {
    const bang = trimmed.lastIndexOf("!");
    const refPart = bang >= 0 ? trimmed.slice(bang + 1) : trimmed;
    if (!/^R(\d|\[|C)/i.test(refPart)) return undefined;
  }
  let node: Node;
  try {
    node = parseFormula(trimmed, {
      origin: { row: originRow as never, col: originCol as never },
    });
  } catch {
    return undefined;
  }
  return isReferenceLike(node) ? node : undefined;
}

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
      resolveRef: (node) => this.resolveRefCtx(node, ctx),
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
    return this.resolveRefCtx(node, ctx);
  }

  /** Evaluate a node as a truncated integer argument (OFFSET/INDEX). */
  private evalIntArg(node: Node | undefined, ctx: EvalContext): number | CellValue {
    if (!node) return VALUE_ERR;
    const v = scalarize(this.evaluate(node, ctx), ctx.originRow, ctx.originCol);
    if (v.kind === "error") return v;
    const n = toNumber(v);
    return n.kind === "number" ? Math.trunc(n.value) : n;
  }

  private resolveRefCtx(node: Node, ctx: EvalContext): ResolvedRef | undefined {
    const currentSheet = ctx.sheet;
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
      const v = this.reader.resolveName(node.name);
      if (v?.kind === "range" && v.sheet !== undefined) {
        return {
          sheet: v.sheet,
          startRow: v.originRow,
          startCol: v.originCol,
          endRow: v.originRow + v.rows - 1,
          endCol: v.originCol + v.cols - 1,
        };
      }
      return undefined;
    }
    if (node.type === "structuredref") {
      const resolved = this.reader.resolveStructuredRef(
        node.table,
        node.specifiers,
        node.columnFrom,
        node.columnTo,
        currentSheet,
        ctx.originRow,
        ctx.originCol,
      );
      return "kind" in resolved ? undefined : resolved;
    }
    if (node.type === "intersect") {
      const rects = this.intersectRects(node, ctx);
      return Array.isArray(rects) && rects.length === 1 ? rects[0] : undefined;
    }
    if (node.type === "union") {
      const [first] = node.parts;
      return node.parts.length === 1 && first ? this.resolveRefCtx(first, ctx) : undefined;
    }
    if (node.type === "call" && node.name === "OFFSET") {
      const rect = this.offsetRect(node.args, ctx);
      return "kind" in rect ? undefined : rect;
    }
    if (node.type === "call" && node.name === "INDIRECT") {
      const target = this.indirectTarget(node.args, ctx);
      return target ? this.resolveRefCtx(target, ctx) : undefined;
    }
    if (node.type === "call" && node.name === "INDEX") {
      return this.indexRect(node.args, ctx);
    }
    return undefined;
  }

  /** Rectangles denoted by a reference node (union/3D give several). */
  private refRects(node: Node, ctx: EvalContext): ResolvedRef[] | CellValue {
    if (node.type === "union") {
      const out: ResolvedRef[] = [];
      for (const part of node.parts) {
        const rects = this.refRects(part, ctx);
        if (!Array.isArray(rects)) return rects;
        out.push(...rects);
      }
      return out;
    }
    if (node.type === "intersect") return this.intersectRects(node, ctx);
    if (node.type === "range3d") {
      const span = this.reader.sheetSpan(node.sheetFrom, node.sheetTo);
      if (span === undefined) return REF_ERR;
      const r = normalizeRange(node.range);
      return span.map((sheet) => ({
        sheet,
        startRow: r.startRow,
        startCol: r.startCol,
        endRow: r.endRow,
        endCol: r.endCol,
      }));
    }
    const rect = this.resolveRefCtx(node, ctx);
    if (rect) return [rect];
    const v = this.evaluate(node, ctx);
    return v.kind === "error" ? v : VALUE_ERR;
  }

  /** Overlap rectangles of an intersection, or an error value. */
  private intersectRects(
    node: Extract<Node, { type: "intersect" }>,
    ctx: EvalContext,
  ): ResolvedRef[] | CellValue {
    const left = this.refRects(node.left, ctx);
    if (!Array.isArray(left)) return left;
    const right = this.refRects(node.right, ctx);
    if (!Array.isArray(right)) return right;
    const overlaps: ResolvedRef[] = [];
    for (const l of left) {
      for (const r of right) {
        if (l.sheet !== r.sheet) continue;
        const startRow = Math.max(l.startRow, r.startRow);
        const startCol = Math.max(l.startCol, r.startCol);
        const endRow = Math.min(l.endRow, r.endRow);
        const endCol = Math.min(l.endCol, r.endCol);
        if (startRow <= endRow && startCol <= endCol) {
          overlaps.push({ sheet: l.sheet, startRow, startCol, endRow, endCol });
        }
      }
    }
    return overlaps.length > 0 ? overlaps : NULL_ERR;
  }

  /** OFFSET rectangle from its argument nodes, or an error value. */
  offsetRect(args: readonly Node[], ctx: EvalContext): ResolvedRef | CellValue {
    const [baseNode, rowsNode, colsNode, heightNode, widthNode] = args;
    if (!baseNode || !rowsNode || !colsNode) return VALUE_ERR;
    const base = this.resolveRefCtx(baseNode, ctx);
    if (!base) return REF_ERR;
    const dr = this.evalIntArg(rowsNode, ctx);
    if (typeof dr !== "number") return dr;
    const dc = this.evalIntArg(colsNode, ctx);
    if (typeof dc !== "number") return dc;
    const height = heightNode ? this.evalIntArg(heightNode, ctx) : base.endRow - base.startRow + 1;
    if (typeof height !== "number") return height;
    const width = widthNode ? this.evalIntArg(widthNode, ctx) : base.endCol - base.startCol + 1;
    if (typeof width !== "number") return width;
    return computeOffsetRect(base, dr, dc, height, width) ?? REF_ERR;
  }

  /** Parsed INDIRECT target node, registering its dynamic precedents. */
  indirectTarget(args: readonly Node[], ctx: EvalContext): Node | undefined {
    const [textNode, a1Node] = args;
    if (!textNode) return undefined;
    const textValue = scalarize(this.evaluate(textNode, ctx), ctx.originRow, ctx.originCol);
    if (textValue.kind === "error") return undefined;
    const coerced = toText(textValue);
    if (coerced.kind !== "string") return undefined;
    const textStr = coerced.value;
    let a1 = true;
    if (a1Node) {
      const flag = scalarize(this.evaluate(a1Node, ctx), ctx.originRow, ctx.originCol);
      const b = toBoolean(flag);
      if (b.kind !== "boolean") return undefined;
      a1 = b.value;
    }
    const target = parseIndirectText(textStr, a1, ctx.originRow, ctx.originCol);
    if (!target) return undefined;
    ctx.noteDynamicPrecedents?.(collectPrecedents(target));
    return target;
  }

  /** INDEX sub-rectangle from its argument nodes. */
  private indexRect(args: readonly Node[], ctx: EvalContext): ResolvedRef | undefined {
    const [baseNode, rowNode, colNode, areaNode] = args;
    if (!baseNode || !rowNode) return undefined;
    let rects = this.refRects(baseNode, ctx);
    if (!Array.isArray(rects) || rects.length === 0) return undefined;
    if (areaNode) {
      const area = this.evalIntArg(areaNode, ctx);
      if (typeof area !== "number" || area < 1 || area > rects.length) return undefined;
      const picked = rects[area - 1];
      if (!picked) return undefined;
      rects = [picked];
    } else if (rects.length > 1) {
      return undefined;
    }
    const base = rects[0];
    if (!base) return undefined;
    const baseRows = base.endRow - base.startRow + 1;
    const baseCols = base.endCol - base.startCol + 1;
    const r = this.evalIntArg(rowNode, ctx);
    if (typeof r !== "number") return undefined;
    if (!colNode) {
      if (baseRows === 1 && baseCols > 1) {
        return r >= 1 && r <= baseCols
          ? { ...base, startCol: base.startCol + r - 1, endCol: base.startCol + r - 1 }
          : undefined;
      }
      if (baseCols === 1 && baseRows > 1) {
        return r >= 1 && r <= baseRows
          ? { ...base, startRow: base.startRow + r - 1, endRow: base.startRow + r - 1 }
          : undefined;
      }
      if (r === 0) return base;
      return r >= 1 && r <= baseRows
        ? { ...base, startRow: base.startRow + r - 1, endRow: base.startRow + r - 1 }
        : undefined;
    }
    const c = this.evalIntArg(colNode, ctx);
    if (typeof c !== "number") return undefined;
    if (r === 0 && c === 0) return base;
    if (r === 0) {
      return c >= 1 && c <= baseCols
        ? { ...base, startCol: base.startCol + c - 1, endCol: base.startCol + c - 1 }
        : undefined;
    }
    if (c === 0) {
      return r >= 1 && r <= baseRows
        ? { ...base, startRow: base.startRow + r - 1, endRow: base.startRow + r - 1 }
        : undefined;
    }
    return r >= 1 && r <= baseRows && c >= 1 && c <= baseCols
      ? {
          ...base,
          startRow: base.startRow + r - 1,
          endRow: base.startRow + r - 1,
          startCol: base.startCol + c - 1,
          endCol: base.startCol + c - 1,
        }
      : undefined;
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
        const rects = this.intersectRects(node, ctx);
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
      const rects = this.refRects(part, ctx);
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
