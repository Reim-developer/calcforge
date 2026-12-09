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
  toNumber,
} from "../engine/coercion";
import {
  EMPTY,
  NA_ERR,
  num,
  rangeAt,
  REF_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "../engine/types";
import { compileCriteria } from "./criteria";
import { defineFunction, defineLazyFunction, type FunctionDef } from "./registry";

function valuesEqualLoose(a: CellValue, b: CellValue): boolean {
  if (a.kind === "error" || b.kind === "error") return false;
  if (a.kind === "string" && b.kind === "string") {
    // Lookup text matching supports wildcards in exact-match mode.
    return compileCriteria(b)(a);
  }
  const c = compareValues(a, b);
  return typeof c === "number" && c === 0;
}

function columnOf(range: RangeValue, colIndex: number): CellValue[] {
  const out: CellValue[] = [];
  for (let r = 0; r < range.rows; r += 1) out.push(rangeAt(range, r, colIndex));
  return out;
}

function rowOf(range: RangeValue, rowIndex: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = 0; c < range.cols; c += 1) out.push(rangeAt(range, rowIndex, c));
  return out;
}

function exactMatch(values: readonly CellValue[], target: CellValue): number {
  for (let i = 0; i < values.length; i += 1) {
    const v = values[i];
    if (v && valuesEqualLoose(v, target)) return i;
  }
  return -1;
}

function approxMatch(values: readonly CellValue[], target: CellValue): number {
  // Largest value <= target in ascending order (Excel semantics).
  let best = -1;
  for (let i = 0; i < values.length; i += 1) {
    const v = values[i];
    if (!v || v.kind === "error" || v.kind === "empty") continue;
    const c = compareValues(v, target);
    if (typeof c === "number" && c <= 0) best = i;
    else if (typeof c === "number" && c > 0) break;
  }
  return best;
}

export const lookupFunctions: FunctionDef[] = [
  defineLazyFunction({
    name: "VLOOKUP",
    minArgs: 3,
    maxArgs: 4,
    impl: (ctx, argNodes) => {
      const target = scalarize(
        ctx.evaluate(argNodes[0] ?? { type: "missing" }),
        ctx.originRow,
        ctx.originCol,
      );
      const rangeEval = ctx.evaluate(argNodes[1] ?? { type: "missing" });
      if (rangeEval.kind !== "range") return VALUE_ERR;
      const range = rangeEval;
      const colVal = scalarize(
        ctx.evaluate(argNodes[2] ?? { type: "missing" }),
        ctx.originRow,
        ctx.originCol,
      );
      const colIndex = colVal.kind === "number" ? colVal.value : Number.NaN;
      const approxNode = argNodes[3];
      const approx =
        !approxNode || approxNode.type === "missing"
          ? true
          : (() => {
              const v = scalarize(ctx.evaluate(approxNode), ctx.originRow, ctx.originCol);
              return v.kind === "boolean" ? v.value : v.kind === "number" ? v.value !== 0 : true;
            })();
      const col = Math.trunc(colIndex);
      if (col < 1) return VALUE_ERR;
      if (col > range.cols) return REF_ERR;
      if (target.kind === "error") return target;
      const firstCol = columnOf(range, 0);
      const useApprox = approx;
      const idx = useApprox ? approxMatch(firstCol, target) : exactMatch(firstCol, target);
      if (idx < 0) return NA_ERR;
      return rangeAt(range, idx, col - 1);
    },
  }),
  defineLazyFunction({
    name: "HLOOKUP",
    minArgs: 3,
    maxArgs: 4,
    impl: (ctx, argNodes) => {
      const target = scalarize(
        ctx.evaluate(argNodes[0] ?? { type: "missing" }),
        ctx.originRow,
        ctx.originCol,
      );
      const rangeEval = ctx.evaluate(argNodes[1] ?? { type: "missing" });
      if (rangeEval.kind !== "range") return VALUE_ERR;
      const range = rangeEval;
      const rowVal = scalarize(
        ctx.evaluate(argNodes[2] ?? { type: "missing" }),
        ctx.originRow,
        ctx.originCol,
      );
      const rowIndex = rowVal.kind === "number" ? rowVal.value : Number.NaN;
      const approxNode = argNodes[3];
      const approx =
        !approxNode || approxNode.type === "missing"
          ? true
          : (() => {
              const v = scalarize(ctx.evaluate(approxNode), ctx.originRow, ctx.originCol);
              return v.kind === "boolean" ? v.value : v.kind === "number" ? v.value !== 0 : true;
            })();
      const row = Math.trunc(rowIndex);
      if (row < 1) return VALUE_ERR;
      if (row > range.rows) return REF_ERR;
      if (target.kind === "error") return target;
      const firstRow = rowOf(range, 0);
      const idx = approx ? approxMatch(firstRow, target) : exactMatch(firstRow, target);
      if (idx < 0) return NA_ERR;
      return rangeAt(range, row - 1, idx);
    },
  }),
  defineLazyFunction({
    name: "INDEX",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const rangeNode = args[0];
      const rowNode = args[1];
      if (!rangeNode || !rowNode) return VALUE_ERR;
      const rangeEval = ctx.evaluate(rangeNode);
      if (rangeEval.kind === "error") return rangeEval;
      const range: RangeValue =
        rangeEval.kind === "range"
          ? rangeEval
          : {
              kind: "range",
              rows: 1,
              cols: 1,
              values: [rangeEval],
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            };
      const rowEval = ctx.evaluate(rowNode);
      const colNode = args[2];
      const colEval: EvalValue = colNode ? ctx.evaluate(colNode) : num(0);
      const pickOne = (rowV: CellValue, colV: CellValue): CellValue => {
        const rn = toNumber(rowV);
        if (rn.kind !== "number") return rn;
        const cn = toNumber(colV);
        if (cn.kind !== "number") return cn;
        const r = Math.trunc(rn.value);
        const c = Math.trunc(cn.value);
        if (range.rows === 1 && range.cols > 1 && c === 0) {
          if (r < 1 || r > range.cols) return REF_ERR;
          return rangeAt(range, 0, r - 1);
        }
        if (range.cols === 1 && range.rows > 1 && c === 0) {
          if (r < 1 || r > range.rows) return REF_ERR;
          return rangeAt(range, r - 1, 0);
        }
        if (r === 0 && c === 0) return VALUE_ERR;
        if (r < 0 || c < 0 || r > range.rows || c > range.cols) return REF_ERR;
        if (r === 0) return rangeAt(range, 0, c - 1);
        if (c === 0) return rangeAt(range, r - 1, 0);
        return rangeAt(range, r - 1, c - 1);
      };
      const isArr = (v: EvalValue): boolean => v.kind === "range" && v.rows * v.cols > 1;
      if (isArr(rowEval) || isArr(colEval)) {
        const { rows, cols } = broadcastShape([rowEval, colEval]);
        const values: CellValue[] = [];
        for (let r = 0; r < rows; r += 1) {
          for (let c = 0; c < cols; c += 1) {
            values.push(pickOne(broadcastPick(rowEval, r, c), broadcastPick(colEval, r, c)));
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
        } satisfies RangeValue;
      }
      const rowV = scalarize(rowEval, ctx.originRow, ctx.originCol);
      const colV = scalarize(colEval, ctx.originRow, ctx.originCol);
      const rn = toNumber(rowV);
      const cn = toNumber(colV);
      // Whole-row / whole-column forms return an array that spills.
      if (rn.kind === "number" && cn.kind === "number") {
        const r = Math.trunc(rn.value);
        const c = Math.trunc(cn.value);
        const vectorForm =
          (range.rows === 1 && range.cols > 1 && c === 0) ||
          (range.cols === 1 && range.rows > 1 && c === 0);
        if (!vectorForm) {
          if (r === 0 && c >= 1 && c <= range.cols && range.rows > 1) {
            return {
              kind: "range",
              rows: range.rows,
              cols: 1,
              values: range.values.filter((_v, i) => i % range.cols === c - 1),
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            } satisfies RangeValue;
          }
          if (c === 0 && colNode !== undefined && r >= 1 && r <= range.rows && range.cols > 1) {
            return {
              kind: "range",
              rows: 1,
              cols: range.cols,
              values: range.values.slice((r - 1) * range.cols, r * range.cols),
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            } satisfies RangeValue;
          }
        }
      }
      return pickOne(rowV, colV);
    },
  }),
  defineLazyFunction({
    name: "MATCH",
    minArgs: 2,
    maxArgs: 3,
    impl: (ctx, args) => {
      const [targetNode, rangeNode, typeNode] = args;
      if (!targetNode || !rangeNode) return VALUE_ERR;
      const target = scalarize(ctx.evaluate(targetNode), ctx.originRow, ctx.originCol);
      if (target.kind === "error") return target;
      const rangeEval = ctx.evaluate(rangeNode);
      if (rangeEval.kind === "error") return rangeEval;
      const range: RangeValue =
        rangeEval.kind === "range"
          ? rangeEval
          : {
              kind: "range",
              rows: 1,
              cols: 1,
              values: [rangeEval],
              originRow: ctx.originRow,
              originCol: ctx.originCol,
              sheet: undefined,
            };
      let type = 1;
      if (typeNode && typeNode.type !== "missing") {
        const tv = scalarize(ctx.evaluate(typeNode), ctx.originRow, ctx.originCol);
        if (tv.kind === "error") return tv;
        type = tv.kind === "number" ? Math.trunc(tv.value) : 1;
      }
      const values =
        range.cols === 1 ? columnOf(range, 0) : range.rows === 1 ? rowOf(range, 0) : undefined;
      if (!values) return NA_ERR;
      if (type === 0) {
        const idx = exactMatch(values, target);
        return idx < 0 ? NA_ERR : num(idx + 1);
      }
      if (type === 1) {
        const idx = approxMatch(values, target);
        return idx < 0 ? NA_ERR : num(idx + 1);
      }
      let best = -1;
      for (let i = 0; i < values.length; i += 1) {
        const v = values[i];
        if (!v || v.kind === "error" || v.kind === "empty") continue;
        const c = compareValues(v, target);
        if (typeof c === "number" && c >= 0) best = i;
        else if (typeof c === "number" && c < 0) break;
      }
      return best < 0 ? NA_ERR : num(best + 1);
    },
  }),
  defineLazyFunction({
    name: "XLOOKUP",
    minArgs: 3,
    maxArgs: 6,
    impl: (ctx, args) => {
      const [targetNode, lookupNode, returnNode, ifNotFoundNode, matchModeNode, searchModeNode] =
        args;
      if (!targetNode || !lookupNode || !returnNode) return VALUE_ERR;
      const target = scalarize(ctx.evaluate(targetNode), ctx.originRow, ctx.originCol);
      if (target.kind === "error") return target;
      const lookupEval = ctx.evaluate(lookupNode);
      const returnEval = ctx.evaluate(returnNode);
      if (lookupEval.kind !== "range" || returnEval.kind !== "range") return VALUE_ERR;
      const matchMode = matchModeNode
        ? (() => {
            const v = scalarize(ctx.evaluate(matchModeNode), ctx.originRow, ctx.originCol);
            return v.kind === "number" ? Math.trunc(v.value) : 0;
          })()
        : 0;
      const searchMode = searchModeNode
        ? (() => {
            const v = scalarize(ctx.evaluate(searchModeNode), ctx.originRow, ctx.originCol);
            return v.kind === "number" ? Math.trunc(v.value) : 1;
          })()
        : 1;
      const vertical = lookupEval.cols === 1;
      const values = vertical ? columnOf(lookupEval, 0) : rowOf(lookupEval, 0);
      const order = searchMode === -1 ? [...values.keys()].reverse() : [...values.keys()];
      let found = -1;
      if (matchMode === 0 || matchMode === 2) {
        for (const i of order) {
          const v = values[i];
          if (v && valuesEqualLoose(v, target)) {
            found = i;
            break;
          }
        }
      } else if (matchMode === -1 || matchMode === 1) {
        let bestIdx = -1;
        let bestCmp: number | undefined;
        for (const i of order) {
          const v = values[i];
          if (!v || v.kind === "error" || v.kind === "empty") continue;
          const c = compareValues(v, target);
          if (typeof c !== "number") continue;
          if (matchMode === -1 && c <= 0 && (bestCmp === undefined || c > bestCmp)) {
            bestCmp = c;
            bestIdx = i;
          }
          if (matchMode === 1 && c >= 0 && (bestCmp === undefined || c < bestCmp)) {
            bestCmp = c;
            bestIdx = i;
          }
        }
        found = bestIdx;
      }
      if (found < 0) {
        return ifNotFoundNode
          ? scalarize(ctx.evaluate(ifNotFoundNode), ctx.originRow, ctx.originCol)
          : NA_ERR;
      }
      return vertical ? rangeAt(returnEval, found, 0) : rangeAt(returnEval, 0, found);
    },
  }),
  defineLazyFunction({
    name: "ROW",
    minArgs: 0,
    maxArgs: 1,
    impl: (ctx, args) => {
      const node = args[0];
      if (!node) return num(ctx.originRow);
      const ref = ctx.resolveRef(node);
      return ref ? num(ref.startRow) : VALUE_ERR;
    },
  }),
  defineLazyFunction({
    name: "COLUMN",
    minArgs: 0,
    maxArgs: 1,
    impl: (ctx, args) => {
      const node = args[0];
      if (!node) return num(ctx.originCol);
      const ref = ctx.resolveRef(node);
      return ref ? num(ref.startCol) : VALUE_ERR;
    },
  }),
  defineLazyFunction({
    name: "ROWS",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const node = args[0];
      if (!node) return VALUE_ERR;
      const ref = ctx.resolveRef(node);
      if (ref) return num(ref.endRow - ref.startRow + 1);
      const v = ctx.evaluate(node);
      return v.kind === "range" ? num(v.rows) : num(1);
    },
  }),
  defineLazyFunction({
    name: "COLUMNS",
    minArgs: 1,
    maxArgs: 1,
    impl: (ctx, args) => {
      const node = args[0];
      if (!node) return VALUE_ERR;
      const ref = ctx.resolveRef(node);
      if (ref) return num(ref.endCol - ref.startCol + 1);
      const v = ctx.evaluate(node);
      return v.kind === "range" ? num(v.cols) : num(1);
    },
  }),
  defineLazyFunction({
    name: "OFFSET",
    minArgs: 3,
    maxArgs: 5,
    impl: (ctx, args) => {
      const [baseNode, rowsNode, colsNode, heightNode, widthNode] = args;
      if (!baseNode || !rowsNode || !colsNode) return VALUE_ERR;
      const base = ctx.resolveRef(baseNode);
      if (!base) return REF_ERR;
      const numArg = (node: typeof rowsNode): number | CellValue => {
        const v = scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol);
        return v.kind === "number" ? Math.trunc(v.value) : v.kind === "error" ? v : VALUE_ERR;
      };
      const dr = numArg(rowsNode);
      if (typeof dr !== "number") return dr;
      const dc = numArg(colsNode);
      if (typeof dc !== "number") return dc;
      const height = heightNode ? numArg(heightNode) : base.endRow - base.startRow + 1;
      if (typeof height !== "number") return height;
      const width = widthNode ? numArg(widthNode) : base.endCol - base.startCol + 1;
      if (typeof width !== "number") return width;
      const startRow = base.startRow + dr;
      const startCol = base.startCol + dc;
      if (startRow < 1 || startCol < 1 || height < 1 || width < 1) return REF_ERR;
      const block = ctx.readRange(
        base.sheet,
        startRow,
        startCol,
        startRow + height - 1,
        startCol + width - 1,
      );
      return scalarize(block, ctx.originRow, ctx.originCol);
    },
  }),
  defineFunction({
    name: "LOOKUP",
    args: ["value", "range"] as const,
    variadic: "range",
    impl: (_c, target, first, ...rest) => {
      if (target.kind === "error") return target;
      if (rest.length === 0) {
        // Vector form within one range: search first row/col, return last.
        if (first.rows >= first.cols) {
          const idx = approxMatch(columnOf(first, 0), target);
          return idx < 0 ? NA_ERR : rangeAt(first, idx, first.cols - 1);
        }
        const idx = approxMatch(rowOf(first, 0), target);
        return idx < 0 ? NA_ERR : rangeAt(first, first.rows - 1, idx);
      }
      const resultRange = rest[0] ?? first;
      const values = first.cols === 1 ? columnOf(first, 0) : rowOf(first, 0);
      const idx = approxMatch(values, target);
      if (idx < 0) return NA_ERR;
      return resultRange.cols === 1 ? rangeAt(resultRange, idx, 0) : rangeAt(resultRange, 0, idx);
    },
  }),
];

export { EMPTY };
