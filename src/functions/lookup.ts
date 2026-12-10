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
  toNumber,
  toText,
} from "@/engine/coercion";
import { computeOffsetRect, parseIndirectText } from "@/engine/evaluator";
import {
  asRange,
  EMPTY,
  makeRange,
  NA_ERR,
  num,
  rangeAt,
  REF_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";
import { collectPrecedents, type Node } from "@/parser/ast";
import { wildcardEqual } from "./criteria";
import { defineFunction, defineLazyFunction, type FunctionDef } from "./registry";

function collectNameNodes(node: Node): Extract<Node, { type: "name" }>[] {
  const out: Extract<Node, { type: "name" }>[] = [];
  const walk = (n: Node): void => {
    switch (n.type) {
      case "name":
        out.push(n);
        break;
      case "call":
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
        for (const row of n.rows) for (const c of row) walk(c);
        break;
      case "literal":
      case "reference":
      case "range":
      case "range3d":
      case "spillref":
      case "structuredref":
      case "missing":
      case "error":
        break;
    }
  };
  walk(node);
  return out;
}

function valuesEqualLoose(a: CellValue, b: CellValue): boolean {
  if (a.kind === "error" || b.kind === "error") return false;
  if (a.kind === "string" && b.kind === "string") {
    // Exact-match lookups (MATCH/VLOOKUP type 0) support wildcards
    // in the lookup text; operator prefixes stay literal.
    return wildcardEqual(b.value, a);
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
    maxArgs: 4,
    impl: (ctx, args) => {
      const rangeNode = args[0];
      const rowNode = args[1];
      if (!rangeNode || !rowNode) return VALUE_ERR;
      const rangeEval = ctx.evaluate(rangeNode);
      if (rangeEval.kind === "error") return rangeEval;
      let range: RangeValue = asRange(rangeEval, ctx.originRow, ctx.originCol);
      // Area selection for multi-area (union) references.
      const areaNode = args[3];
      if (range.areas && range.areas.length > 1) {
        if (!areaNode) return VALUE_ERR;
        const areaV = scalarize(ctx.evaluate(areaNode), ctx.originRow, ctx.originCol);
        const areaN = toNumber(areaV);
        if (areaN.kind !== "number") return areaN;
        const areaIndex = Math.trunc(areaN.value);
        const area = range.areas[areaIndex - 1];
        if (!area) return REF_ERR;
        const values: CellValue[] = [];
        for (let r = 0; r < area.rows; r += 1) {
          for (let c = 0; c < area.cols; c += 1) {
            values.push(range.values[area.offset + r * range.cols + c] ?? EMPTY);
          }
        }
        range = makeRange(
          area.rows,
          area.cols,
          values,
          range.originRow,
          range.originCol,
          range.sheet,
        );
      } else if (areaNode) {
        const areaV = scalarize(ctx.evaluate(areaNode), ctx.originRow, ctx.originCol);
        const areaN = toNumber(areaV);
        if (areaN.kind !== "number") return areaN;
        if (Math.trunc(areaN.value) !== 1) return REF_ERR;
      }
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
        return makeRange(rows, cols, values, ctx.originRow, ctx.originCol);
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
            return makeRange(
              range.rows,
              1,
              range.values.filter((_v, i) => i % range.cols === c - 1),
              ctx.originRow,
              ctx.originCol,
            );
          }
          if (c === 0 && colNode !== undefined && r >= 1 && r <= range.rows && range.cols > 1) {
            return makeRange(
              1,
              range.cols,
              range.values.slice((r - 1) * range.cols, r * range.cols),
              ctx.originRow,
              ctx.originCol,
            );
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
      const range: RangeValue = asRange(rangeEval, ctx.originRow, ctx.originCol);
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
    name: "INDIRECT",
    minArgs: 1,
    maxArgs: 2,
    volatile: true,
    impl: (ctx, args) => {
      const [textNode, a1Node] = args;
      if (!textNode) return VALUE_ERR;
      const textValue = scalarize(ctx.evaluate(textNode), ctx.originRow, ctx.originCol);
      if (textValue.kind === "error") return textValue;
      const coerced = toText(textValue);
      if (coerced.kind !== "string") return VALUE_ERR;
      let a1 = true;
      if (a1Node) {
        const flag = toBoolean(scalarize(ctx.evaluate(a1Node), ctx.originRow, ctx.originCol));
        if (flag.kind !== "boolean") return flag;
        a1 = flag.value;
      }
      const target = parseIndirectText(coerced.value, a1, ctx.originRow, ctx.originCol);
      if (!target) return REF_ERR;
      // A name inside the reference text that resolves to neither a
      // defined name nor a table makes the text an invalid reference.
      for (const nameNode of collectNameNodes(target)) {
        const named = ctx.evaluate(nameNode);
        if (named.kind === "error" && named.code === "#NAME?") {
          const tableValue = ctx.evaluate({
            type: "structuredref" as const,
            table: nameNode.name,
            specifiers: [],
            columnFrom: undefined,
            columnTo: undefined,
          });
          if (tableValue.kind === "error") return REF_ERR;
        }
      }
      // The resolved target becomes a real dependency until the next
      // evaluation re-resolves the text.
      ctx.noteDynamicPrecedents?.(collectPrecedents(target));
      if (target.type === "name") {
        const named = ctx.evaluate(target);
        if (named.kind !== "error" || named.code !== "#NAME?") return named;
        // A table name denotes its data body.
        const tableRef = {
          type: "structuredref" as const,
          table: target.name,
          specifiers: [],
          columnFrom: undefined,
          columnTo: undefined,
        };
        const tableValue = ctx.evaluate(tableRef);
        return tableValue.kind === "error" ? REF_ERR : tableValue;
      }
      return ctx.evaluate(target);
    },
  }),
  defineLazyFunction({
    name: "OFFSET",
    minArgs: 3,
    maxArgs: 5,
    volatile: true,
    impl: (ctx, args) => {
      const [baseNode, rowsNode, colsNode, heightNode, widthNode] = args;
      if (!baseNode || !rowsNode || !colsNode) return VALUE_ERR;
      const base = ctx.resolveRef(baseNode);
      if (!base) return REF_ERR;
      const numArg = (node: typeof rowsNode): number | CellValue => {
        const v = scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol);
        if (v.kind === "error") return v;
        const n = toNumber(v);
        return n.kind === "number" ? Math.trunc(n.value) : n;
      };
      const dr = numArg(rowsNode);
      if (typeof dr !== "number") return dr;
      const dc = numArg(colsNode);
      if (typeof dc !== "number") return dc;
      const height = heightNode ? numArg(heightNode) : base.endRow - base.startRow + 1;
      if (typeof height !== "number") return height;
      const width = widthNode ? numArg(widthNode) : base.endCol - base.startCol + 1;
      if (typeof width !== "number") return width;
      const rect = computeOffsetRect(base, dr, dc, height, width);
      if (!rect) return REF_ERR;
      ctx.noteDynamicPrecedents?.({
        cells: [],
        ranges: [
          {
            sheet: rect.sheet,
            startRow: rect.startRow as never,
            startCol: rect.startCol as never,
            endRow: rect.endRow as never,
            endCol: rect.endCol as never,
          },
        ],
        ranges3d: [],
        spillRefs: [],
        names: [],
        tables: [],
      });
      return ctx.readRange(rect.sheet, rect.startRow, rect.startCol, rect.endRow, rect.endCol);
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
