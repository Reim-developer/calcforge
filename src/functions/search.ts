/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Match and search algorithms shared by the lookup family
 * (VLOOKUP, HLOOKUP, MATCH, XLOOKUP, XMATCH, LOOKUP): exact and
 * approximate matching under Excel ordering, wildcard equality,
 * forward/reverse linear search, and binary search over sorted
 * input.
 */
import { compareValues, scalarize, toNumber } from "@/engine/coercion";
import { rangeAt, type CellValue, type RangeValue } from "@/engine/types";
import type { Node } from "@/parser/ast";
import { wildcardEqual } from "@/functions/criteria";
import type { EvalContext } from "@/functions/registry";

export function valuesEqualLoose(a: CellValue, b: CellValue): boolean {
  if (a.kind === "error" || b.kind === "error") return false;
  if (a.kind === "string" && b.kind === "string") {
    // Exact-match lookups (MATCH/VLOOKUP type 0) support wildcards
    // in the lookup text; operator prefixes stay literal.
    return wildcardEqual(b.value, a);
  }
  const c = compareValues(a, b);
  return typeof c === "number" && c === 0;
}

export function columnOf(range: RangeValue, colIndex: number): CellValue[] {
  const out: CellValue[] = [];
  for (let r = 0; r < range.rows; r += 1) out.push(rangeAt(range, r, colIndex));
  return out;
}

export function rowOf(range: RangeValue, rowIndex: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = 0; c < range.cols; c += 1) out.push(rangeAt(range, rowIndex, c));
  return out;
}

export function exactMatch(values: readonly CellValue[], target: CellValue): number {
  for (let i = 0; i < values.length; i += 1) {
    const v = values[i];
    if (v && valuesEqualLoose(v, target)) return i;
  }
  return -1;
}

export function approxMatch(values: readonly CellValue[], target: CellValue): number {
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

/**
 * XLOOKUP/XMATCH equality: type-strict (text never equals a
 * number), text case-insensitive, an empty cell equals numeric 0
 * (and an empty lookup value). Wildcard mode matches text targets
 * as patterns.
 */
export function xlookupEqual(cell: CellValue, target: CellValue, wildcard: boolean): boolean {
  if (cell.kind === "error" || target.kind === "error") return false;
  if (cell.kind === "empty") {
    return target.kind === "empty" || (target.kind === "number" && target.value === 0);
  }
  if (target.kind === "empty") return cell.kind === "number" && cell.value === 0;
  if (wildcard && target.kind === "string") return wildcardEqual(target.value, cell);
  if (cell.kind === "string" && target.kind === "string") {
    return cell.value.toUpperCase() === target.value.toUpperCase();
  }
  if (cell.kind !== target.kind) return false;
  return cell.value === target.value;
}

/** Comparison for approximate/binary search; errors sort last. */
export function searchCompare(cell: CellValue, target: CellValue): number {
  if (cell.kind === "error" || target.kind === "error") return 1;
  const c = compareValues(cell, target);
  return typeof c === "number" ? c : 1;
}

/**
 * Shared XLOOKUP/XMATCH search. Returns the 0-based index of the
 * match, or -1. Binary modes (2, -2) assume sorted input per the
 * Excel contract; on sorted input they return the same index as
 * the corresponding linear search.
 */
export function searchIndex(
  values: readonly CellValue[],
  target: CellValue,
  matchMode: number,
  searchMode: number,
): number {
  const wildcard = matchMode === 2;
  if (searchMode === 2 || searchMode === -2) {
    return binarySearchIndex(values, target, matchMode, searchMode === 2);
  }
  const order = searchMode === -1 ? [...values.keys()].reverse() : [...values.keys()];
  if (matchMode === 0 || matchMode === 2) {
    for (const i of order) {
      const v = values[i];
      if (v && xlookupEqual(v, target, wildcard)) return i;
    }
    return -1;
  }
  let bestIdx = -1;
  let bestValue: CellValue | undefined;
  for (const i of order) {
    const v = values[i];
    if (!v || v.kind === "error") continue;
    const c = searchCompare(v, target);
    if (matchMode === -1 && c <= 0) {
      if (bestValue === undefined || searchCompare(v, bestValue) > 0) {
        bestValue = v;
        bestIdx = i;
      }
    }
    if (matchMode === 1 && c >= 0) {
      if (bestValue === undefined || searchCompare(v, bestValue) < 0) {
        bestValue = v;
        bestIdx = i;
      }
    }
  }
  return bestIdx;
}

export function binarySearchIndex(
  values: readonly CellValue[],
  target: CellValue,
  matchMode: number,
  ascending: boolean,
): number {
  const n = values.length;
  const cmpAt = (i: number): number => {
    const v = values[i];
    return v ? searchCompare(v, target) : 1;
  };
  // First index whose comparison is >= 0 (ascending) or <= 0
  // (descending): the boundary between smaller and larger values.
  let lo = 0;
  let hi = n;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    const c = cmpAt(mid);
    if (ascending ? c < 0 : c > 0) lo = mid + 1;
    else hi = mid;
  }
  const boundary = lo;
  const exactAt = (i: number): boolean => {
    const v = values[i];
    return v !== undefined && xlookupEqual(v, target, matchMode === 2);
  };
  // Scan the equal-comparison run at the boundary for an exact
  // match (covers blanks comparing equal to "" targets).
  for (let i = boundary; i < n && cmpAt(i) === 0; i += 1) {
    if (exactAt(i)) return i;
  }
  if (matchMode === 0 || matchMode === 2) return -1;
  // An equal-comparison run without an exact match (for example a
  // blank against a "" target) still qualifies as <= and >=.
  if (boundary < n && cmpAt(boundary) === 0) return boundary;
  // First index of the equal-value group ending at `end`.
  const groupStart = (end: number): number => {
    const groupValue = values[end];
    let i = end;
    while (i > 0) {
      const prev = values[i - 1];
      if (!prev || !groupValue || searchCompare(prev, groupValue) !== 0) break;
      i -= 1;
    }
    return i;
  };
  if (matchMode === -1) {
    // Largest value <= target: the first element of the group just
    // before the boundary (ascending), or the boundary element
    // itself (descending).
    if (ascending) {
      if (boundary === 0) return -1;
      return groupStart(boundary - 1);
    }
    return boundary < n ? boundary : -1;
  }
  // matchMode 1: smallest value >= target.
  if (ascending) return boundary < n ? boundary : -1;
  if (boundary === 0) return -1;
  return groupStart(boundary - 1);
}

/** Parse an XLOOKUP/XMATCH mode argument; undefined when invalid. */
export function modeArg(
  ctx: EvalContext,
  node: Node | undefined,
  allowed: readonly number[],
  fallback: number,
): number | undefined {
  if (!node || node.type === "missing") return fallback;
  const v = toNumber(scalarize(ctx.evaluate(node), ctx.originRow, ctx.originCol));
  if (v.kind !== "number") return undefined;
  const mode = Math.trunc(v.value);
  return allowed.includes(mode) ? mode : undefined;
}
