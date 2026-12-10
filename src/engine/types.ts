/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Core value model. Every cell evaluates to exactly one {@link CellValue};
 * errors are values, never thrown across the public API.
 */
import type { LambdaValue } from "@/engine/environment";

export const ERROR_CODES = [
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#NULL!",
  "#CYCLE!",
  "#SPILL!",
  "#CALC!",
] as const;

export type ErrorCode = (typeof ERROR_CODES)[number];

const ERROR_CODE_SET: ReadonlySet<string> = new Set(ERROR_CODES);

/** True when the text is one of the {@link ERROR_CODES}. */
export function isErrorCode(text: string): text is ErrorCode {
  return ERROR_CODE_SET.has(text);
}

export type CellValue =
  | { readonly kind: "empty" }
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "string"; readonly value: string }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "error"; readonly code: ErrorCode };

/**
 * Largest number of cells one evaluation may materialize as a
 * dense range or array. Reads and constructions beyond the cap
 * fail with #VALUE! instead of allocating unbounded memory.
 */
export const MAX_MATERIALIZED_CELLS = 8_388_608;

/**
 * Largest string a formula result may hold (Excel's cell text
 * limit). Concatenation beyond the cap fails with #VALUE!.
 */
export const MAX_STRING_LENGTH = 32_767;

export const EMPTY: CellValue = { kind: "empty" };

export const num = (value: number): CellValue => ({ kind: "number", value });
export const str = (value: string): CellValue => ({ kind: "string", value });
export const bool = (value: boolean): CellValue => ({ kind: "boolean", value });
export const err = (code: ErrorCode): CellValue => ({ kind: "error", code });

export const DIV0: CellValue = err("#DIV/0!");
export const VALUE_ERR: CellValue = err("#VALUE!");
export const REF_ERR: CellValue = err("#REF!");
export const NAME_ERR: CellValue = err("#NAME?");
export const NUM_ERR: CellValue = err("#NUM!");
export const NA_ERR: CellValue = err("#N/A");
export const NULL_ERR: CellValue = err("#NULL!");
export const CYCLE_ERR: CellValue = err("#CYCLE!");
export const SPILL_ERR: CellValue = err("#SPILL!");
export const CALC_ERR: CellValue = err("#CALC!");

/** One rectangular area of a multi-area (union) range. */
export interface RangeArea {
  readonly rows: number;
  readonly cols: number;
  /** Offset of the area's first value in the stacked values array. */
  readonly offset: number;
}

/** A rectangular block of values produced by a range or array constant. */
export interface RangeValue {
  readonly kind: "range";
  readonly rows: number;
  readonly cols: number;
  /** Row-major values, length rows*cols. */
  readonly values: readonly CellValue[];
  /** Origin cell (1-based) when the range came from a sheet reference. */
  readonly originRow: number;
  readonly originCol: number;
  readonly sheet: string | undefined;
  /**
   * Areas of a multi-area union reference, stacked vertically in
   * `values` (narrower areas padded with empty cells). Present only
   * when the range came from a union of two or more areas.
   */
  readonly areas?: readonly RangeArea[];
}

export type EvalValue = CellValue | RangeValue | LambdaValue;

export function isRange(v: EvalValue): v is RangeValue {
  return v.kind === "range";
}

/** Construct a RangeValue. */
export function makeRange(
  rows: number,
  cols: number,
  values: readonly CellValue[],
  originRow: number,
  originCol: number,
  sheet?: string,
  areas?: readonly RangeArea[],
): RangeValue {
  return {
    kind: "range",
    rows,
    cols,
    values,
    originRow,
    originCol,
    sheet,
    ...(areas ? { areas } : {}),
  };
}

/** View a value as a range: ranges pass through, scalars become 1x1. */
export function asRange(v: EvalValue, originRow: number, originCol: number): RangeValue {
  if (v.kind === "range") return v;
  // A lambda is not a value a range can hold: it reads as #VALUE!.
  return makeRange(1, 1, [v.kind === "lambda" ? VALUE_ERR : v], originRow, originCol);
}

export function rangeAt(r: RangeValue, row: number, col: number): CellValue {
  if (row < 0 || col < 0 || row >= r.rows || col >= r.cols) return REF_ERR;
  return r.values[row * r.cols + col] ?? EMPTY;
}

export function assertNever(x: never): never {
  throw new Error(`unreachable: ${JSON.stringify(x)}`);
}

/** Input accepted when setting a cell through the public API. */
export type CellInput = number | string | boolean | null | CellValue;

export function toCellValue(input: CellInput): CellValue {
  if (input === null) return EMPTY;
  switch (typeof input) {
    case "number":
      return Number.isFinite(input) ? num(input) : NUM_ERR;
    case "string":
      return str(input);
    case "boolean":
      return bool(input);
    case "object":
      return input;
    case "bigint":
    case "function":
    case "symbol":
    case "undefined":
      // Unreachable for CellInput; present for switch exhaustiveness.
      return EMPTY;
  }
}
