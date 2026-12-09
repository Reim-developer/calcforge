/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Core value model. Every cell evaluates to exactly one {@link CellValue};
 * errors are values, never thrown across the public API.
 */

export type ErrorCode =
  | "#DIV/0!"
  | "#VALUE!"
  | "#REF!"
  | "#NAME?"
  | "#NUM!"
  | "#N/A"
  | "#NULL!"
  | "#CYCLE!"
  | "#SPILL!"
  | "#CALC!";

export type CellValue =
  | { readonly kind: "empty" }
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "string"; readonly value: string }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "error"; readonly code: ErrorCode };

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
}

export type EvalValue = CellValue | RangeValue;

export function isRange(v: EvalValue): v is RangeValue {
  return v.kind === "range";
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
