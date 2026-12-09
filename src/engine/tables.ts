/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel Table model: a named rectangular range with an optional header
 * row and totals row. Structured references (Table1[Column]) resolve
 * against this model; see docs/tables.md for the reference forms.
 */

export const TOTALS_FUNCTIONS = [
  "sum",
  "average",
  "count",
  "countNums",
  "max",
  "min",
  "stdDev",
  "var",
  "none",
] as const;

export type TotalsFunction = (typeof TOTALS_FUNCTIONS)[number];

export interface TableColumn {
  readonly name: string;
  /** Totals-row aggregation for this column; absent means none. */
  readonly totalsFunction?: TotalsFunction | undefined;
}

export interface TableModel {
  readonly name: string;
  readonly sheet: string;
  /** Full table rectangle, including header and totals rows (1-based). */
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  readonly headerRow: boolean;
  totalsRow: boolean;
  columns: TableColumn[];
  readonly styleName?: string | undefined;
}

/** Public, read-only view of a table. */
export interface TableInfo {
  readonly name: string;
  readonly sheet: string;
  /** A1 reference of the full table rectangle, for example "A1:C10". */
  readonly ref: string;
  readonly headerRow: boolean;
  readonly totalsRow: boolean;
  readonly columns: readonly TableColumn[];
  readonly styleName?: string | undefined;
}

export interface AddTableOptions {
  /** Default true. When false, columns are named Column1, Column2, ... */
  readonly headerRow?: boolean;
  /** Default false. */
  readonly totalsRow?: boolean;
  /**
   * Column definitions. When omitted and headerRow is true, names are
   * read from the header row cells; when omitted and headerRow is
   * false, columns are named Column1, Column2, ...
   */
  readonly columns?: readonly (string | TableColumn)[];
  readonly styleName?: string | undefined;
}

/** First data-body row of a table. */
export function dataStartRow(t: TableModel): number {
  return t.startRow + (t.headerRow ? 1 : 0);
}

/** Last data-body row; less than dataStartRow when the body is empty. */
export function dataEndRow(t: TableModel): number {
  return t.endRow - (t.totalsRow ? 1 : 0);
}

/** Totals row index, or undefined when the table has no totals row. */
export function totalsRowOf(t: TableModel): number | undefined {
  return t.totalsRow ? t.endRow : undefined;
}

/** Column index (0-based within the table) by name, case-insensitive. */
export function tableColumnIndex(t: TableModel, name: string): number | undefined {
  const lower = name.toLowerCase();
  const idx = t.columns.findIndex((c) => c.name.toLowerCase() === lower);
  return idx >= 0 ? idx : undefined;
}

/** True when (row, col) lies inside the table's full rectangle. */
export function tableContains(t: TableModel, row: number, col: number): boolean {
  return row >= t.startRow && row <= t.endRow && col >= t.startCol && col <= t.endCol;
}

/** True when (row, col) lies inside the table's data body. */
export function tableBodyContains(t: TableModel, row: number, col: number): boolean {
  return row >= dataStartRow(t) && row <= dataEndRow(t) && col >= t.startCol && col <= t.endCol;
}

const TABLE_NAME_RE = /^[\p{L}_\\][\p{L}\p{Nd}_.\\]*$/u;
const A1_LIKE_RE = /^\$?[A-Za-z]{1,3}\$?[0-9]+$/;
const R1C1_LIKE_RE = /^R[0-9]*C[0-9]*$/i;

/**
 * Validate a table name against Excel's rules: starts with a letter,
 * underscore, or backslash; then letters, digits, periods, and
 * underscores; not an A1 or R1C1 reference; not "C", "R", or "TRUE"/
 * "FALSE"-like single letters Excel reserves (C and R alone are
 * rejected by Excel as names).
 */
export function isValidTableName(name: string): boolean {
  if (name.length === 0 || name.length > 255) return false;
  if (!TABLE_NAME_RE.test(name)) return false;
  if (A1_LIKE_RE.test(name) || R1C1_LIKE_RE.test(name)) return false;
  const upper = name.toUpperCase();
  if (upper === "C" || upper === "R" || upper === "TRUE" || upper === "FALSE") return false;
  return true;
}

/** Make a column name unique within a table by appending a counter. */
export function uniqueColumnName(columns: readonly TableColumn[], desired: string): string {
  const taken = new Set(columns.map((c) => c.name.toLowerCase()));
  if (!taken.has(desired.toLowerCase())) return desired;
  let n = 2;
  while (taken.has(`${desired}${n}`.toLowerCase())) n += 1;
  return `${desired}${n}`;
}
