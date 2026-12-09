/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Cell addresses. Rows and columns are 1-based throughout the engine.
 * A1 notation is the primary surface; R1C1 is resolved against an origin
 * cell at parse time.
 */

declare const rowBrand: unique symbol;
declare const colBrand: unique symbol;

export type RowIndex = number & { readonly [rowBrand]: "RowIndex" };
export type ColIndex = number & { readonly [colBrand]: "ColIndex" };

export function row(n: number): RowIndex {
  return n as RowIndex;
}
export function col(n: number): ColIndex {
  return n as ColIndex;
}

export interface CellCoord {
  readonly row: RowIndex;
  readonly col: ColIndex;
}

export interface RangeCoord {
  readonly sheet: string | undefined;
  readonly sheetId?: number | undefined;
  readonly startRow: RowIndex;
  readonly startCol: ColIndex;
  readonly endRow: RowIndex;
  readonly endCol: ColIndex;
}

export const MAX_ROW = 1048576;
export const MAX_COL = 16384; // XFD

export function colToLetters(c: number): string {
  let s = "";
  let n = c;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n;
}

export function coordToA1(c: CellCoord): string {
  return `${colToLetters(c.col)}${c.row}`;
}

const A1_RE = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)$/;

export interface ParsedA1 {
  readonly coord: CellCoord;
  readonly colAbsolute: boolean;
  readonly rowAbsolute: boolean;
}

export function parseA1(text: string): ParsedA1 | undefined {
  const m = A1_RE.exec(text);
  if (!m) return undefined;
  const c = lettersToCol(m[2] ?? "");
  const r = Number.parseInt(m[4] ?? "0", 10);
  if (c < 1 || c > MAX_COL || r < 1 || r > MAX_ROW) return undefined;
  return {
    coord: { row: row(r), col: col(c) },
    colAbsolute: m[1] === "$",
    rowAbsolute: m[3] === "$",
  };
}

const R1C1_RE = /^R(\[[+-]?[0-9]+\]|[0-9]*)C(\[[+-]?[0-9]+\]|[0-9]*)$/i;

export function isR1C1(text: string): boolean {
  return R1C1_RE.test(text);
}

function resolvePart(part: string, origin: number): number | undefined {
  if (part === "") return origin;
  if (part.startsWith("[")) {
    const delta = Number.parseInt(part.slice(1, -1), 10);
    return origin + delta;
  }
  return Number.parseInt(part, 10);
}

export function parseR1C1(text: string, origin: CellCoord): CellCoord | undefined {
  const m = R1C1_RE.exec(text);
  if (!m) return undefined;
  const r = resolvePart(m[1] ?? "", origin.row);
  const c = resolvePart(m[2] ?? "", origin.col);
  if (r === undefined || c === undefined) return undefined;
  if (r < 1 || r > MAX_ROW || c < 1 || c > MAX_COL) return undefined;
  return { row: row(r), col: col(c) };
}

/** Branded A1 address string accepted by the public API. */
declare const addrBrand: unique symbol;
export type CellAddress = string & { readonly [addrBrand]: "CellAddress" };

/**
 * Validate and brand an A1 cell address.
 *
 * @example
 * ```ts
 * const addr = cellAddress("B12");
 * ```
 */
export function cellAddress(text: string): CellAddress {
  const parsed = parseA1(text);
  if (!parsed) throw new Error(`invalid cell address: ${text}`);
  return coordToA1(parsed.coord) as CellAddress;
}

export function coordOf(addr: CellAddress | string): CellCoord {
  const parsed = parseA1(addr);
  if (!parsed) throw new Error(`invalid cell address: ${addr}`);
  return parsed.coord;
}

export function cellKey(sheet: string, r: number, c: number): string {
  return `${sheet}\u0000${r}\u0000${c}`;
}

export function normalizeRange(r: RangeCoord): RangeCoord {
  return {
    sheet: r.sheet,
    startRow: row(Math.min(r.startRow, r.endRow)),
    endRow: row(Math.max(r.startRow, r.endRow)),
    startCol: col(Math.min(r.startCol, r.endCol)),
    endCol: col(Math.max(r.startCol, r.endCol)),
  };
}

export function rangeContains(r: RangeCoord, sheet: string, rw: number, cl: number): boolean {
  if (r.sheet !== undefined && r.sheet !== sheet) return false;
  return rw >= r.startRow && rw <= r.endRow && cl >= r.startCol && cl <= r.endCol;
}

export function rangeCellCount(r: RangeCoord): number {
  return (r.endRow - r.startRow + 1) * (r.endCol - r.startCol + 1);
}
