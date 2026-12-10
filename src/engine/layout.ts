/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Sheet layout state: merged ranges, frozen panes, column widths,
 * and row heights. LayoutStore owns the per-sheet layout records;
 * merge/unmerge orchestration (table overlap, spill obstruction,
 * cell clearing) stays in Workbook, which combines layout state
 * with the table and spill subsystems.
 */
import { colToLetters, MAX_COL, MAX_ROW, parseA1 } from "@/parser/address";

/** A rectangular range in 1-based sheet coordinates. */
export interface MergeRect {
  readonly startRow: number;
  readonly startCol: number;
  readonly endRow: number;
  readonly endCol: number;
}

export interface SheetLayout {
  merges: MergeRect[];
  /** Top-left unfrozen cell; undefined when panes are not frozen. */
  frozenPanes: { readonly row: number; readonly col: number } | undefined;
  columnWidths: Map<number, number>;
  rowHeights: Map<number, number>;
}

export function mergeRefOf(m: MergeRect): string {
  return `${colToLetters(m.startCol)}${m.startRow}:${colToLetters(m.endCol)}${m.endRow}`;
}

export function rectsOverlap(a: MergeRect, b: MergeRect): boolean {
  return (
    a.startRow <= b.endRow &&
    a.endRow >= b.startRow &&
    a.startCol <= b.endCol &&
    a.endCol >= b.startCol
  );
}

/** Parse an A1 rectangle ("A1:C2" or a single cell "A1"). */
export function parseRectRef(ref: string): MergeRect | undefined {
  const parts = ref.split(":");
  if (parts.length < 1 || parts.length > 2) return undefined;
  const a = parseA1(parts[0] ?? "");
  const b = parts.length === 2 ? parseA1(parts[1] ?? "") : a;
  if (!a || !b) return undefined;
  return {
    startRow: Math.min(a.coord.row, b.coord.row),
    startCol: Math.min(a.coord.col, b.coord.col),
    endRow: Math.max(a.coord.row, b.coord.row),
    endCol: Math.max(a.coord.col, b.coord.col),
  };
}

/** Resolve a column given as letters ("B") or a 1-based number. */
export function columnNumberOf(column: string | number): number {
  if (typeof column === "number") {
    if (!Number.isInteger(column) || column < 1 || column > MAX_COL) {
      throw new Error(`invalid column: ${column}`);
    }
    return column;
  }
  const parsed = parseA1(`${column}1`);
  if (!parsed) throw new Error(`invalid column: ${column}`);
  return parsed.coord.col;
}

/** Per-sheet layout records: merges, frozen panes, dimensions. */
export class LayoutStore {
  private readonly layouts = new Map<string, SheetLayout>();

  /** The layout record for a sheet, created on first use. */
  layoutOf(sheet: string): SheetLayout {
    let layout = this.layouts.get(sheet);
    if (!layout) {
      layout = {
        merges: [],
        frozenPanes: undefined,
        columnWidths: new Map(),
        rowHeights: new Map(),
      };
      this.layouts.set(sheet, layout);
    }
    return layout;
  }

  /** The layout record for a sheet, when one exists. */
  peek(sheet: string): SheetLayout | undefined {
    return this.layouts.get(sheet);
  }

  /** Merged rectangles of a sheet, sorted by position. */
  mergesOf(sheet: string): readonly MergeRect[] {
    return this.layouts.get(sheet)?.merges ?? [];
  }

  /** Merged ranges of a sheet in A1 form, sorted by position. */
  merges(sheet: string): string[] {
    return this.mergesOf(sheet).map(mergeRefOf);
  }

  /** The merge containing a cell, when the cell is merged. */
  mergeAt(sheet: string, r: number, c: number): MergeRect | undefined {
    const layout = this.layouts.get(sheet);
    if (!layout) return undefined;
    return layout.merges.find(
      (m) => r >= m.startRow && r <= m.endRow && c >= m.startCol && c <= m.endCol,
    );
  }

  /**
   * Reject a write to a cell covered by a merge (any cell of the
   * merge other than its top-left anchor).
   *
   * @throws Error when the cell is merge-covered.
   */
  assertNotMergeCovered(sheet: string, r: number, c: number): void {
    const merge = this.mergeAt(sheet, r, c);
    if (merge && (merge.startRow !== r || merge.startCol !== c)) {
      throw new Error(
        `cell ${colToLetters(c)}${r} is covered by merged range ${mergeRefOf(merge)}; write to the top-left cell instead`,
      );
    }
  }

  /** Register a merge, keeping the sheet's merges sorted by position. */
  addMerge(sheet: string, rect: MergeRect): void {
    const layout = this.layoutOf(sheet);
    layout.merges.push(rect);
    layout.merges.sort((a, b) => a.startRow - b.startRow || a.startCol - b.startCol);
  }

  /** Remove the merge exactly matching a rectangle; false when none does. */
  removeMerge(sheet: string, rect: MergeRect): boolean {
    const layout = this.layoutOf(sheet);
    const index = layout.merges.findIndex(
      (m) =>
        m.startRow === rect.startRow &&
        m.startCol === rect.startCol &&
        m.endRow === rect.endRow &&
        m.endCol === rect.endCol,
    );
    if (index < 0) return false;
    layout.merges.splice(index, 1);
    return true;
  }

  /** The top-left unfrozen cell of a sheet, when panes are frozen. */
  frozenPanesOf(sheet: string): { readonly row: number; readonly col: number } | undefined {
    return this.layouts.get(sheet)?.frozenPanes;
  }

  /** Set or clear a sheet's frozen panes (A1 clears the freeze). */
  setFrozenPanes(
    sheet: string,
    coord: { readonly row: number; readonly col: number } | undefined,
  ): void {
    this.layoutOf(sheet).frozenPanes =
      coord === undefined || (coord.row === 1 && coord.col === 1) ? undefined : coord;
  }

  /**
   * Set a column's custom width in Excel character units, or clear
   * it with undefined.
   *
   * @throws Error on an invalid column or a non-positive width.
   */
  setColumnWidth(sheet: string, column: string | number, width: number | undefined): void {
    const col = columnNumberOf(column);
    const layout = this.layoutOf(sheet);
    if (width === undefined) {
      layout.columnWidths.delete(col);
      return;
    }
    if (!Number.isFinite(width) || width <= 0) {
      throw new Error(`invalid column width: ${width}`);
    }
    layout.columnWidths.set(col, width);
  }

  /** A column's custom width in character units, when set. */
  getColumnWidth(sheet: string, column: string | number): number | undefined {
    return this.layouts.get(sheet)?.columnWidths.get(columnNumberOf(column));
  }

  /**
   * Set a row's custom height in points, or clear it with undefined.
   *
   * @throws Error on an invalid row or a negative height.
   */
  setRowHeight(sheet: string, row: number, height: number | undefined): void {
    if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) {
      throw new Error(`invalid row: ${row}`);
    }
    const layout = this.layoutOf(sheet);
    if (height === undefined) {
      layout.rowHeights.delete(row);
      return;
    }
    if (!Number.isFinite(height) || height < 0) {
      throw new Error(`invalid row height: ${height}`);
    }
    layout.rowHeights.set(row, height);
  }

  /** A row's custom height in points, when set. */
  getRowHeight(sheet: string, row: number): number | undefined {
    return this.layouts.get(sheet)?.rowHeights.get(row);
  }
}
