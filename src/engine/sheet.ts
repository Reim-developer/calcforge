/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Sheet: the typed per-sheet facade over Workbook. Every method
 * delegates to the workbook with this sheet's name; the class
 * exists so callers work with a sheet handle instead of repeating
 * the sheet name on every call.
 */
import type { CellAddress } from "@/parser/address";
import type { Workbook } from "@/engine/workbook";
import type { AddTableOptions, TableInfo } from "@/engine/tables";
import type { CellInput, CellValue } from "@/engine/types";

/**
 * A single sheet. Cell access is typed: getNumber, getString, and
 * getBoolean return undefined when the cell holds another type.
 *
 * @example
 * ```ts
 * const sheet = new Workbook().sheet("Data");
 * sheet.setCell("A1", "label");
 * sheet.getString("A1"); // "label"
 * ```
 */
export class Sheet {
  constructor(
    private readonly workbook: Workbook,
    readonly name: string,
  ) {}

  setCell(address: CellAddress | string, value: CellInput): this {
    this.workbook.setCell(this.name, address, value);
    return this;
  }

  setFormula(address: CellAddress | string, formula: string): this {
    this.workbook.setFormula(this.name, address, formula);
    return this;
  }

  getValue(address: CellAddress | string): CellValue {
    return this.workbook.getValue(this.name, address);
  }

  getNumber(address: CellAddress | string): number | undefined {
    const v = this.getValue(address);
    return v.kind === "number" ? v.value : undefined;
  }

  getString(address: CellAddress | string): string | undefined {
    const v = this.getValue(address);
    return v.kind === "string" ? v.value : undefined;
  }

  getBoolean(address: CellAddress | string): boolean | undefined {
    const v = this.getValue(address);
    return v.kind === "boolean" ? v.value : undefined;
  }

  getFormula(address: CellAddress | string): string | undefined {
    return this.workbook.getFormula(this.name, address);
  }

  setNumberFormat(address: CellAddress | string, format: string | undefined): void {
    this.workbook.setNumberFormat(this.name, address, format);
  }

  getNumberFormat(address: CellAddress | string): string | undefined {
    return this.workbook.getNumberFormat(this.name, address);
  }

  addTable(name: string, ref: string, options: AddTableOptions = {}): TableInfo {
    return this.workbook.addTable(this.name, name, ref, options);
  }

  /** Merge a rectangle of cells; see Workbook.merge. */
  merge(range: string): this {
    this.workbook.merge(this.name, range);
    return this;
  }

  /** Remove a merged range; see Workbook.unmerge. */
  unmerge(range: string): this {
    this.workbook.unmerge(this.name, range);
    return this;
  }

  /** Merged ranges in A1 form, sorted by position. */
  merges(): string[] {
    return this.workbook.merges(this.name);
  }

  /** Freeze panes above and left of a cell, or clear with undefined. */
  freezePanes(cell: string | undefined): this {
    this.workbook.freezePanes(this.name, cell);
    return this;
  }

  /** The top-left unfrozen cell in A1 form, when panes are frozen. */
  frozenPanes(): string | undefined {
    return this.workbook.frozenPanes(this.name);
  }

  /** Set a column width in character units, or clear with undefined. */
  setColumnWidth(column: string | number, width: number | undefined): this {
    this.workbook.setColumnWidth(this.name, column, width);
    return this;
  }

  /** A column's custom width in character units, when set. */
  getColumnWidth(column: string | number): number | undefined {
    return this.workbook.getColumnWidth(this.name, column);
  }

  /** Set a row height in points, or clear with undefined. */
  setRowHeight(row: number, height: number | undefined): this {
    this.workbook.setRowHeight(this.name, row, height);
    return this;
  }

  /** A row's custom height in points, when set. */
  getRowHeight(row: number): number | undefined {
    return this.workbook.getRowHeight(this.name, row);
  }

  tables(): TableInfo[] {
    return this.workbook.tables().filter((t) => t.sheet === this.name);
  }

  appendTableRow(name: string, values: readonly CellInput[]): number {
    return this.workbook.appendTableRow(name, values);
  }
}
