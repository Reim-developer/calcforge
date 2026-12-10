/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Table engine: Excel Table definitions, structured-reference
 * resolution, totals-row computation, and table write effects
 * (header renames, auto-expansion).
 *
 * The engine owns the table models. Cell reads and writes go
 * through TableHost (the Workbook facade), so table effects reuse
 * the same write path as user writes: dirty propagation, spill
 * teardown, and volatile policy apply uniformly.
 */
import { colToLetters } from "@/parser/address";
import type { StructuredSpecifier } from "@/parser/ast";
import type { CellStore } from "@/engine/cell-store";
import { collectNumbers } from "@/engine/coercion";
import type { DependencyGraph } from "@/engine/dependency-graph";
import { mergeRefOf, parseRectRef, rectsOverlap, type LayoutStore } from "@/engine/layout";
import {
  dataEndRow,
  dataStartRow,
  isValidTableName,
  tableColumnIndex,
  tableContains,
  totalsRowOf,
  uniqueColumnName,
  type AddTableOptions,
  type TableColumn,
  type TableInfo,
  type TableModel,
} from "@/engine/tables";
import {
  CYCLE_ERR,
  EMPTY,
  err,
  num,
  REF_ERR,
  VALUE_ERR,
  type CellInput,
  type CellValue,
  isRange,
  type EvalValue,
} from "@/engine/types";

/** Workbook operations the table engine drives. */
export interface TableHost {
  addSheet(name: string): void;
  getCellValue(sheet: string, r: number, c: number): CellValue;
  readRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): EvalValue;
  setCell(sheet: string, address: string, value: CellInput): void;
  setFormula(sheet: string, address: string, formula: string): void;
}

/** SUBTOTAL codes Excel writes into totals rows (1xx: ignore hidden). */
export const SUBTOTAL_CODES: Record<string, number> = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

/** Escape a column name for use inside a structured reference. */
export function escapeColumnName(name: string): string {
  return name.replace(/([[\]#@'])/g, "'$1");
}

function tableInfoOf(t: TableModel): TableInfo {
  return {
    name: t.name,
    sheet: t.sheet,
    ref: `${colToLetters(t.startCol)}${t.startRow}:${colToLetters(t.endCol)}${t.endRow}`,
    headerRow: t.headerRow,
    totalsRow: t.totalsRow,
    columns: t.columns.map((c) => ({ ...c })),
    styleName: t.styleName,
  };
}

export class TableEngine {
  /** Tables by lower-cased name. */
  private readonly tableMap = new Map<string, TableModel>();
  /** Totals cells currently being computed (cycle guard). */
  private readonly computingTotals = new Set<string>();

  constructor(
    private readonly store: CellStore,
    private readonly layout: LayoutStore,
    private readonly graph: DependencyGraph,
    private readonly host: TableHost,
  ) {}

  /** Every table model. */
  all(): Iterable<TableModel> {
    return this.tableMap.values();
  }

  /**
   * The table a structured reference resolves against: the named
   * table, or the table containing the referencing cell when the
   * reference is unqualified.
   */
  resolve(name: string | undefined, sheet: string, r: number, c: number): TableModel | undefined {
    return name !== undefined
      ? this.tableMap.get(name.toLowerCase())
      : this.tableContaining(sheet, r, c);
  }

  /**
   * Define an Excel Table over a rectangle, for example
   * `addTable("Sheet1", "Sales", "A1:C10", { totalsRow: true })`.
   * Column names come from the header row unless given in options.
   *
   * @throws Error on an invalid name, a duplicate name, a malformed
   * reference, or overlap with an existing table.
   */
  addTable(sheet: string, name: string, ref: string, options: AddTableOptions = {}): TableInfo {
    const canonicalSheet = this.store.resolveSheetName(sheet) ?? sheet;
    if (!this.store.hasSheet(canonicalSheet)) this.host.addSheet(canonicalSheet);
    if (!isValidTableName(name)) throw new Error(`invalid table name: ${name}`);
    if (this.tableMap.has(name.toLowerCase())) throw new Error(`duplicate table name: ${name}`);
    const rect = parseRectRef(ref);
    if (!rect) throw new Error(`invalid table reference: ${ref}`);
    for (const merge of this.layout.mergesOf(canonicalSheet)) {
      if (rectsOverlap(rect, merge)) {
        throw new Error(`table ${name} overlaps merged range ${mergeRefOf(merge)}`);
      }
    }
    for (const existing of this.tableMap.values()) {
      if (existing.sheet !== canonicalSheet) continue;
      const overlaps =
        rect.startRow <= existing.endRow &&
        rect.endRow >= existing.startRow &&
        rect.startCol <= existing.endCol &&
        rect.endCol >= existing.startCol;
      if (overlaps) throw new Error(`table ${name} overlaps table ${existing.name}`);
    }
    const headerRow = options.headerRow ?? true;
    const width = rect.endCol - rect.startCol + 1;
    let columns: TableColumn[];
    if (options.columns) {
      if (options.columns.length !== width) {
        throw new Error(`table ${name}: expected ${width} columns, got ${options.columns.length}`);
      }
      columns = options.columns.map((c) => (typeof c === "string" ? { name: c } : { ...c }));
    } else if (headerRow) {
      columns = [];
      for (let c = rect.startCol; c <= rect.endCol; c += 1) {
        const v = this.host.getCellValue(canonicalSheet, rect.startRow, c);
        const label =
          v.kind === "string" && v.value !== "" ? v.value : `Column${c - rect.startCol + 1}`;
        columns.push({ name: uniqueColumnName(columns, label) });
      }
    } else {
      columns = Array.from({ length: width }, (_v, i) => ({ name: `Column${i + 1}` }));
    }
    const model: TableModel = {
      name,
      sheet: canonicalSheet,
      startRow: rect.startRow,
      startCol: rect.startCol,
      endRow: rect.endRow,
      endCol: rect.endCol,
      headerRow,
      totalsRow: options.totalsRow ?? false,
      columns,
      styleName: options.styleName,
    };
    this.tableMap.set(name.toLowerCase(), model);
    this.dirtyTableDependents(model);
    return tableInfoOf(model);
  }

  getTable(name: string): TableInfo | undefined {
    const model = this.tableMap.get(name.toLowerCase());
    return model ? tableInfoOf(model) : undefined;
  }

  tables(): TableInfo[] {
    return [...this.tableMap.values()].map(tableInfoOf);
  }

  /**
   * Append a data row to a table (above the totals row when present)
   * and return its row number. Values are literals, written across
   * the table columns from the left; missing trailing values stay
   * empty.
   *
   * @throws Error when the table does not exist.
   */
  appendTableRow(name: string, values: readonly CellInput[]): number {
    const t = this.tableMap.get(name.toLowerCase());
    if (!t) throw new Error(`unknown table: ${name}`);
    const insertRow = dataEndRow(t) + 1;
    t.endRow += 1;
    values.forEach((value, i) => {
      const c = t.startCol + i;
      if (c > t.endCol) return;
      this.host.setCell(t.sheet, `${colToLetters(c)}${insertRow}`, value);
    });
    this.dirtyTableDependents(t);
    return insertRow;
  }

  /** Internal table models (for the XLSX writer). */
  tableModels(): readonly TableModel[] {
    return [...this.tableMap.values()];
  }

  tableContaining(sheet: string, r: number, c: number): TableModel | undefined {
    for (const t of this.tableMap.values()) {
      if (t.sheet === sheet && tableContains(t, r, c)) return t;
    }
    return undefined;
  }

  resolveStructuredRef(
    table: string | undefined,
    specifiers: readonly StructuredSpecifier[],
    columnFrom: string | undefined,
    columnTo: string | undefined,
    ctxSheet: string,
    ctxRow: number,
    ctxCol: number,
  ):
    | { sheet: string; startRow: number; startCol: number; endRow: number; endCol: number }
    | CellValue {
    const model =
      table !== undefined
        ? this.tableMap.get(table.toLowerCase())
        : this.tableContaining(ctxSheet, ctxRow, ctxCol);
    if (!model) return table !== undefined ? REF_ERR : VALUE_ERR;
    // Columns.
    let startCol = model.startCol;
    let endCol = model.endCol;
    if (columnFrom !== undefined) {
      const fromIdx = tableColumnIndex(model, columnFrom);
      if (fromIdx === undefined) return REF_ERR;
      const toIdx = columnTo !== undefined ? tableColumnIndex(model, columnTo) : fromIdx;
      if (toIdx === undefined) return REF_ERR;
      startCol = model.startCol + Math.min(fromIdx, toIdx);
      endCol = model.startCol + Math.max(fromIdx, toIdx);
    }
    // Rows: the last band specifier wins; thisrow overrides the band.
    const bodyStart = dataStartRow(model);
    const bodyEnd = dataEndRow(model);
    let startRow = bodyStart;
    let endRow = bodyEnd;
    for (const spec of specifiers) {
      switch (spec) {
        case "all":
          startRow = model.startRow;
          endRow = model.endRow;
          break;
        case "data":
          startRow = bodyStart;
          endRow = bodyEnd;
          break;
        case "headers":
          if (!model.headerRow) return REF_ERR;
          startRow = model.startRow;
          endRow = model.startRow;
          break;
        case "totals": {
          const totals = totalsRowOf(model);
          if (totals === undefined) return REF_ERR;
          startRow = totals;
          endRow = totals;
          break;
        }
        case "thisrow":
          break;
      }
    }
    if (specifiers.includes("thisrow")) {
      const totals = totalsRowOf(model);
      if (ctxRow >= bodyStart && ctxRow <= bodyEnd) {
        startRow = ctxRow;
        endRow = ctxRow;
      } else if (totals !== undefined && ctxRow === totals) {
        startRow = totals;
        endRow = totals;
      } else {
        return VALUE_ERR;
      }
    }
    if (endRow < startRow) return REF_ERR;
    return { sheet: model.sheet, startRow, startCol, endRow, endCol };
  }

  /** Computed totals-row value at (r, c), when the cell is a totals cell. */
  totalsValueAt(sheet: string, r: number, c: number): CellValue | undefined {
    for (const t of this.tableMap.values()) {
      if (t.sheet !== sheet || totalsRowOf(t) !== r) continue;
      if (c < t.startCol || c > t.endCol) continue;
      const column = t.columns[c - t.startCol];
      const fn = column?.totalsFunction;
      if (!fn || fn === "none") return undefined;
      const key = `${t.name.toLowerCase()}\u0000${c}`;
      if (this.computingTotals.has(key)) return CYCLE_ERR;
      this.computingTotals.add(key);
      try {
        return this.computeTotals(t, c, fn);
      } finally {
        this.computingTotals.delete(key);
      }
    }
    return undefined;
  }

  computeTotals(t: TableModel, col: number, fn: string): CellValue {
    const start = dataStartRow(t);
    const end = dataEndRow(t);
    if (end < start) {
      return fn === "sum" || fn === "count" || fn === "countNums" || fn === "max" || fn === "min"
        ? num(0)
        : err("#DIV/0!");
    }
    const range = this.host.readRangeValues(t.sheet, start, col, end, col);
    if (!isRange(range)) return range.kind === "lambda" ? VALUE_ERR : range;
    if (fn === "count") {
      return num(range.values.filter((v) => v.kind !== "empty").length);
    }
    const collected = collectNumbers([range]);
    if (!Array.isArray(collected)) return collected;
    const xs = collected;
    switch (fn) {
      case "sum":
        return num(xs.reduce((a, b) => a + b, 0));
      case "countNums":
        return num(xs.length);
      case "max":
        return num(xs.length ? Math.max(...xs) : 0);
      case "min":
        return num(xs.length ? Math.min(...xs) : 0);
      case "average":
        return xs.length ? num(xs.reduce((a, b) => a + b, 0) / xs.length) : err("#DIV/0!");
      case "stdDev":
      case "var": {
        if (xs.length < 2) return err("#DIV/0!");
        const mean = xs.reduce((a, b) => a + b, 0) / xs.length;
        const variance = xs.reduce((a, b) => a + (b - mean) ** 2, 0) / (xs.length - 1);
        return num(fn === "var" ? variance : Math.sqrt(variance));
      }
      default:
        return VALUE_ERR;
    }
  }

  /** Dirty every formula that references the table (or sits inside it). */
  dirtyTableDependents(t: TableModel): void {
    for (const rec of this.store.allRecords()) {
      if (!rec.precedents || rec.precedents.tables.length === 0) continue;
      const hit = rec.precedents.tables.some((name) =>
        name === undefined
          ? rec.sheet === t.sheet && tableContains(t, rec.row, rec.col)
          : name.toLowerCase() === t.name.toLowerCase(),
      );
      if (hit) {
        this.graph.markDirty(rec);
        this.graph.markDependentsDirty(rec.sheet, rec.row, rec.col);
      }
    }
  }

  /**
   * Table side effects of writing a cell: header renames and expansion
   * when a non-empty value lands in the row below the table.
   */
  applyTableWriteEffects(sheet: string, r: number, c: number, nonEmpty: boolean): void {
    for (const t of this.tableMap.values()) {
      if (t.sheet !== sheet) continue;
      if (c < t.startCol || c > t.endCol) continue;
      if (t.headerRow && r === t.startRow) {
        const idx = c - t.startCol;
        const v = this.host.getCellValue(sheet, r, c);
        const label = v.kind === "string" && v.value !== "" ? v.value : `Column${idx + 1}`;
        const others = t.columns.filter((_col, i) => i !== idx);
        const renamed = uniqueColumnName(others, label);
        const existing = t.columns[idx];
        if (existing && existing.name !== renamed) {
          t.columns[idx] = { ...existing, name: renamed };
          this.dirtyTableDependents(t);
        }
      } else if (nonEmpty && r === t.endRow + 1) {
        // Writing below the table inserts a data row above the totals
        // row; the written value lands in the inserted row.
        const insertRow = dataEndRow(t) + 1;
        t.endRow += 1;
        if (insertRow !== r) {
          const source = this.store.get(sheet, r, c);
          const formula = source?.formula;
          const literal = source?.literal ?? EMPTY;
          const target = `${colToLetters(c)}${insertRow}`;
          if (formula !== undefined) this.host.setFormula(sheet, target, formula);
          else this.host.setCell(sheet, target, literal);
          this.host.setCell(sheet, `${colToLetters(c)}${r}`, null);
        }
        this.dirtyTableDependents(t);
        const totals = totalsRowOf(t);
        if (totals !== undefined) this.graph.markDependentsDirty(sheet, totals, c);
      }
    }
  }
}
