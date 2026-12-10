/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Workbook: sheets of cells, formula parsing, dependency graph with
 * incremental recalculation, cycle detection, and dynamic-array
 * spilling.
 *
 * Recalculation model: evaluating a formula cell recursively evaluates
 * its precedents first (depth-first). A cell currently on the evaluation
 * stack that is reached again forms a cycle; every cell in the cycle
 * receives #CYCLE!. Changing a cell marks its transitive dependents
 * dirty (including formulas whose ranges contain the changed cell);
 * dirty cells re-evaluate lazily on next read, or eagerly via
 * recalculate().
 *
 * Spilling: a formula whose result is an array larger than 1x1 writes
 * its values into the rectangle anchored at the formula cell. Cells in
 * the rectangle are projections of the anchor's result. A non-empty
 * cell inside the rectangle blocks the spill: the anchor yields
 * #SPILL! and no partial spill occurs. Writing into a spilled cell
 * obstructs the spill; clearing the obstruction restores it. Spill
 * ranges resize with the result; vacated cells return to empty.
 */
import {
  cellKey,
  colToLetters,
  coordOf,
  coordToA1,
  MAX_COL,
  MAX_ROW,
  normalizeRange,
  parseA1,
  rangeContains,
  type CellAddress,
  type CellCoord,
  type RangeCoord,
} from "@/parser/address";
import {
  collectPrecedents,
  type Node,
  type Precedents,
  type StructuredSpecifier,
} from "@/parser/ast";
import { collectNumbers, scalarize } from "@/engine/coercion";
import { Evaluator, type WorkbookReader } from "@/engine/evaluator";
import { arrayFunctions } from "@/functions/arrays";
import { datetimeFunctions } from "@/functions/datetime";
import { infoFunctions } from "@/functions/info";
import { logicalFunctions } from "@/functions/logical";
import { lookupFunctions } from "@/functions/lookup";
import { mathFunctions } from "@/functions/math";
import { FunctionRegistry } from "@/functions/registry";
import { statisticalFunctions } from "@/functions/statistical";
import { textFunctions } from "@/functions/text";
import { parseFormula } from "@/parser/parser";
import {
  dataEndRow,
  dataStartRow,
  isValidTableName,
  tableBodyContains,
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
  makeRange,
  NAME_ERR,
  num,
  REF_ERR,
  SPILL_ERR,
  toCellValue,
  VALUE_ERR,
  type CellInput,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";

export interface WorkbookOptions {
  /** Recalculate volatile functions on every recalculation pass. Default true. */
  readonly volatileRecalc?: boolean;
  /** Clock source for TODAY/NOW. Default: system clock. */
  readonly now?: () => Date;
  /** Random source in [0,1) for RAND family. Default: Math.random. */
  readonly random?: () => number;
  /** Additional or replacement functions. */
  readonly functions?: FunctionRegistry;
}

interface SpillState {
  readonly rows: number;
  readonly cols: number;
  /** Materialized values (empty elements become 0), row-major. */
  readonly values: readonly CellValue[];
}

interface MergeRect {
  readonly startRow: number;
  readonly startCol: number;
  readonly endRow: number;
  readonly endCol: number;
}

interface SheetLayout {
  merges: MergeRect[];
  /** Top-left unfrozen cell; undefined when panes are not frozen. */
  frozenPanes: { readonly row: number; readonly col: number } | undefined;
  columnWidths: Map<number, number>;
  rowHeights: Map<number, number>;
}

function mergeRefOf(m: MergeRect): string {
  return `${colToLetters(m.startCol)}${m.startRow}:${colToLetters(m.endCol)}${m.endRow}`;
}

function rectsOverlap(a: MergeRect, b: MergeRect): boolean {
  return (
    a.startRow <= b.endRow &&
    a.endRow >= b.startRow &&
    a.startCol <= b.endCol &&
    a.endCol >= b.startCol
  );
}

interface CellRecord {
  readonly sheet: string;
  readonly row: number;
  readonly col: number;
  formula: string | undefined;
  ast: Node | undefined;
  precedents: Precedents | undefined;
  /** Precedents resolved at evaluation time (INDIRECT/OFFSET targets). */
  dynamicPrecedents: Precedents | undefined;
  literal: CellValue;
  cached: CellValue;
  dirty: boolean;
  volatile: boolean;
  /** Volatile itself or (transitively) dependent on a volatile cell. */
  volatileAffected: boolean;
  parseError: boolean;
  /** Active spill owned by this cell, when its result is an array. */
  spill: SpillState | undefined;
  /** Rectangle size of the most recent spill attempt (clamped to sheet). */
  spillAttempt: { readonly rows: number; readonly cols: number } | undefined;
  /** True when the spill attempt forms a cycle through its own rectangle. */
  spillCycle: boolean;
  /** Key of the spill anchor covering this cell, if any. */
  spillOwner: string | undefined;
  /** Number format code (for example "yyyy-mm-dd"), when set. */
  numberFormat: string | undefined;
}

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

/**
 * A workbook of sheets with formula calculation.
 *
 * @example
 * ```ts
 * const wb = new Workbook();
 * const sheet = wb.sheet("Sheet1");
 * sheet.setCell("A1", 2);
 * sheet.setFormula("A2", "A1*3");
 * sheet.getNumber("A2"); // 6
 * ```
 *
 * The complete, test-executed example:
 * {@includeCode ../../examples/basic.ts}
 */
export interface SheetSnapshot {
  readonly name: string;
  readonly cells: readonly SnapshotCell[];
  /** Merged ranges in A1 form, for example "A1:C2". */
  readonly merges: readonly string[];
  /** Top-left unfrozen cell in A1 form, when panes are frozen. */
  readonly frozenPanes: string | undefined;
  /** Custom column widths in Excel character units, by 1-based column. */
  readonly columnWidths: readonly { readonly column: number; readonly width: number }[];
  /** Custom row heights in points, by 1-based row. */
  readonly rowHeights: readonly { readonly row: number; readonly height: number }[];
}

export interface SnapshotCell {
  readonly row: number;
  readonly col: number;
  readonly address: string;
  /** Formula text without a leading "=", when the cell holds one. */
  readonly formula: string | undefined;
  /** Current computed or literal value. */
  readonly value: CellValue;
  readonly numberFormat: string | undefined;
  /** Array-formula range for spill anchors, for example "B2:B5". */
  readonly arrayRef: string | undefined;
}

export interface WorkbookSnapshot {
  readonly sheets: readonly SheetSnapshot[];
  readonly tables: readonly TableInfo[];
  readonly definedNames: readonly { readonly name: string; readonly value: EvalValue }[];
}

export class Workbook implements WorkbookReader {
  private readonly sheets = new Map<string, Map<string, CellRecord>>();
  private readonly sheetOrder: string[] = [];
  /** Per-sheet layout: merges, frozen panes, column widths, row heights. */
  private readonly layouts = new Map<string, SheetLayout>();
  /** Tables by lower-cased name. */
  private readonly tableMap = new Map<string, TableModel>();
  /** Totals cells currently being computed (cycle guard). */
  private readonly computingTotals = new Set<string>();
  private readonly definedNames = new Map<string, EvalValue>();
  private readonly registry: FunctionRegistry;
  private readonly evaluator: Evaluator;
  private readonly volatileRecalc: boolean;
  private readonly nowFn: () => Date;
  private readonly randomFn: () => number;
  /** Evaluation stack for cycle detection: keys currently evaluating. */
  private readonly evaluating = new Set<string>();
  /** Per-evaluation read sets, for spill-cycle detection. */
  private readonly readFrames: Set<string>[] = [];
  /** Lazily built dependents index; invalidated when formulas change. */
  private dependentsIndex: Map<string, CellRecord[]> | undefined;
  private rangeDependents: CellRecord[] = [];
  /** Anchors with a spill attempt; their rectangles watch for changes. */
  private spillWatch: CellRecord[] = [];
  /**
   * True when some formula cell is dirty (or volatile) and might spill
   * over cells being read. Guards evaluatePotentialAnchors so reading
   * large empty ranges does not rescan every record per cell.
   */
  private dirtyAnchorsPending = false;
  private readonly cycleMembers = new Set<string>();
  /** True once any formula contains a volatile function. */
  private hasVolatile = false;

  constructor(options: WorkbookOptions = {}) {
    this.registry = options.functions ?? defaultRegistry();
    this.evaluator = new Evaluator(this, this.registry);
    this.volatileRecalc = options.volatileRecalc ?? true;
    this.nowFn = options.now ?? (() => new Date());
    this.randomFn = options.random ?? Math.random;
    this.addSheet("Sheet1");
  }

  // --- sheet management -------------------------------------------------

  addSheet(name: string): Sheet {
    if (!this.sheets.has(name)) {
      this.sheets.set(name, new Map());
      this.sheetOrder.push(name);
      // A new sheet can fall inside existing 3D spans: re-evaluate
      // every formula holding a 3D reference.
      for (const sheetMap of this.sheets.values()) {
        for (const rec of sheetMap.values()) {
          if (rec.precedents?.ranges3d.length) {
            rec.dirty = true;
            this.markDependentsDirty(rec.sheet, rec.row, rec.col);
          }
        }
      }
      this.dependentsIndex = undefined;
      this.dirtyVolatileAffected();
    }
    return new Sheet(this, name);
  }

  sheet(name: string): Sheet {
    if (!this.sheets.has(name)) this.addSheet(name);
    return new Sheet(this, name);
  }

  sheetNames(): string[] {
    return [...this.sheetOrder];
  }

  hasSheet(sheet: string): boolean {
    return this.resolveSheetName(sheet) !== undefined;
  }

  resolveSheetName(sheet: string): string | undefined {
    if (this.sheets.has(sheet)) return sheet;
    const lower = sheet.toLowerCase();
    for (const name of this.sheetOrder) {
      if (name.toLowerCase() === lower) return name;
    }
    return undefined;
  }

  sheetSpan(sheetFrom: string, sheetTo: string): string[] | undefined {
    const from = this.resolveSheetName(sheetFrom);
    const to = this.resolveSheetName(sheetTo);
    if (from === undefined || to === undefined) return undefined;
    const i = this.sheetOrder.indexOf(from);
    const j = this.sheetOrder.indexOf(to);
    return this.sheetOrder.slice(Math.min(i, j), Math.max(i, j) + 1);
  }

  // --- defined names ------------------------------------------------------

  defineName(name: string, value: CellInput | EvalValue): void {
    this.definedNames.set(
      name.toUpperCase(),
      typeof value === "object" && value !== null && "kind" in value ? value : toCellValue(value),
    );
    // Formulas referencing the name (statically or through INDIRECT)
    // re-evaluate against the new value.
    const upper = name.toUpperCase();
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        const p = effectivePrecedents(rec);
        if (p?.names.some((n) => n.toUpperCase() === upper)) {
          rec.dirty = true;
          this.dirtyAnchorsPending = true;
          this.markDependentsDirty(rec.sheet, rec.row, rec.col);
        }
      }
    }
    this.dirtyVolatileAffected();
  }

  resolveName(name: string): EvalValue | undefined {
    const direct = this.definedNames.get(name.toUpperCase());
    if (direct !== undefined) return direct;
    const bang = name.indexOf("!");
    if (bang > 0) {
      return this.definedNames.get(name.slice(bang + 1).toUpperCase());
    }
    return undefined;
  }

  // --- tables -------------------------------------------------------------

  /**
   * Define an Excel Table over a rectangle, for example
   * `addTable("Sheet1", "Sales", "A1:C10", { totalsRow: true })`.
   * Column names come from the header row unless given in options.
   *
   * @throws Error on an invalid name, a duplicate name, a malformed
   * reference, or overlap with an existing table.
   */
  addTable(sheet: string, name: string, ref: string, options: AddTableOptions = {}): TableInfo {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.sheets.has(canonicalSheet)) this.addSheet(canonicalSheet);
    if (!isValidTableName(name)) throw new Error(`invalid table name: ${name}`);
    if (this.tableMap.has(name.toLowerCase())) throw new Error(`duplicate table name: ${name}`);
    const rect = parseTableRef(ref);
    if (!rect) throw new Error(`invalid table reference: ${ref}`);
    for (const merge of this.layouts.get(canonicalSheet)?.merges ?? []) {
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
        const v = this.getCellValue(canonicalSheet, rect.startRow, c);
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
      this.setCell(t.sheet, `${colToLetters(c)}${insertRow}`, value);
    });
    this.dirtyTableDependents(t);
    return insertRow;
  }

  /** Internal table models (for the XLSX writer). */
  tableModels(): readonly TableModel[] {
    return [...this.tableMap.values()];
  }

  /**
   * A write-oriented snapshot of the workbook: every stored cell with
   * its formula, current value, and number format, plus tables and
   * defined names. Spill anchors carry their array range; covered
   * cells carry projected values without formulas. Totals cells
   * without explicit content appear as SUBTOTAL formulas, matching
   * how Excel stores them.
   */
  snapshot(): WorkbookSnapshot {
    const sheets: SheetSnapshot[] = [];
    for (const name of this.sheetOrder) {
      const sheetMap = this.sheets.get(name);
      const cells: SnapshotCell[] = [];
      const seen = new Set<string>();
      if (sheetMap) {
        const records = [...sheetMap.values()].sort((a, b) => a.row - b.row || a.col - b.col);
        for (const rec of records) {
          const isFormula = rec.formula !== undefined;
          const value = this.getCellValue(name, rec.row, rec.col);
          const hasContent =
            isFormula || rec.literal.kind !== "empty" || rec.spillOwner !== undefined;
          if (!hasContent && rec.numberFormat === undefined) continue;
          seen.add(cellKey(name, rec.row, rec.col));
          let arrayRef: string | undefined;
          if (rec.spill && rec.spill.rows * rec.spill.cols > 1) {
            arrayRef = `${coordToA1({ row: rec.row as never, col: rec.col as never })}:${coordToA1({ row: (rec.row + rec.spill.rows - 1) as never, col: (rec.col + rec.spill.cols - 1) as never })}`;
          }
          cells.push({
            row: rec.row,
            col: rec.col,
            address: coordToA1({ row: rec.row as never, col: rec.col as never }),
            formula: isFormula ? (rec.formula ?? "").replace(/^=/, "") : undefined,
            value,
            numberFormat: rec.numberFormat,
            arrayRef,
          });
        }
      }
      // Totals cells computed from totalsRowFunction have no record;
      // materialize them as SUBTOTAL formulas.
      for (const t of this.tableMap.values()) {
        if (t.sheet !== name) continue;
        const totals = totalsRowOf(t);
        if (totals === undefined) continue;
        t.columns.forEach((column, i) => {
          const c = t.startCol + i;
          if (seen.has(cellKey(name, totals, c))) return;
          const fn = column.totalsFunction;
          if (!fn || fn === "none") return;
          const value = this.totalsValueAt(name, totals, c);
          if (value === undefined) return;
          cells.push({
            row: totals,
            col: c,
            address: coordToA1({ row: totals as never, col: c as never }),
            formula: `SUBTOTAL(${SUBTOTAL_CODES[fn]},${t.name}[${escapeColumnName(column.name)}])`,
            value,
            numberFormat: undefined,
            arrayRef: undefined,
          });
        });
      }
      cells.sort((a, b) => a.row - b.row || a.col - b.col);
      const layout = this.layouts.get(name);
      sheets.push({
        name,
        cells,
        merges: (layout?.merges ?? []).map(mergeRefOf),
        frozenPanes: layout?.frozenPanes
          ? `${colToLetters(layout.frozenPanes.col)}${layout.frozenPanes.row}`
          : undefined,
        columnWidths: [...(layout?.columnWidths ?? [])]
          .map(([column, width]) => ({ column, width }))
          .sort((a, b) => a.column - b.column),
        rowHeights: [...(layout?.rowHeights ?? [])]
          .map(([row, height]) => ({ row, height }))
          .sort((a, b) => a.row - b.row),
      });
    }
    return {
      sheets,
      tables: this.tables(),
      definedNames: [...this.definedNames].map(([name, value]) => ({ name, value })),
    };
  }

  private tableContaining(sheet: string, r: number, c: number): TableModel | undefined {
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
  private totalsValueAt(sheet: string, r: number, c: number): CellValue | undefined {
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

  private computeTotals(t: TableModel, col: number, fn: string): CellValue {
    const start = dataStartRow(t);
    const end = dataEndRow(t);
    if (end < start) {
      return fn === "sum" || fn === "count" || fn === "countNums" || fn === "max" || fn === "min"
        ? num(0)
        : err("#DIV/0!");
    }
    const range = this.readRangeValues(t.sheet, start, col, end, col);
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
  private dirtyTableDependents(t: TableModel): void {
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (!rec.precedents || rec.precedents.tables.length === 0) continue;
        const hit = rec.precedents.tables.some((name) =>
          name === undefined
            ? rec.sheet === t.sheet && tableContains(t, rec.row, rec.col)
            : name.toLowerCase() === t.name.toLowerCase(),
        );
        if (hit) {
          rec.dirty = true;
          this.dirtyAnchorsPending = true;
          this.markDependentsDirty(rec.sheet, rec.row, rec.col);
        }
      }
    }
  }

  /**
   * Table side effects of writing a cell: header renames and expansion
   * when a non-empty value lands in the row below the table.
   */
  private applyTableWriteEffects(sheet: string, r: number, c: number, nonEmpty: boolean): void {
    for (const t of this.tableMap.values()) {
      if (t.sheet !== sheet) continue;
      if (c < t.startCol || c > t.endCol) continue;
      if (t.headerRow && r === t.startRow) {
        const idx = c - t.startCol;
        const v = this.getCellValue(sheet, r, c);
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
          const source = this.sheets.get(sheet)?.get(cellKey(sheet, r, c));
          const formula = source?.formula;
          const literal = source?.literal ?? EMPTY;
          const target = `${colToLetters(c)}${insertRow}`;
          if (formula !== undefined) this.setFormula(sheet, target, formula);
          else this.setCell(sheet, target, literal);
          this.setCell(sheet, `${colToLetters(c)}${r}`, null);
        }
        this.dirtyTableDependents(t);
        const totals = totalsRowOf(t);
        if (totals !== undefined) this.markDependentsDirty(sheet, totals, c);
      }
    }
  }

  // --- cell access --------------------------------------------------------

  private record(sheet: string, r: number, c: number): CellRecord {
    let sheetMap = this.sheets.get(sheet);
    if (!sheetMap) {
      this.addSheet(sheet);
      sheetMap = this.sheets.get(sheet);
    }
    const key = cellKey(sheet, r, c);
    let rec = sheetMap?.get(key);
    if (!rec) {
      rec = {
        sheet,
        row: r,
        col: c,
        formula: undefined,
        ast: undefined,
        precedents: undefined,
        dynamicPrecedents: undefined,
        literal: EMPTY,
        cached: EMPTY,
        dirty: false,
        volatile: false,
        volatileAffected: false,
        parseError: false,
        spill: undefined,
        spillAttempt: undefined,
        spillCycle: false,
        spillOwner: undefined,
        numberFormat: undefined,
      };
      sheetMap?.set(key, rec);
    }
    return rec;
  }

  setCell(sheet: string, address: CellAddress | string, value: CellInput): void {
    const coord = coordOf(address);
    this.assertNotMergeCovered(sheet, coord.row, coord.col);
    const rec = this.record(sheet, coord.row, coord.col);
    const oldRect = rec.spill ?? rec.spillAttempt;
    this.teardownSpill(rec);
    rec.spillAttempt = undefined;
    rec.spillCycle = false;
    rec.formula = undefined;
    rec.ast = undefined;
    rec.precedents = undefined;
    rec.dynamicPrecedents = undefined;
    rec.volatile = false;
    rec.volatileAffected = false;
    rec.parseError = false;
    rec.literal = toCellValue(value);
    rec.cached = rec.literal;
    rec.dirty = false;
    this.dirtyRectDependents(rec, [oldRect]);
    this.markDependentsDirty(sheet, coord.row, coord.col);
    this.applyTableWriteEffects(sheet, coord.row, coord.col, rec.literal.kind !== "empty");
    this.dirtyVolatileAffected();
  }

  setFormula(sheet: string, address: CellAddress | string, formula: string): void {
    const coord = coordOf(address);
    this.assertNotMergeCovered(sheet, coord.row, coord.col);
    const rec = this.record(sheet, coord.row, coord.col);
    const oldRect = rec.spill ?? rec.spillAttempt;
    this.teardownSpill(rec);
    rec.spillAttempt = undefined;
    rec.spillCycle = false;
    const body = formula.startsWith("=") ? formula.slice(1) : formula;
    rec.formula = body;
    rec.literal = EMPTY;
    try {
      rec.ast = parseFormula(body, { origin: coord });
      rec.precedents = collectPrecedents(rec.ast);
      rec.dynamicPrecedents = undefined;
      rec.parseError = false;
      rec.volatile = this.astIsVolatile(rec.ast);
      if (rec.volatile) this.hasVolatile = true;
    } catch {
      rec.ast = undefined;
      rec.precedents = undefined;
      rec.dynamicPrecedents = undefined;
      rec.parseError = true;
      rec.volatile = false;
    }
    rec.dirty = true;
    this.dirtyAnchorsPending = true;
    this.dependentsIndex = undefined;
    this.dirtyRectDependents(rec, [oldRect]);
    this.markDependentsDirty(sheet, coord.row, coord.col);
    this.applyTableWriteEffects(sheet, coord.row, coord.col, true);
    this.dirtyVolatileAffected();
  }

  getFormula(sheet: string, address: CellAddress | string): string | undefined {
    const coord = coordOf(address);
    const rec = this.sheets.get(sheet)?.get(cellKey(sheet, coord.row, coord.col));
    return rec?.formula;
  }

  formulaAt(sheet: string, r: number, c: number): string | undefined {
    return this.sheets.get(sheet)?.get(cellKey(sheet, r, c))?.formula;
  }

  /**
   * Set (or clear, with undefined) a cell's number format code, for
   * example "yyyy-mm-dd" or "#,##0.00". The format affects display
   * and XLSX round-trips, never the stored value.
   */
  setNumberFormat(sheet: string, address: CellAddress | string, format: string | undefined): void {
    const coord = coordOf(address);
    const rec = this.record(sheet, coord.row, coord.col);
    rec.numberFormat = format;
  }

  getNumberFormat(sheet: string, address: CellAddress | string): string | undefined {
    const coord = coordOf(address);
    return this.sheets.get(sheet)?.get(cellKey(sheet, coord.row, coord.col))?.numberFormat;
  }

  // --- sheet layout ---------------------------------------------------------

  private layoutOf(sheet: string): SheetLayout {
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

  /** The merge containing a cell, when the cell is merged. */
  private mergeAt(sheet: string, r: number, c: number): MergeRect | undefined {
    const layout = this.layouts.get(sheet);
    if (!layout) return undefined;
    return layout.merges.find(
      (m) => r >= m.startRow && r <= m.endRow && c >= m.startCol && c <= m.endCol,
    );
  }

  private assertNotMergeCovered(sheet: string, r: number, c: number): void {
    const merge = this.mergeAt(sheet, r, c);
    if (merge && (merge.startRow !== r || merge.startCol !== c)) {
      throw new Error(
        `cell ${colToLetters(c)}${r} is covered by merged range ${mergeRefOf(merge)}; write to the top-left cell instead`,
      );
    }
  }

  private dirtySpillWatchersIntersecting(sheet: string, rect: MergeRect): void {
    for (const rec of this.spillWatch) {
      if (rec.sheet !== sheet) continue;
      const attempt = rec.spillAttempt ?? rec.spill;
      if (!attempt) continue;
      const spillRect: MergeRect = {
        startRow: rec.row,
        startCol: rec.col,
        endRow: rec.row + attempt.rows - 1,
        endCol: rec.col + attempt.cols - 1,
      };
      if (rectsOverlap(spillRect, rect)) {
        rec.dirty = true;
        this.dirtyAnchorsPending = true;
      }
    }
  }

  /**
   * Merge a rectangle of cells, for example `merge("Sheet1",
   * "A1:C2")`. The top-left cell keeps its content; every other
   * cell in the rectangle is cleared and reads as empty.
   *
   * @throws Error when the range is malformed or covers fewer
   * than two cells, overlaps an existing merge or table, or
   * covers spilled cells.
   */
  merge(sheet: string, range: string): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.sheets.has(canonicalSheet)) this.addSheet(canonicalSheet);
    const rect = parseTableRef(range);
    if (!rect) throw new Error(`invalid merge range: ${range}`);
    if (rect.startRow === rect.endRow && rect.startCol === rect.endCol) {
      throw new Error(`merge range must cover at least two cells: ${range}`);
    }
    const layout = this.layoutOf(canonicalSheet);
    for (const existing of layout.merges) {
      if (rectsOverlap(rect, existing)) {
        throw new Error(`merge ${range} overlaps merged range ${mergeRefOf(existing)}`);
      }
    }
    for (const t of this.tableMap.values()) {
      if (t.sheet !== canonicalSheet) continue;
      const tableRect: MergeRect = {
        startRow: t.startRow,
        startCol: t.startCol,
        endRow: t.endRow,
        endCol: t.endCol,
      };
      if (rectsOverlap(rect, tableRect)) {
        throw new Error(`merge ${range} overlaps table ${t.name}`);
      }
    }
    const sheetMap = this.sheets.get(canonicalSheet);
    for (let r = rect.startRow; r <= rect.endRow; r += 1) {
      for (let c = rect.startCol; c <= rect.endCol; c += 1) {
        const rec = sheetMap?.get(cellKey(canonicalSheet, r, c));
        if (rec?.spillOwner !== undefined || (rec?.spill && rec.spill.rows * rec.spill.cols > 1)) {
          throw new Error(`merge ${range} covers spilled cells`);
        }
      }
    }
    // Clear covered cells before registering the merge so the
    // covered-cell write guard does not reject the clearing.
    for (let r = rect.startRow; r <= rect.endRow; r += 1) {
      for (let c = rect.startCol; c <= rect.endCol; c += 1) {
        if (r === rect.startRow && c === rect.startCol) continue;
        const rec = sheetMap?.get(cellKey(canonicalSheet, r, c));
        if (rec && (rec.formula !== undefined || rec.literal.kind !== "empty")) {
          this.setCell(canonicalSheet, `${colToLetters(c)}${r}`, null);
        }
      }
    }
    layout.merges.push(rect);
    layout.merges.sort((a, b) => a.startRow - b.startRow || a.startCol - b.startCol);
    this.dirtySpillWatchersIntersecting(canonicalSheet, rect);
  }

  /**
   * Remove a merged range. The range must match an existing
   * merge exactly.
   *
   * @throws Error when no merge matches the range.
   */
  unmerge(sheet: string, range: string): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    const rect = parseTableRef(range);
    if (!rect) throw new Error(`invalid merge range: ${range}`);
    const layout = this.layoutOf(canonicalSheet);
    const index = layout.merges.findIndex(
      (m) =>
        m.startRow === rect.startRow &&
        m.startCol === rect.startCol &&
        m.endRow === rect.endRow &&
        m.endCol === rect.endCol,
    );
    if (index < 0) throw new Error(`no merged range matches ${range}`);
    layout.merges.splice(index, 1);
    this.dirtySpillWatchersIntersecting(canonicalSheet, rect);
  }

  /** Merged ranges of a sheet in A1 form, sorted by position. */
  merges(sheet: string): string[] {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    return (this.layouts.get(canonicalSheet)?.merges ?? []).map(mergeRefOf);
  }

  /**
   * Freeze panes above and left of the given cell (for example
   * "B2" freezes row 1 and column A), or clear frozen panes
   * with undefined. Freezing at "A1" clears the freeze.
   */
  freezePanes(sheet: string, cell: string | undefined): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.sheets.has(canonicalSheet)) this.addSheet(canonicalSheet);
    const layout = this.layoutOf(canonicalSheet);
    if (cell === undefined) {
      layout.frozenPanes = undefined;
      return;
    }
    const coord = coordOf(cell);
    layout.frozenPanes =
      coord.row === 1 && coord.col === 1 ? undefined : { row: coord.row, col: coord.col };
  }

  /** The top-left unfrozen cell in A1 form, when panes are frozen. */
  frozenPanes(sheet: string): string | undefined {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    const frozen = this.layouts.get(canonicalSheet)?.frozenPanes;
    return frozen ? `${colToLetters(frozen.col)}${frozen.row}` : undefined;
  }

  /**
   * Set a column's custom width in Excel character units (the
   * width of the digit "0" in the standard font), or clear it
   * with undefined. The column is given as letters ("B") or a
   * 1-based number.
   *
   * @throws Error on an invalid column or a non-positive width.
   */
  setColumnWidth(sheet: string, column: string | number, width: number | undefined): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.sheets.has(canonicalSheet)) this.addSheet(canonicalSheet);
    const col = columnNumberOf(column);
    const layout = this.layoutOf(canonicalSheet);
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
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    return this.layouts.get(canonicalSheet)?.columnWidths.get(columnNumberOf(column));
  }

  /**
   * Set a row's custom height in points, or clear it with
   * undefined.
   *
   * @throws Error on an invalid row or a negative height.
   */
  setRowHeight(sheet: string, row: number, height: number | undefined): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.sheets.has(canonicalSheet)) this.addSheet(canonicalSheet);
    if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) {
      throw new Error(`invalid row: ${row}`);
    }
    const layout = this.layoutOf(canonicalSheet);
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
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    return this.layouts.get(canonicalSheet)?.rowHeights.get(row);
  }

  getValue(sheet: string, address: CellAddress | string): CellValue {
    const coord = coordOf(address);
    return this.getCellValue(sheet, coord.row, coord.col);
  }

  // --- WorkbookReader -----------------------------------------------------

  getCellValue(sheet: string, r: number, c: number): CellValue {
    const key = cellKey(sheet, r, c);
    for (const frame of this.readFrames) frame.add(key);
    let rec = this.sheets.get(sheet)?.get(key);
    let owner = this.spillOwnerOf(sheet, r, c, rec);
    if (
      !owner &&
      (!rec || (rec.ast === undefined && !rec.parseError && rec.literal.kind === "empty"))
    ) {
      // The cell may be covered by a spill whose anchor has not been
      // evaluated yet (or whose spill grew past its last attempt):
      // evaluate dirty anchors above-left, then look again.
      this.evaluatePotentialAnchors(sheet, r, c);
      rec = this.sheets.get(sheet)?.get(key);
      owner = this.spillOwnerOf(sheet, r, c, rec);
    }
    if (owner && owner !== rec) {
      // Ensure the anchor's spill state is current, then project.
      this.getCellValue(owner.sheet, owner.row, owner.col);
      rec = this.sheets.get(sheet)?.get(key);
      if (rec?.spillOwner === cellKey(owner.sheet, owner.row, owner.col)) {
        if (owner.spillCycle) return CYCLE_ERR;
        if (owner.spill) {
          const idx = (r - owner.row) * owner.spill.cols + (c - owner.col);
          return owner.spill.values[idx] ?? EMPTY;
        }
      }
      // The spill was torn down; the cell now stands on its own.
    }
    if (!rec) return this.totalsValueAt(sheet, r, c) ?? EMPTY;
    if (rec.ast === undefined) {
      if (!rec.parseError && rec.literal.kind === "empty") {
        const totals = this.totalsValueAt(sheet, r, c);
        if (totals !== undefined) return totals;
      }
      return rec.parseError ? err("#NAME?") : rec.literal;
    }
    if (!rec.dirty) return rec.cached;
    return this.evaluateRecord(rec);
  }

  getSpillRange(sheet: string, r: number, c: number): EvalValue {
    const rec = this.sheets.get(sheet)?.get(cellKey(sheet, r, c));
    if (rec?.ast === undefined) return REF_ERR;
    this.getCellValue(sheet, r, c);
    if (rec.spill) {
      return makeRange(rec.spill.rows, rec.spill.cols, rec.spill.values, r, c, sheet);
    }
    if (rec.spillCycle) return CYCLE_ERR;
    if (rec.spillAttempt) return SPILL_ERR;
    return REF_ERR;
  }

  readRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): RangeValue {
    const rows = endRow - startRow + 1;
    const cols = endCol - startCol + 1;
    const sheetMap = this.sheets.get(sheet);
    if (!sheetMap) {
      return makeRange(
        rows,
        cols,
        new Array<CellValue>(rows * cols).fill(REF_ERR),
        startRow,
        startCol,
        sheet,
      );
    }
    // Materialize spills that could cover part of the range, then read
    // only cells that hold records; the rest are empty. This keeps
    // whole-column reads proportional to stored cells, not sheet size.
    this.evaluatePotentialAnchors(sheet, endRow, endCol);
    const values = new Array<CellValue>(rows * cols).fill(EMPTY);
    for (const rec of sheetMap.values()) {
      if (rec.row < startRow || rec.row > endRow || rec.col < startCol || rec.col > endCol) {
        continue;
      }
      values[(rec.row - startRow) * cols + (rec.col - startCol)] = this.getCellValue(
        sheet,
        rec.row,
        rec.col,
      );
    }
    // Totals cells without records still hold computed values.
    for (const t of this.tableMap.values()) {
      if (t.sheet !== sheet) continue;
      const totals = totalsRowOf(t);
      if (totals === undefined || totals < startRow || totals > endRow) continue;
      for (let c = Math.max(startCol, t.startCol); c <= Math.min(endCol, t.endCol); c += 1) {
        if (sheetMap.has(cellKey(sheet, totals, c))) continue;
        const v = this.totalsValueAt(sheet, totals, c);
        if (v !== undefined) values[(totals - startRow) * cols + (c - startCol)] = v;
      }
    }
    return makeRange(rows, cols, values, startRow, startCol, sheet);
  }

  /** The anchor whose spill covers (r, c), if any. */
  private spillOwnerOf(
    sheet: string,
    r: number,
    c: number,
    rec: CellRecord | undefined,
  ): CellRecord | undefined {
    if (rec?.spillOwner) {
      const owner = this.sheets.get(sheet)?.get(rec.spillOwner);
      if (owner) return owner;
    }
    if (!this.dependentsIndex) this.buildDependentsIndex();
    for (const owner of this.spillWatch) {
      if (owner.sheet !== sheet) continue;
      if (owner.row === r && owner.col === c) continue;
      if (!owner.dirty) continue;
      if (this.inAttemptRect(owner, r, c)) return owner;
    }
    return undefined;
  }

  private inAttemptRect(owner: CellRecord, r: number, c: number): boolean {
    const attempt = owner.spillAttempt;
    if (!attempt) return false;
    return (
      r >= owner.row &&
      r < owner.row + attempt.rows &&
      c >= owner.col &&
      c < owner.col + attempt.cols
    );
  }

  /** Evaluate dirty formula cells that could spill over (r, c). */
  private evaluatePotentialAnchors(sheet: string, r: number, c: number): void {
    if (!this.dirtyAnchorsPending) return;
    const sheetMap = this.sheets.get(sheet);
    if (!sheetMap) return;
    const anchors: CellRecord[] = [];
    for (const rec of sheetMap.values()) {
      if (rec.ast === undefined || !rec.dirty) continue;
      if (rec.row > r || rec.col > c) continue;
      if (rec.row === r && rec.col === c) continue;
      if (this.evaluating.has(cellKey(rec.sheet, rec.row, rec.col))) continue;
      anchors.push(rec);
    }
    anchors.sort((a, b) => a.row - b.row || a.col - b.col);
    for (const anchor of anchors) {
      if (anchor.dirty) {
        this.getCellValue(anchor.sheet, anchor.row, anchor.col);
      }
    }
    // Anchors evaluated above are clean now; only volatile formulas
    // can spill differently on the next read. Other sheets may still
    // hold dirty anchors, so rescan cheaply via the flag recompute.
    this.dirtyAnchorsPending = this.anyDirtyAnchor();
  }

  private anyDirtyAnchor(): boolean {
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (rec.ast !== undefined && rec.dirty) return true;
      }
    }
    return false;
  }

  /** Visit every cell of a spill rectangle except the anchor itself. */
  private forEachRectCell(
    rec: CellRecord,
    rect: { rows: number; cols: number },
    fn: (r: number, c: number) => void,
  ): void {
    for (let r = rec.row; r < rec.row + rect.rows; r += 1) {
      for (let c = rec.col; c < rec.col + rect.cols; c += 1) {
        if (r === rec.row && c === rec.col) continue;
        fn(r, c);
      }
    }
  }

  /** Clear an anchor's spill, returning covered cells to their own state. */
  private teardownSpill(rec: CellRecord): void {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    const rect = rec.spill ?? rec.spillAttempt;
    if (rect) {
      const sheetMap = this.sheets.get(rec.sheet);
      this.forEachRectCell(rec, rect, (r, c) => {
        const covered = sheetMap?.get(cellKey(rec.sheet, r, c));
        if (covered?.spillOwner === key) covered.spillOwner = undefined;
      });
    }
    rec.spill = undefined;
    rec.spillCycle = false;
  }

  /** Dirty dependents of every cell in the given rectangles. */
  private dirtyRectDependents(
    rec: CellRecord,
    rects: readonly ({ rows: number; cols: number } | undefined)[],
  ): void {
    const seen = new Set<string>();
    const ownerKey = cellKey(rec.sheet, rec.row, rec.col);
    for (const rect of rects) {
      if (!rect) continue;
      this.forEachRectCell(rec, rect, (r, c) => {
        const key = cellKey(rec.sheet, r, c);
        if (seen.has(key)) return;
        seen.add(key);
        this.markDependentsDirty(rec.sheet, r, c, ownerKey);
      });
    }
  }

  private evaluateRecord(rec: CellRecord): CellValue {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    if (this.evaluating.has(key)) {
      // Cycle: mark every cell on the stack from this key onward.
      this.cycleMembers.add(key);
      return CYCLE_ERR;
    }
    if (!rec.ast) return rec.literal;
    this.evaluating.add(key);
    const frame = new Set<string>();
    this.readFrames.push(frame);
    const collected = this.evaluator.beginDynamicCollection();
    try {
      const ctx = this.evaluator.makeContext(
        rec.sheet,
        rec.row,
        rec.col,
        this.nowFn,
        this.randomFn,
      );
      const result = this.evaluator.evaluate(rec.ast, ctx);
      // Dynamic precedents (INDIRECT/OFFSET targets) replace the
      // previous evaluation's set; a changed set re-derives the
      // dependents index so stale targets stop dirtying this cell.
      const dynamic = mergePrecedents(collected);
      const dynamicJson = dynamic ? JSON.stringify(dynamic) : undefined;
      const previousJson = rec.dynamicPrecedents
        ? JSON.stringify(rec.dynamicPrecedents)
        : undefined;
      if (dynamicJson !== previousJson) {
        rec.dynamicPrecedents = dynamic;
        this.dependentsIndex = undefined;
      }
      const inCycle = this.cycleMembers.has(key);
      if (inCycle) this.cycleMembers.delete(key);
      if (result.kind === "range" && result.rows * result.cols > 1) {
        return this.finishSpill(rec, result, frame, inCycle);
      }
      const oldRect = rec.spill ?? rec.spillAttempt;
      this.teardownSpill(rec);
      rec.spillAttempt = undefined;
      let value = scalarize(result, rec.row, rec.col);
      if (inCycle) value = CYCLE_ERR;
      // Empty-cell materialization: a formula whose scalar result is
      // the empty value stores 0, matching Excel (=A1 over a blank
      // cell displays 0). Range reads keep emptiness; only the
      // stored formula result materializes.
      if (value.kind === "empty") value = num(0);
      rec.cached = value;
      rec.dirty = false;
      this.dirtyRectDependents(rec, [oldRect]);
      return value;
    } finally {
      this.evaluator.endDynamicCollection(collected);
      this.readFrames.pop();
      this.evaluating.delete(key);
    }
  }

  private finishSpill(
    rec: CellRecord,
    result: { rows: number; cols: number; values: readonly CellValue[] },
    frame: ReadonlySet<string>,
    inCycle: boolean,
  ): CellValue {
    const oldRect = rec.spill ?? rec.spillAttempt;
    const rows = Math.min(result.rows, MAX_ROW - rec.row + 1);
    const cols = Math.min(result.cols, MAX_COL - rec.col + 1);
    const attempt = { rows, cols };
    // Spill cycle: the result depended on a cell inside its own rectangle.
    let spillCycle = inCycle;
    if (!spillCycle) {
      this.forEachRectCell(rec, attempt, (r, c) => {
        if (frame.has(cellKey(rec.sheet, r, c))) spillCycle = true;
      });
    }
    this.teardownSpill(rec);
    rec.spillAttempt = attempt;
    if (!this.spillWatch.includes(rec)) this.spillWatch.push(rec);
    if (spillCycle) {
      rec.spillCycle = true;
      this.claimSpillCells(rec, attempt);
      rec.cached = CYCLE_ERR;
      rec.dirty = false;
      this.dirtyRectDependents(rec, [oldRect, attempt]);
      return CYCLE_ERR;
    }
    const outOfBounds = result.rows > rows || result.cols > cols;
    if (outOfBounds || this.spillObstructed(rec, attempt)) {
      rec.cached = SPILL_ERR;
      rec.dirty = false;
      this.dirtyRectDependents(rec, [oldRect]);
      return SPILL_ERR;
    }
    const values = result.values.map((v) => (v.kind === "empty" ? num(0) : v));
    rec.spill = { rows: result.rows, cols: result.cols, values };
    this.claimSpillCells(rec, attempt);
    const value = values[0] ?? EMPTY;
    rec.cached = value;
    rec.dirty = false;
    this.dirtyRectDependents(rec, [oldRect, attempt]);
    return value;
  }

  private claimSpillCells(rec: CellRecord, rect: { rows: number; cols: number }): void {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    this.forEachRectCell(rec, rect, (r, c) => {
      this.record(rec.sheet, r, c).spillOwner = key;
    });
  }

  private spillObstructed(rec: CellRecord, rect: { rows: number; cols: number }): boolean {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    const sheetMap = this.sheets.get(rec.sheet);
    let obstructed = false;
    this.forEachRectCell(rec, rect, (r, c) => {
      if (obstructed) return;
      // Merged cells obstruct spills: covered cells are not free,
      // and a spill may not claim another merge's anchor.
      const merge = this.mergeAt(rec.sheet, r, c);
      if (merge && (r !== rec.row || c !== rec.col)) {
        obstructed = true;
        return;
      }
      const other = sheetMap?.get(cellKey(rec.sheet, r, c));
      if (!other) {
        if (this.totalsValueAt(rec.sheet, r, c) !== undefined) obstructed = true;
        return;
      }
      if (other.spillOwner !== undefined && other.spillOwner !== key) obstructed = true;
      else if (other.formula !== undefined || other.parseError) obstructed = true;
      else if (other.literal.kind !== "empty") obstructed = true;
    });
    return obstructed;
  }

  // --- dependency management ----------------------------------------------

  private astIsVolatile(node: Node): boolean {
    let found = false;
    const walk = (n: Node): void => {
      if (found) return;
      switch (n.type) {
        case "call":
          if (this.registry.isVolatileId(n.nameId)) found = true;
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
          for (const r of n.rows) for (const c of r) walk(c);
          break;
        case "literal":
        case "reference":
        case "range":
        case "range3d":
        case "structuredref":
        case "spillref":
        case "name":
        case "missing":
        case "error":
          break;
      }
    };
    walk(node);
    return found;
  }

  private buildDependentsIndex(): void {
    this.dependentsIndex = new Map();
    this.rangeDependents = [];
    this.spillWatch = [];
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (rec.spillAttempt || rec.spill) this.spillWatch.push(rec);
        const p = effectivePrecedents(rec);
        if (!p) continue;
        for (const cell of p.cells) {
          const key = cellKey(cell.sheet ?? rec.sheet, cell.coord.row, cell.coord.col);
          const list = this.dependentsIndex.get(key) ?? [];
          list.push(rec);
          this.dependentsIndex.set(key, list);
        }
        if (p.ranges.length > 0 || p.ranges3d.length > 0) {
          this.rangeDependents.push(rec);
        }
        if (p.tables.length > 0) this.rangeDependents.push(rec);
      }
    }
    this.computeVolatileAffected();
  }

  /**
   * A cell is volatile-affected when it is volatile itself or any of
   * its (static or dynamic) precedents is volatile-affected. Computed
   * to a fixpoint whenever the dependents index is rebuilt.
   */
  private computeVolatileAffected(): void {
    const records: CellRecord[] = [];
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        rec.volatileAffected = rec.volatile;
        records.push(rec);
      }
    }
    if (!this.hasVolatile) return;
    let changed = true;
    while (changed) {
      changed = false;
      for (const rec of records) {
        if (rec.volatileAffected) continue;
        const p = effectivePrecedents(rec);
        if (p && this.precedentsVolatile(rec, p)) {
          rec.volatileAffected = true;
          changed = true;
        }
      }
    }
  }

  private precedentsVolatile(rec: CellRecord, p: Precedents): boolean {
    const recordAt = (sheet: string, r: number, c: number): CellRecord | undefined =>
      this.sheets.get(sheet)?.get(cellKey(sheet, r, c));
    for (const cell of p.cells) {
      if (recordAt(cell.sheet ?? rec.sheet, cell.coord.row, cell.coord.col)?.volatileAffected) {
        return true;
      }
    }
    for (const s of p.spillRefs) {
      if (recordAt(s.sheet ?? rec.sheet, s.coord.row, s.coord.col)?.volatileAffected) return true;
    }
    const rectVolatile = (sheet: string, range: RangeCoord): boolean => {
      const normalized = normalizeRange({ ...range, sheet });
      const sheetMap = this.sheets.get(sheet);
      if (!sheetMap) return false;
      for (const other of sheetMap.values()) {
        if (other.volatileAffected && rangeContains(normalized, sheet, other.row, other.col)) {
          return true;
        }
      }
      return false;
    };
    for (const range of p.ranges) {
      if (rectVolatile(range.sheet ?? rec.sheet, range)) return true;
    }
    for (const r3 of p.ranges3d) {
      const span = this.sheetSpan(r3.sheetFrom, r3.sheetTo);
      if (span?.some((sheet) => rectVolatile(sheet, r3.range))) return true;
    }
    for (const tableName of p.tables) {
      const t =
        tableName !== undefined
          ? this.tableMap.get(tableName.toLowerCase())
          : this.tableContaining(rec.sheet, rec.row, rec.col);
      if (!t) continue;
      const sheetMap = this.sheets.get(t.sheet);
      if (!sheetMap) continue;
      for (const other of sheetMap.values()) {
        if (other.volatileAffected && tableContains(t, other.row, other.col)) return true;
      }
    }
    return false;
  }

  /**
   * Volatile policy: when volatile recalculation is enabled, every
   * volatile-affected cell is dirty after any workbook change, so it
   * re-evaluates on the next read or recalculation pass.
   */
  private dirtyVolatileAffected(): void {
    if (!this.volatileRecalc || !this.hasVolatile) return;
    if (!this.dependentsIndex) this.buildDependentsIndex();
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (rec.ast !== undefined && rec.volatileAffected && !rec.dirty) {
          rec.dirty = true;
          this.dirtyAnchorsPending = true;
        }
      }
    }
  }

  private dependentsOf(sheet: string, r: number, c: number): CellRecord[] {
    if (!this.dependentsIndex) this.buildDependentsIndex();
    const out: CellRecord[] = [...(this.dependentsIndex?.get(cellKey(sheet, r, c)) ?? [])];
    for (const rec of this.rangeDependents) {
      const p = effectivePrecedents(rec);
      if (!p) continue;
      if (rec.sheet === sheet && rec.row === r && rec.col === c) continue;
      for (const range of p.ranges) {
        const normalized = normalizeRange({ ...range, sheet: range.sheet ?? rec.sheet });
        if (rangeContains(normalized, sheet, r, c)) {
          out.push(rec);
          break;
        }
      }
      // A structured reference depends on its table's whole rectangle
      // (headers and totals included: renames and totals changes
      // re-resolve the reference).
      for (const tableName of p.tables) {
        const t =
          tableName !== undefined
            ? this.tableMap.get(tableName.toLowerCase())
            : this.tableContaining(rec.sheet, rec.row, rec.col);
        if (t?.sheet === sheet && tableContains(t, r, c)) {
          out.push(rec);
          break;
        }
      }
      // A 3D reference depends on the rectangle on every sheet of its
      // span; the span is resolved against current sheet order.
      for (const r3 of p.ranges3d) {
        const span = this.sheetSpan(r3.sheetFrom, r3.sheetTo);
        if (!span?.includes(sheet)) continue;
        const normalized = normalizeRange({ ...r3.range, sheet });
        if (rangeContains(normalized, sheet, r, c)) {
          out.push(rec);
          break;
        }
      }
    }
    // A spill anchor depends on every cell in its attempted rectangle:
    // a write there can obstruct or unblock the spill.
    for (const owner of this.spillWatch) {
      if (owner.sheet !== sheet) continue;
      if (owner.row === r && owner.col === c) continue;
      if (this.inAttemptRect(owner, r, c)) out.push(owner);
    }
    return out;
  }

  private markDependentsDirty(sheet: string, r: number, c: number, excludeKey?: string): void {
    const queue: { sheet: string; row: number; col: number }[] = [{ sheet, row: r, col: c }];
    // A data-body edit changes the column's totals cell: treat the
    // totals coordinate as changed so its dependents dirty too.
    for (const t of this.tableMap.values()) {
      if (t.sheet === sheet && tableBodyContains(t, r, c)) {
        const totals = totalsRowOf(t);
        if (totals !== undefined) queue.push({ sheet, row: totals, col: c });
      }
    }
    const seen = new Set<string>([cellKey(sheet, r, c)]);
    if (excludeKey) seen.add(excludeKey);
    while (queue.length > 0) {
      const current = queue.shift();
      if (!current) break;
      for (const dep of this.dependentsOf(current.sheet, current.row, current.col)) {
        const key = cellKey(dep.sheet, dep.row, dep.col);
        if (seen.has(key)) continue;
        seen.add(key);
        dep.dirty = true;
        this.dirtyAnchorsPending = true;
        queue.push({ sheet: dep.sheet, row: dep.row, col: dep.col });
        // Dependents of spilled cells depend on the anchor transitively:
        // enqueue the anchor's rectangle so they are dirtied too.
        const rect = dep.spill ?? dep.spillAttempt;
        if (rect) {
          this.forEachRectCell(dep, rect, (rr, cc) => {
            const cellK = cellKey(dep.sheet, rr, cc);
            if (seen.has(cellK)) return;
            seen.add(cellK);
            queue.push({ sheet: dep.sheet, row: rr, col: cc });
          });
        }
      }
    }
  }

  /** Evaluate every dirty formula cell, volatile-affected included. */
  recalculate(): void {
    this.dirtyAnchorsPending = true;
    this.dirtyVolatileAffected();
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (rec.ast !== undefined && rec.dirty) this.evaluateRecord(rec);
      }
    }
  }

  /** All formula cells with their current values (for inspection/tests). */
  formulaCells(): { sheet: string; address: string; formula: string; value: CellValue }[] {
    const out: { sheet: string; address: string; formula: string; value: CellValue }[] = [];
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (rec.formula !== undefined) {
          out.push({
            sheet: rec.sheet,
            address: coordToA1({ row: rec.row as never, col: rec.col as never }),
            formula: rec.formula,
            value: this.getCellValue(rec.sheet, rec.row, rec.col),
          });
        }
      }
    }
    return out;
  }

  /** Evaluate a standalone formula against this workbook. */
  evaluateFormula(
    formula: string,
    sheet = "Sheet1",
    origin: CellCoord = { row: 1 as never, col: 1 as never },
  ): CellValue {
    const body = formula.startsWith("=") ? formula.slice(1) : formula;
    let ast: Node;
    try {
      ast = parseFormula(body, { origin });
    } catch {
      return NAME_ERR;
    }
    const ctx = this.evaluator.makeContext(
      sheet,
      origin.row,
      origin.col,
      this.nowFn,
      this.randomFn,
    );
    const value = scalarize(this.evaluator.evaluate(ast, ctx), origin.row, origin.col);
    // Same materialization as a stored formula result: an empty
    // scalar result is 0.
    return value.kind === "empty" ? num(0) : value;
  }

  get functions(): FunctionRegistry {
    return this.registry;
  }
}

export function defaultRegistry(): FunctionRegistry {
  return new FunctionRegistry()
    .registerAll(mathFunctions)
    .registerAll(logicalFunctions)
    .registerAll(textFunctions)
    .registerAll(lookupFunctions)
    .registerAll(statisticalFunctions)
    .registerAll(datetimeFunctions)
    .registerAll(infoFunctions)
    .registerAll(arrayFunctions);
}

/** Typed workbook builder: sheet names are tracked at the type level. */
export class WorkbookBuilder<S extends string = never> {
  private readonly workbook: Workbook;

  constructor(options: WorkbookOptions = {}) {
    this.workbook = new Workbook(options);
  }

  // The return type widens the tracked sheet-name union to S | N; the
  // polymorphic `this` type cannot express that widening.
  // eslint-disable-next-line @typescript-eslint/prefer-return-this-type
  addSheet<N extends string>(name: N): WorkbookBuilder<S | N> {
    this.workbook.addSheet(name);
    return this;
  }

  sheet(name: S): Sheet {
    return this.workbook.sheet(name);
  }

  build(): Workbook {
    return this.workbook;
  }
}

export type { RangeCoord };

/** SUBTOTAL codes Excel writes into totals rows (1xx: ignore hidden). */
const SUBTOTAL_CODES: Record<string, number> = {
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
/**
 * Static precedents merged with the dynamic precedents from the
 * latest evaluation (INDIRECT/OFFSET targets).
 */
function effectivePrecedents(rec: CellRecord): Precedents | undefined {
  if (!rec.dynamicPrecedents) return rec.precedents;
  if (!rec.precedents) return rec.dynamicPrecedents;
  return mergePrecedents([rec.precedents, rec.dynamicPrecedents]);
}

/** Union of precedent sets; undefined when the union is empty. */
function mergePrecedents(list: readonly Precedents[]): Precedents | undefined {
  const cells: Precedents["cells"][number][] = [];
  const ranges: Precedents["ranges"][number][] = [];
  const ranges3d: Precedents["ranges3d"][number][] = [];
  const spillRefs: Precedents["spillRefs"][number][] = [];
  const names: string[] = [];
  const tables: (string | undefined)[] = [];
  for (const p of list) {
    cells.push(...p.cells);
    ranges.push(...p.ranges);
    ranges3d.push(...p.ranges3d);
    spillRefs.push(...p.spillRefs);
    names.push(...p.names);
    tables.push(...p.tables);
  }
  if (
    cells.length === 0 &&
    ranges.length === 0 &&
    ranges3d.length === 0 &&
    spillRefs.length === 0 &&
    names.length === 0 &&
    tables.length === 0
  ) {
    return undefined;
  }
  return { cells, ranges, ranges3d, spillRefs, names, tables };
}

function escapeColumnName(name: string): string {
  return name.replace(/([[\]#@'])/g, "'$1");
}

function columnNumberOf(column: string | number): number {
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

function parseTableRef(
  ref: string,
): { startRow: number; startCol: number; endRow: number; endCol: number } | undefined {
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
