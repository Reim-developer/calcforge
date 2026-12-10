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
  type CellAddress,
  type CellCoord,
  type RangeCoord,
} from "@/parser/address";
import { collectPrecedents, type StructuredSpecifier } from "@/parser/ast";
import { CellStore, effectivePrecedents, type CellRecord } from "@/engine/cell-store";
import { DependencyGraph } from "@/engine/dependency-graph";
import { Recalculator } from "@/engine/recalc";
import { SpillManager } from "@/engine/spills";
import { escapeColumnName, SUBTOTAL_CODES, TableEngine } from "@/engine/table-engine";
import {
  LayoutStore,
  mergeRefOf,
  parseRectRef,
  rectsOverlap,
  type MergeRect,
} from "@/engine/layout";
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
  totalsRowOf,
  type AddTableOptions,
  type TableInfo,
  type TableModel,
} from "@/engine/tables";
import {
  EMPTY,
  toCellValue,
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
  private readonly store = new CellStore();
  private readonly graph: DependencyGraph;
  private readonly spills: SpillManager;
  private readonly recalc: Recalculator;
  private readonly tablesEngine: TableEngine;
  /** Per-sheet layout: merges, frozen panes, column widths, row heights. */
  private readonly layout = new LayoutStore();
  private readonly definedNames = new Map<string, EvalValue>();
  private readonly registry: FunctionRegistry;
  private readonly evaluator: Evaluator;
  private readonly volatileRecalc: boolean;
  private readonly nowFn: () => Date;
  private readonly randomFn: () => number;

  constructor(options: WorkbookOptions = {}) {
    this.registry = options.functions ?? defaultRegistry();
    this.evaluator = new Evaluator(this, this.registry);
    this.volatileRecalc = options.volatileRecalc ?? true;
    this.graph = new DependencyGraph(
      this.store,
      this.registry,
      {
        resolve: (name, sheet, r, c) => this.tablesEngine.resolve(name, sheet, r, c),
        all: () => this.tablesEngine.all(),
      },
      {
        watchers: () => this.spills.watchers(),
        rebuildWatch: (records) => {
          this.spills.rebuildWatch(records);
        },
        inAttemptRect: (owner, r, c) => this.spills.inAttemptRect(owner, r, c),
        forEachRectCell: (rec, rect, fn) => {
          this.spills.forEachRectCell(rec, rect, fn);
        },
      },
      this.volatileRecalc,
    );
    this.tablesEngine = new TableEngine(this.store, this.layout, this.graph, {
      addSheet: (name) => {
        this.addSheet(name);
      },
      getCellValue: (sheet, r, c) => this.recalc.getCellValue(sheet, r, c),
      readRangeValues: (sheet, sr, sc, er, ec) =>
        this.recalc.readRangeValues(sheet, sr, sc, er, ec),
      setCell: (sheet, address, value) => {
        this.setCell(sheet, address, value);
      },
      setFormula: (sheet, address, formula) => {
        this.setFormula(sheet, address, formula);
      },
    });
    this.spills = new SpillManager(
      this.store,
      this.layout,
      this.graph,
      { totalsValueAt: (sheet, r, c) => this.tablesEngine.totalsValueAt(sheet, r, c) },
      {
        evaluateCell: (sheet, r, c) => this.recalc.getCellValue(sheet, r, c),
        isEvaluating: (sheet, r, c) => this.recalc.isEvaluating(sheet, r, c),
      },
    );
    this.recalc = new Recalculator(
      this.store,
      this.graph,
      this.spills,
      this.tablesEngine,
      this.evaluator,
      () => this.nowFn(),
      () => this.randomFn(),
    );
    this.nowFn = options.now ?? (() => new Date());
    this.randomFn = options.random ?? Math.random;
    this.addSheet("Sheet1");
  }

  // --- sheet management -------------------------------------------------

  addSheet(name: string): Sheet {
    if (this.store.ensureSheet(name)) {
      // A new sheet can fall inside existing 3D spans: re-evaluate
      // every formula holding a 3D reference.
      for (const rec of this.store.allRecords()) {
        if (rec.precedents?.ranges3d.length) {
          rec.dirty = true;
          this.graph.markDependentsDirty(rec.sheet, rec.row, rec.col);
        }
      }
      this.graph.invalidateIndex();
      this.graph.dirtyVolatileAffected();
    }
    return new Sheet(this, name);
  }

  sheet(name: string): Sheet {
    if (!this.store.hasSheet(name)) this.addSheet(name);
    return new Sheet(this, name);
  }

  sheetNames(): string[] {
    return this.store.sheetNames();
  }

  hasSheet(sheet: string): boolean {
    return this.resolveSheetName(sheet) !== undefined;
  }

  resolveSheetName(sheet: string): string | undefined {
    return this.store.resolveSheetName(sheet);
  }

  sheetSpan(sheetFrom: string, sheetTo: string): string[] | undefined {
    return this.store.sheetSpan(sheetFrom, sheetTo);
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
    for (const rec of this.store.allRecords()) {
      const p = effectivePrecedents(rec);
      if (p?.names.some((n) => n.toUpperCase() === upper)) {
        this.graph.markDirty(rec);
        this.graph.markDependentsDirty(rec.sheet, rec.row, rec.col);
      }
    }
    this.graph.dirtyVolatileAffected();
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
    return this.tablesEngine.addTable(sheet, name, ref, options);
  }

  getTable(name: string): TableInfo | undefined {
    return this.tablesEngine.getTable(name);
  }

  tables(): TableInfo[] {
    return this.tablesEngine.tables();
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
    return this.tablesEngine.appendTableRow(name, values);
  }

  /** Internal table models (for the XLSX writer). */
  tableModels(): readonly TableModel[] {
    return this.tablesEngine.tableModels();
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
    for (const name of this.store.sheetNames()) {
      const sheetMap = this.store.sheetMap(name);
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
      for (const t of this.tablesEngine.all()) {
        if (t.sheet !== name) continue;
        const totals = totalsRowOf(t);
        if (totals === undefined) continue;
        t.columns.forEach((column, i) => {
          const c = t.startCol + i;
          if (seen.has(cellKey(name, totals, c))) return;
          const fn = column.totalsFunction;
          if (!fn || fn === "none") return;
          const value = this.tablesEngine.totalsValueAt(name, totals, c);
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
      const layout = this.layout.peek(name);
      sheets.push({
        name,
        cells,
        merges: this.layout.merges(name),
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

  // --- cell access --------------------------------------------------------

  private record(sheet: string, r: number, c: number): CellRecord {
    if (!this.store.hasSheet(sheet)) this.addSheet(sheet);
    return this.store.record(sheet, r, c);
  }

  setCell(sheet: string, address: CellAddress | string, value: CellInput): void {
    const coord = coordOf(address);
    this.layout.assertNotMergeCovered(sheet, coord.row, coord.col);
    const rec = this.record(sheet, coord.row, coord.col);
    const oldRect = rec.spill ?? rec.spillAttempt;
    this.spills.teardownSpill(rec);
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
    this.spills.dirtyRectDependents(rec, [oldRect]);
    this.graph.markDependentsDirty(sheet, coord.row, coord.col);
    this.tablesEngine.applyTableWriteEffects(
      sheet,
      coord.row,
      coord.col,
      rec.literal.kind !== "empty",
    );
    this.graph.dirtyVolatileAffected();
  }

  setFormula(sheet: string, address: CellAddress | string, formula: string): void {
    const coord = coordOf(address);
    this.layout.assertNotMergeCovered(sheet, coord.row, coord.col);
    const rec = this.record(sheet, coord.row, coord.col);
    const oldRect = rec.spill ?? rec.spillAttempt;
    this.spills.teardownSpill(rec);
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
      rec.volatile = this.graph.astIsVolatile(rec.ast);
      if (rec.volatile) this.graph.noteVolatile();
    } catch {
      rec.ast = undefined;
      rec.precedents = undefined;
      rec.dynamicPrecedents = undefined;
      rec.parseError = true;
      rec.volatile = false;
    }
    this.graph.markDirty(rec);
    this.graph.invalidateIndex();
    this.spills.dirtyRectDependents(rec, [oldRect]);
    this.graph.markDependentsDirty(sheet, coord.row, coord.col);
    this.tablesEngine.applyTableWriteEffects(sheet, coord.row, coord.col, true);
    this.graph.dirtyVolatileAffected();
  }

  getFormula(sheet: string, address: CellAddress | string): string | undefined {
    const coord = coordOf(address);
    const rec = this.store.get(sheet, coord.row, coord.col);
    return rec?.formula;
  }

  formulaAt(sheet: string, r: number, c: number): string | undefined {
    return this.store.get(sheet, r, c)?.formula;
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
    return this.store.get(sheet, coord.row, coord.col)?.numberFormat;
  }

  // --- sheet layout ---------------------------------------------------------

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
    if (!this.store.hasSheet(canonicalSheet)) this.addSheet(canonicalSheet);
    const rect = parseRectRef(range);
    if (!rect) throw new Error(`invalid merge range: ${range}`);
    if (rect.startRow === rect.endRow && rect.startCol === rect.endCol) {
      throw new Error(`merge range must cover at least two cells: ${range}`);
    }
    for (const existing of this.layout.mergesOf(canonicalSheet)) {
      if (rectsOverlap(rect, existing)) {
        throw new Error(`merge ${range} overlaps merged range ${mergeRefOf(existing)}`);
      }
    }
    for (const t of this.tablesEngine.all()) {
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
    const sheetMap = this.store.sheetMap(canonicalSheet);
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
    this.layout.addMerge(canonicalSheet, rect);
    this.spills.dirtyWatchersIntersecting(canonicalSheet, rect);
  }

  /**
   * Remove a merged range. The range must match an existing
   * merge exactly.
   *
   * @throws Error when no merge matches the range.
   */
  unmerge(sheet: string, range: string): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    const rect = parseRectRef(range);
    if (!rect) throw new Error(`invalid merge range: ${range}`);
    if (!this.layout.removeMerge(canonicalSheet, rect)) {
      throw new Error(`no merged range matches ${range}`);
    }
    this.spills.dirtyWatchersIntersecting(canonicalSheet, rect);
  }

  /** Merged ranges of a sheet in A1 form, sorted by position. */
  merges(sheet: string): string[] {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    return this.layout.merges(canonicalSheet);
  }

  /**
   * Freeze panes above and left of the given cell (for example
   * "B2" freezes row 1 and column A), or clear frozen panes
   * with undefined. Freezing at "A1" clears the freeze.
   */
  freezePanes(sheet: string, cell: string | undefined): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.store.hasSheet(canonicalSheet)) this.addSheet(canonicalSheet);
    this.layout.setFrozenPanes(canonicalSheet, cell === undefined ? undefined : coordOf(cell));
  }

  /** The top-left unfrozen cell in A1 form, when panes are frozen. */
  frozenPanes(sheet: string): string | undefined {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    const frozen = this.layout.frozenPanesOf(canonicalSheet);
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
    if (!this.store.hasSheet(canonicalSheet)) this.addSheet(canonicalSheet);
    this.layout.setColumnWidth(canonicalSheet, column, width);
  }

  /** A column's custom width in character units, when set. */
  getColumnWidth(sheet: string, column: string | number): number | undefined {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    return this.layout.getColumnWidth(canonicalSheet, column);
  }

  /**
   * Set a row's custom height in points, or clear it with
   * undefined.
   *
   * @throws Error on an invalid row or a negative height.
   */
  setRowHeight(sheet: string, row: number, height: number | undefined): void {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    if (!this.store.hasSheet(canonicalSheet)) this.addSheet(canonicalSheet);
    this.layout.setRowHeight(canonicalSheet, row, height);
  }

  /** A row's custom height in points, when set. */
  getRowHeight(sheet: string, row: number): number | undefined {
    const canonicalSheet = this.resolveSheetName(sheet) ?? sheet;
    return this.layout.getRowHeight(canonicalSheet, row);
  }

  getValue(sheet: string, address: CellAddress | string): CellValue {
    const coord = coordOf(address);
    return this.getCellValue(sheet, coord.row, coord.col);
  }

  // --- WorkbookReader -----------------------------------------------------

  getCellValue(sheet: string, r: number, c: number): CellValue {
    return this.recalc.getCellValue(sheet, r, c);
  }

  getSpillRange(sheet: string, r: number, c: number): EvalValue {
    return this.spills.getSpillRange(sheet, r, c);
  }

  readRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): RangeValue {
    return this.recalc.readRangeValues(sheet, startRow, startCol, endRow, endCol);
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
    return this.tablesEngine.resolveStructuredRef(
      table,
      specifiers,
      columnFrom,
      columnTo,
      ctxSheet,
      ctxRow,
      ctxCol,
    );
  }

  /** Evaluate every dirty formula cell, volatile-affected included. */
  recalculate(): void {
    this.recalc.recalculate();
  }

  /** Evaluate a standalone formula against this workbook. */
  evaluateFormula(
    formula: string,
    sheet = "Sheet1",
    origin: CellCoord = { row: 1 as never, col: 1 as never },
  ): CellValue {
    return this.recalc.evaluateFormula(formula, sheet, origin);
  }

  // --- WorkbookReader -----------------------------------------------------

  /** All formula cells with their current values (for inspection/tests). */
  formulaCells(): { sheet: string; address: string; formula: string; value: CellValue }[] {
    const out: { sheet: string; address: string; formula: string; value: CellValue }[] = [];
    for (const rec of this.store.allRecords()) {
      if (rec.formula !== undefined) {
        out.push({
          sheet: rec.sheet,
          address: coordToA1({ row: rec.row as never, col: rec.col as never }),
          formula: rec.formula,
          value: this.getCellValue(rec.sheet, rec.row, rec.col),
        });
      }
    }
    return out;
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
