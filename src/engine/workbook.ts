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
  coordOf,
  coordToA1,
  MAX_COL,
  MAX_ROW,
  normalizeRange,
  rangeContains,
  type CellAddress,
  type CellCoord,
  type RangeCoord,
} from "@/parser/address";
import { collectPrecedents, type Node, type Precedents } from "@/parser/ast";
import { scalarize } from "./coercion";
import { Evaluator, type WorkbookReader } from "./evaluator";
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
  CYCLE_ERR,
  EMPTY,
  err,
  makeRange,
  NAME_ERR,
  num,
  REF_ERR,
  SPILL_ERR,
  toCellValue,
  type CellInput,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "./types";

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

interface CellRecord {
  readonly sheet: string;
  readonly row: number;
  readonly col: number;
  formula: string | undefined;
  ast: Node | undefined;
  precedents: Precedents | undefined;
  literal: CellValue;
  cached: CellValue;
  dirty: boolean;
  volatile: boolean;
  parseError: boolean;
  /** Active spill owned by this cell, when its result is an array. */
  spill: SpillState | undefined;
  /** Rectangle size of the most recent spill attempt (clamped to sheet). */
  spillAttempt: { readonly rows: number; readonly cols: number } | undefined;
  /** True when the spill attempt forms a cycle through its own rectangle. */
  spillCycle: boolean;
  /** Key of the spill anchor covering this cell, if any. */
  spillOwner: string | undefined;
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
export class Workbook implements WorkbookReader {
  private readonly sheets = new Map<string, Map<string, CellRecord>>();
  private readonly sheetOrder: string[] = [];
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
        literal: EMPTY,
        cached: EMPTY,
        dirty: false,
        volatile: false,
        parseError: false,
        spill: undefined,
        spillAttempt: undefined,
        spillCycle: false,
        spillOwner: undefined,
      };
      sheetMap?.set(key, rec);
    }
    return rec;
  }

  setCell(sheet: string, address: CellAddress | string, value: CellInput): void {
    const coord = coordOf(address);
    const rec = this.record(sheet, coord.row, coord.col);
    const oldRect = rec.spill ?? rec.spillAttempt;
    this.teardownSpill(rec);
    rec.spillAttempt = undefined;
    rec.spillCycle = false;
    rec.formula = undefined;
    rec.ast = undefined;
    rec.precedents = undefined;
    rec.volatile = false;
    rec.parseError = false;
    rec.literal = toCellValue(value);
    rec.cached = rec.literal;
    rec.dirty = false;
    this.dirtyRectDependents(rec, [oldRect]);
    this.markDependentsDirty(sheet, coord.row, coord.col);
  }

  setFormula(sheet: string, address: CellAddress | string, formula: string): void {
    const coord = coordOf(address);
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
      rec.parseError = false;
      rec.volatile = this.astIsVolatile(rec.ast);
    } catch {
      rec.ast = undefined;
      rec.precedents = undefined;
      rec.parseError = true;
      rec.volatile = false;
    }
    rec.dirty = true;
    this.dirtyAnchorsPending = true;
    this.dependentsIndex = undefined;
    this.dirtyRectDependents(rec, [oldRect]);
    this.markDependentsDirty(sheet, coord.row, coord.col);
  }

  getFormula(sheet: string, address: CellAddress | string): string | undefined {
    const coord = coordOf(address);
    const rec = this.sheets.get(sheet)?.get(cellKey(sheet, coord.row, coord.col));
    return rec?.formula;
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
    if (!rec) return EMPTY;
    if (rec.ast === undefined) {
      return rec.parseError ? err("#NAME?") : rec.literal;
    }
    if (!rec.dirty && !rec.volatile) return rec.cached;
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
      if (!owner.dirty && !owner.volatile) continue;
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
      if (rec.ast === undefined || (!rec.dirty && !rec.volatile)) continue;
      if (rec.row > r || rec.col > c) continue;
      if (rec.row === r && rec.col === c) continue;
      if (this.evaluating.has(cellKey(rec.sheet, rec.row, rec.col))) continue;
      anchors.push(rec);
    }
    anchors.sort((a, b) => a.row - b.row || a.col - b.col);
    for (const anchor of anchors) {
      if (anchor.dirty || anchor.volatile) {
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
        if (rec.ast !== undefined && (rec.dirty || rec.volatile)) return true;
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
    try {
      const ctx = this.evaluator.makeContext(
        rec.sheet,
        rec.row,
        rec.col,
        this.nowFn,
        this.randomFn,
      );
      const result = this.evaluator.evaluate(rec.ast, ctx);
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
      rec.cached = value;
      rec.dirty = false;
      this.dirtyRectDependents(rec, [oldRect]);
      return value;
    } finally {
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
      const other = sheetMap?.get(cellKey(rec.sheet, r, c));
      if (!other) return;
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
          walk(n.left);
          walk(n.right);
          break;
        case "array":
          for (const r of n.rows) for (const c of r) walk(c);
          break;
        case "literal":
        case "reference":
        case "range":
        case "range3d":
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
        if (!rec.precedents) continue;
        for (const cell of rec.precedents.cells) {
          const key = cellKey(cell.sheet ?? rec.sheet, cell.coord.row, cell.coord.col);
          const list = this.dependentsIndex.get(key) ?? [];
          list.push(rec);
          this.dependentsIndex.set(key, list);
        }
        if (rec.precedents.ranges.length > 0 || rec.precedents.ranges3d.length > 0) {
          this.rangeDependents.push(rec);
        }
      }
    }
  }

  private dependentsOf(sheet: string, r: number, c: number): CellRecord[] {
    if (!this.dependentsIndex) this.buildDependentsIndex();
    const out: CellRecord[] = [...(this.dependentsIndex?.get(cellKey(sheet, r, c)) ?? [])];
    for (const rec of this.rangeDependents) {
      if (!rec.precedents) continue;
      if (rec.sheet === sheet && rec.row === r && rec.col === c) continue;
      for (const range of rec.precedents.ranges) {
        const normalized = normalizeRange({ ...range, sheet: range.sheet ?? rec.sheet });
        if (rangeContains(normalized, sheet, r, c)) {
          out.push(rec);
          break;
        }
      }
      // A 3D reference depends on the rectangle on every sheet of its
      // span; the span is resolved against current sheet order.
      for (const r3 of rec.precedents.ranges3d) {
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

  /** Evaluate every formula cell (dirty or volatile). */
  recalculate(): void {
    this.dirtyAnchorsPending = true;
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (rec.ast !== undefined && (rec.dirty || (this.volatileRecalc && rec.volatile))) {
          rec.dirty = true;
        }
      }
    }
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
    return scalarize(this.evaluator.evaluate(ast, ctx), origin.row, origin.col);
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
