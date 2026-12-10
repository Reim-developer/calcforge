/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Recalculation: lazy depth-first evaluation with cycle detection.
 *
 * Evaluating a formula cell recursively evaluates its precedents
 * first. A cell currently on the evaluation stack that is reached
 * again forms a cycle; every cell in the cycle receives #CYCLE!.
 * Dirty cells re-evaluate lazily on next read, or eagerly via
 * recalculate(). Reads project spilled values through the spill
 * manager and materialize table totals cells through the table
 * engine.
 */
import { cellKey, type CellCoord } from "@/parser/address";
import type { Node } from "@/parser/ast";
import { parseFormula } from "@/parser/parser";
import { mergePrecedents, type CellRecord, type CellStore } from "@/engine/cell-store";
import { scalarize } from "@/engine/coercion";
import type { DependencyGraph } from "@/engine/dependency-graph";
import type { Evaluator } from "@/engine/evaluator";
import type { SpillManager } from "@/engine/spills";
import { totalsRowOf, type TableModel } from "@/engine/tables";
import {
  CALC_ERR,
  CYCLE_ERR,
  EMPTY,
  err,
  makeRange,
  NAME_ERR,
  num,
  REF_ERR,
  type CellValue,
  type EvalValue,
  type RangeValue,
} from "@/engine/types";

/** Table state the read path consults (owned by the table engine). */
export interface TablesReader {
  all(): Iterable<TableModel>;
  totalsValueAt(sheet: string, r: number, c: number): CellValue | undefined;
}

export class Recalculator {
  /** Evaluation stack for cycle detection: keys currently evaluating. */
  private readonly evaluating = new Set<string>();
  /** Per-evaluation read sets, for spill-cycle detection. */
  private readonly readFrames: Set<string>[] = [];
  private readonly cycleMembers = new Set<string>();

  constructor(
    private readonly store: CellStore,
    private readonly graph: DependencyGraph,
    private readonly spills: SpillManager,
    private readonly tables: TablesReader,
    private readonly evaluator: Evaluator,
    private readonly nowFn: () => Date,
    private readonly randomFn: () => number,
  ) {}

  /** Whether a cell is currently on the evaluation stack. */
  isEvaluating(sheet: string, r: number, c: number): boolean {
    return this.evaluating.has(cellKey(sheet, r, c));
  }

  getCellValue(sheet: string, r: number, c: number): CellValue {
    const key = cellKey(sheet, r, c);
    for (const frame of this.readFrames) frame.add(key);
    let rec = this.store.get(sheet, r, c);
    let owner = this.spills.spillOwnerOf(sheet, r, c, rec);
    if (
      !owner &&
      (!rec || (rec.ast === undefined && !rec.parseError && rec.literal.kind === "empty"))
    ) {
      // The cell may be covered by a spill whose anchor has not been
      // evaluated yet (or whose spill grew past its last attempt):
      // evaluate dirty anchors above-left, then look again.
      this.spills.evaluatePotentialAnchors(sheet, r, c);
      rec = this.store.get(sheet, r, c);
      owner = this.spills.spillOwnerOf(sheet, r, c, rec);
    }
    if (owner && owner !== rec) {
      // Ensure the anchor's spill state is current, then project.
      this.getCellValue(owner.sheet, owner.row, owner.col);
      rec = this.store.get(sheet, r, c);
      if (rec?.spillOwner === cellKey(owner.sheet, owner.row, owner.col)) {
        if (owner.spillCycle) return CYCLE_ERR;
        if (owner.spill) {
          const idx = (r - owner.row) * owner.spill.cols + (c - owner.col);
          return owner.spill.values[idx] ?? EMPTY;
        }
      }
      // The spill was torn down; the cell now stands on its own.
    }
    if (!rec) return this.tables.totalsValueAt(sheet, r, c) ?? EMPTY;
    if (rec.ast === undefined) {
      if (!rec.parseError && rec.literal.kind === "empty") {
        const totals = this.tables.totalsValueAt(sheet, r, c);
        if (totals !== undefined) return totals;
      }
      return rec.parseError ? err("#NAME?") : rec.literal;
    }
    if (!rec.dirty) return rec.cached;
    return this.evaluateRecord(rec);
  }

  /**
   * A cell's value as an EvalValue: the lambda it holds, when it
   * holds one, otherwise its CellValue (a lambda cell's CellValue
   * is #CALC!).
   */
  getCellEvalValue(sheet: string, r: number, c: number): EvalValue {
    const value = this.getCellValue(sheet, r, c);
    const rec = this.store.get(sheet, r, c);
    return rec?.cachedLambda ?? value;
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
    const sheetMap = this.store.sheetMap(sheet);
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
    this.spills.evaluatePotentialAnchors(sheet, endRow, endCol);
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
    for (const t of this.tables.all()) {
      if (t.sheet !== sheet) continue;
      const totals = totalsRowOf(t);
      if (totals === undefined || totals < startRow || totals > endRow) continue;
      for (let c = Math.max(startCol, t.startCol); c <= Math.min(endCol, t.endCol); c += 1) {
        if (sheetMap.has(cellKey(sheet, totals, c))) continue;
        const v = this.tables.totalsValueAt(sheet, totals, c);
        if (v !== undefined) values[(totals - startRow) * cols + (c - startCol)] = v;
      }
    }
    return makeRange(rows, cols, values, startRow, startCol, sheet);
  }

  evaluateRecord(rec: CellRecord): CellValue {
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
    const dynamicFrame = this.evaluator.beginDynamicCollection();
    try {
      const ctx = this.evaluator.makeContext(
        rec.sheet,
        rec.row,
        rec.col,
        this.nowFn,
        this.randomFn,
      );
      const result = this.evaluator.evaluate(rec.ast, ctx);
      // Invoking a volatile-bodied lambda makes this cell volatile:
      // its value can change on every recalculation pass.
      if (dynamicFrame.volatileInvoked && !rec.volatile) {
        rec.volatile = true;
        this.graph.noteVolatile();
      }
      // Dynamic precedents (INDIRECT/OFFSET targets) replace the
      // previous evaluation's set; a changed set re-derives the
      // dependents index so stale targets stop dirtying this cell.
      const dynamic = mergePrecedents(dynamicFrame.collected);
      const dynamicJson = dynamic ? JSON.stringify(dynamic) : undefined;
      const previousJson = rec.dynamicPrecedents
        ? JSON.stringify(rec.dynamicPrecedents)
        : undefined;
      if (dynamicJson !== previousJson) {
        rec.dynamicPrecedents = dynamic;
        this.graph.invalidateIndex();
      }
      const inCycle = this.cycleMembers.has(key);
      if (inCycle) this.cycleMembers.delete(key);
      if (result.kind === "range" && result.rows * result.cols > 1) {
        rec.cachedLambda = undefined;
        return this.spills.finishSpill(rec, result, frame, inCycle);
      }
      const oldRect = rec.spill ?? rec.spillAttempt;
      this.spills.teardownSpill(rec);
      rec.spillAttempt = undefined;
      if (result.kind === "lambda") {
        // A lambda cell displays #CALC! and holds the lambda for
        // invocation through references and calls.
        rec.cachedLambda = inCycle ? undefined : result;
        rec.cached = inCycle ? CYCLE_ERR : CALC_ERR;
        rec.dirty = false;
        this.spills.dirtyRectDependents(rec, [oldRect]);
        return rec.cached;
      }
      rec.cachedLambda = undefined;
      let value = scalarize(result, rec.row, rec.col);
      if (inCycle) value = CYCLE_ERR;
      // Empty-cell materialization: a formula whose scalar result is
      // the empty value stores 0, matching Excel (=A1 over a blank
      // cell displays 0). Range reads keep emptiness; only the
      // stored formula result materializes.
      if (value.kind === "empty") value = num(0);
      rec.cached = value;
      rec.dirty = false;
      this.spills.dirtyRectDependents(rec, [oldRect]);
      return value;
    } finally {
      this.evaluator.endDynamicCollection(dynamicFrame);
      this.readFrames.pop();
      this.evaluating.delete(key);
    }
  }

  /** Evaluate every dirty formula cell, volatile-affected included. */
  recalculate(): void {
    this.graph.dirtyAnchorsPending = true;
    this.graph.dirtyVolatileAffected();
    for (const rec of this.store.allRecords()) {
      if (rec.ast !== undefined && rec.dirty) this.evaluateRecord(rec);
    }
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
    const result = this.evaluator.evaluate(ast, ctx);
    if (result.kind === "lambda") return CALC_ERR;
    const value = scalarize(result, origin.row, origin.col);
    // Same materialization as a stored formula result: an empty
    // scalar result is 0.
    return value.kind === "empty" ? num(0) : value;
  }
}
