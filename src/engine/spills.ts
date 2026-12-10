/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Dynamic-array spilling: spill ownership, obstruction, resize and
 * vacate, and projection of spilled values.
 *
 * A formula whose result is an array larger than 1x1 writes its
 * values into the rectangle anchored at the formula cell. Cells in
 * the rectangle are projections of the anchor's result. A non-empty
 * cell inside the rectangle blocks the spill: the anchor yields
 * #SPILL! and no partial spill occurs. Writing into a spilled cell
 * obstructs the spill; clearing the obstruction restores it. Spill
 * ranges resize with the result; vacated cells return to empty.
 *
 * SpillManager owns the spill state transitions. Evaluation itself
 * belongs to the recalculator, consulted through CellEvaluator;
 * merged cells and table totals cells obstruct spills and are
 * consulted through LayoutStore and TotalsLookup.
 */
import { cellKey, MAX_COL, MAX_ROW } from "@/parser/address";
import type { CellRecord, CellStore } from "@/engine/cell-store";
import type { DependencyGraph, SpillWatchProvider } from "@/engine/dependency-graph";
import { rectsOverlap, type LayoutStore, type MergeRect } from "@/engine/layout";
import {
  CYCLE_ERR,
  EMPTY,
  makeRange,
  MAX_STRING_LENGTH,
  num,
  REF_ERR,
  SPILL_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
} from "@/engine/types";

/** Cell evaluation the spill manager drives (owned by the recalculator). */
export interface CellEvaluator {
  /** Current value of a cell, evaluating it first when dirty. */
  evaluateCell(sheet: string, r: number, c: number): CellValue;
  /** Whether a cell is currently on the evaluation stack. */
  isEvaluating(sheet: string, r: number, c: number): boolean;
  /**
   * Whether a record is already scheduled later in the current
   * evaluation batch. Such anchors evaluate in dependency order;
   * evaluating them early only nests the batch. Their spill
   * claims dirty readers, which then re-evaluate.
   */
  isInBatchAhead(rec: CellRecord): boolean;
  /**
   * Dirty array-capable formula records on a sheet (potential
   * spill anchors), snapshotted per evaluation batch.
   */
  potentialAnchors(sheet: string): CellRecord[];
}

/** Computed table totals values, which obstruct spills. */
export interface TotalsLookup {
  totalsValueAt(sheet: string, r: number, c: number): CellValue | undefined;
}

/** Row-major anchor order: the deterministic winner of overlapping spills. */
function anchorPrecedes(a: CellRecord, b: CellRecord): boolean {
  return a.row < b.row || (a.row === b.row && a.col < b.col);
}

/** Structural equality of spill cell values. */
function spillValuesEqual(a: CellValue, b: CellValue): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case "empty":
      return true;
    case "number":
      return b.kind === "number" && Object.is(a.value, b.value);
    case "string":
      return b.kind === "string" && a.value === b.value;
    case "boolean":
      return b.kind === "boolean" && a.value === b.value;
    case "error":
      return b.kind === "error" && a.code === b.code;
  }
}

export class SpillManager implements SpillWatchProvider {
  /** Anchors with a spill attempt; their rectangles watch for changes. */
  private watch: CellRecord[] = [];

  constructor(
    private readonly store: CellStore,
    private readonly layout: LayoutStore,
    private readonly graph: DependencyGraph,
    private readonly totals: TotalsLookup,
    private readonly evaluator: CellEvaluator,
  ) {}

  watchers(): readonly CellRecord[] {
    return this.watch;
  }

  rebuildWatch(records: Iterable<CellRecord>): void {
    this.watch = [...records].filter(
      (rec) => rec.spillAttempt !== undefined || rec.spill !== undefined,
    );
  }

  refreshWatcher(rec: CellRecord): void {
    this.watch = this.watch.filter((r) => r !== rec);
    if (rec.spillAttempt !== undefined || rec.spill !== undefined) {
      this.watch.push(rec);
    }
  }

  dirtyWatchersIntersecting(sheet: string, rect: MergeRect): void {
    for (const rec of this.watch) {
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
        this.graph.markDirty(rec);
        this.graph.markDependentsDirty(rec.sheet, rec.row, rec.col);
      }
    }
  }

  getSpillRange(sheet: string, r: number, c: number): EvalValue {
    const rec = this.store.get(sheet, r, c);
    if (rec?.ast === undefined) return REF_ERR;
    this.evaluator.evaluateCell(sheet, r, c);
    if (rec.spill) {
      return makeRange(rec.spill.rows, rec.spill.cols, rec.spill.values, r, c, sheet);
    }
    if (rec.spillCycle) return CYCLE_ERR;
    if (rec.spillAttempt) return SPILL_ERR;
    return REF_ERR;
  }

  /** The anchor whose spill covers (r, c), if any. */
  spillOwnerOf(
    sheet: string,
    r: number,
    c: number,
    rec: CellRecord | undefined,
  ): CellRecord | undefined {
    // A cell holding its own content is never spill-covered:
    // writing into a covered cell ends the coverage (the
    // anchor obstructs on re-evaluation), so a spillOwner
    // left on a content-bearing record is stale.
    if (rec && (rec.formula !== undefined || rec.parseError || rec.literal.kind !== "empty")) {
      return undefined;
    }
    if (rec?.spillOwner) {
      const owner = this.store.sheetMap(sheet)?.get(rec.spillOwner);
      if (owner) return owner;
    }
    this.graph.ensureIndex();
    for (const owner of this.watch) {
      if (owner.sheet !== sheet) continue;
      if (owner.row === r && owner.col === c) continue;
      if (!owner.dirty) continue;
      if (this.inAttemptRect(owner, r, c)) return owner;
    }
    return undefined;
  }

  inAttemptRect(owner: CellRecord, r: number, c: number): boolean {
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
  evaluatePotentialAnchors(sheet: string, r: number, c: number): void {
    if (!this.graph.dirtyAnchorsPending) return;
    const anchors: CellRecord[] = [];
    for (const rec of this.evaluator.potentialAnchors(sheet)) {
      if (!rec.dirty) continue;
      if (rec.row > r || rec.col > c) continue;
      if (rec.row === r && rec.col === c) continue;
      if (this.evaluator.isEvaluating(rec.sheet, rec.row, rec.col)) continue;
      if (this.evaluator.isInBatchAhead(rec)) continue;
      anchors.push(rec);
    }
    anchors.sort((a, b) => a.row - b.row || a.col - b.col);
    for (const anchor of anchors) {
      if (anchor.dirty) {
        this.evaluator.evaluateCell(anchor.sheet, anchor.row, anchor.col);
      }
    }
    // Anchors evaluated above are clean now. Anchors dirtied
    // mid-batch beyond the snapshot re-enter through
    // re-evaluation rounds, whose claims dirty their readers.
    this.graph.dirtyAnchorsPending = this.evaluator
      .potentialAnchors(sheet)
      .some((rec) => rec.dirty);
  }

  /** Visit every cell of a spill rectangle except the anchor itself. */
  forEachRectCell(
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
  teardownSpill(rec: CellRecord): void {
    // Only an actual claim changes precedent edges; tearing
    // down a record that never claimed cells (the scalar
    // evaluation path calls this unconditionally) must not
    // invalidate cycle-membership caching.
    if (rec.spill !== undefined || rec.spillCycle) this.graph.bumpVersion();
    const key = cellKey(rec.sheet, rec.row, rec.col);
    const rect = rec.spill ?? rec.spillAttempt;
    if (rect) {
      const sheetMap = this.store.sheetMap(rec.sheet);
      this.forEachRectCell(rec, rect, (r, c) => {
        const covered = sheetMap?.get(cellKey(rec.sheet, r, c));
        if (covered?.spillOwner === key) covered.spillOwner = undefined;
      });
    }
    rec.spill = undefined;
    rec.spillCycle = false;
  }

  /** Dirty dependents of every cell in the given rectangles. */
  dirtyRectDependents(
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
        this.graph.markDependentsDirty(rec.sheet, r, c, ownerKey);
      });
    }
  }

  finishSpill(
    rec: CellRecord,
    result: { rows: number; cols: number; values: readonly CellValue[] },
    readOwnCell: (r: number, c: number) => boolean,
    inCycle: boolean,
    oldSpill: CellRecord["spill"],
    hadClaim: boolean,
    wasSpillCycle: boolean,
    previousOwned: ReadonlySet<string>,
  ): CellValue {
    const oldRect = oldSpill ?? rec.spillAttempt;
    const rows = Math.min(result.rows, MAX_ROW - rec.row + 1);
    const cols = Math.min(result.cols, MAX_COL - rec.col + 1);
    const attempt = { rows, cols };
    // Spill cycle: the result depended on a cell inside its own rectangle.
    let spillCycle = inCycle;
    if (!spillCycle) {
      this.forEachRectCell(rec, attempt, (r, c) => {
        if (readOwnCell(r, c)) spillCycle = true;
      });
    }
    this.teardownSpill(rec);
    rec.spillAttempt = attempt;
    if (!this.watch.includes(rec)) this.watch.push(rec);
    if (spillCycle) {
      rec.spillCycle = true;
      const owned = this.claimCycleCells(rec, attempt);
      rec.cached = CYCLE_ERR;
      rec.dirty = false;
      // Re-claiming the same cells changes no projection: skip
      // dirtying so overlapping cycle anchors converge instead
      // of stealing claims and re-dirtying each other forever.
      const unchanged =
        wasSpillCycle &&
        owned.size === previousOwned.size &&
        [...owned].every((k) => previousOwned.has(k));
      if (!unchanged) this.dirtyRectDependents(rec, [oldRect, attempt]);
      return CYCLE_ERR;
    }
    const outOfBounds = result.rows > rows || result.cols > cols;
    if (outOfBounds || this.spillObstructed(rec, attempt)) {
      rec.cached = SPILL_ERR;
      rec.dirty = false;
      // Only a torn-down claim changes projections readers saw.
      // An anchor that never claimed cells dirties nobody here:
      // dirtying the obstructing anchor's dependents would make
      // overlapping attempts re-dirty each other forever.
      if (hadClaim) this.dirtyRectDependents(rec, [oldRect]);
      return SPILL_ERR;
    }
    const values = result.values.map((v) => {
      if (v.kind === "empty") return num(0);
      if (v.kind === "string" && v.value.length > MAX_STRING_LENGTH) return VALUE_ERR;
      return v;
    });
    rec.spill = { rows: result.rows, cols: result.cols, values };
    this.claimSpillCells(rec, attempt);
    const value = values[0] ?? EMPTY;
    rec.cached = value;
    rec.dirty = false;
    // An identical re-spill changes no projection; skip dirtying
    // so overlapping anchors converge instead of ping-ponging.
    const unchanged =
      oldSpill?.rows === result.rows &&
      oldSpill.cols === result.cols &&
      oldSpill.values.every((v, i) => {
        const w = values[i];
        return w !== undefined && spillValuesEqual(v, w);
      });
    if (!unchanged) this.dirtyRectDependents(rec, [oldRect, attempt]);
    return value;
  }

  claimSpillCells(rec: CellRecord, rect: { rows: number; cols: number }): void {
    this.graph.bumpVersion();
    const key = cellKey(rec.sheet, rec.row, rec.col);
    this.forEachRectCell(rec, rect, (r, c) => {
      this.store.record(rec.sheet, r, c).spillOwner = key;
    });
  }

  /**
   * Claim spill cells for a cycle anchor, returning the owned
   * cell keys. Cells holding their own content (formulas or
   * literals) keep it: coverage never overrides content, and
   * cells claimed by an anchor earlier in row-major order
   * stay with it (the deterministic spill winner); claims
   * of later anchors are taken over.
   */
  claimCycleCells(rec: CellRecord, rect: { rows: number; cols: number }): Set<string> {
    this.graph.bumpVersion();
    const key = cellKey(rec.sheet, rec.row, rec.col);
    const owned = new Set<string>();
    this.forEachRectCell(rec, rect, (r, c) => {
      const cellKeyRC = cellKey(rec.sheet, r, c);
      const covered = this.store.record(rec.sheet, r, c);
      if (covered.formula !== undefined || covered.parseError) return;
      if (covered.literal.kind !== "empty") return;
      if (covered.spillOwner !== undefined && covered.spillOwner !== key) {
        const owner = this.store.sheetMap(rec.sheet)?.get(covered.spillOwner);
        if (owner && anchorPrecedes(owner, rec)) return;
      }
      covered.spillOwner = key;
      owned.add(cellKeyRC);
    });
    return owned;
  }

  /** Cell keys in a rectangle currently claimed by an anchor. */
  ownedCells(rec: CellRecord, rect: { rows: number; cols: number }): Set<string> {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    const owned = new Set<string>();
    const sheetMap = this.store.sheetMap(rec.sheet);
    this.forEachRectCell(rec, rect, (r, c) => {
      const cellKeyRC = cellKey(rec.sheet, r, c);
      if (sheetMap?.get(cellKeyRC)?.spillOwner === key) owned.add(cellKeyRC);
    });
    return owned;
  }

  spillObstructed(rec: CellRecord, rect: { rows: number; cols: number }): boolean {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    const sheetMap = this.store.sheetMap(rec.sheet);
    let obstructed = false;
    this.forEachRectCell(rec, rect, (r, c) => {
      if (obstructed) return;
      // Merged cells obstruct spills: covered cells are not free,
      // and a spill may not claim another merge's anchor.
      const merge = this.layout.mergeAt(rec.sheet, r, c);
      if (merge && (r !== rec.row || c !== rec.col)) {
        obstructed = true;
        return;
      }
      const other = sheetMap?.get(cellKey(rec.sheet, r, c));
      if (!other) {
        if (this.totals.totalsValueAt(rec.sheet, r, c) !== undefined) obstructed = true;
        return;
      }
      // Own content obstructs regardless of any stale
      // coverage marker (see spillOwnerOf).
      if (other.formula !== undefined || other.parseError) obstructed = true;
      else if (other.literal.kind !== "empty") obstructed = true;
      else if (other.spillOwner !== undefined && other.spillOwner !== key) {
        // Overlapping spills resolve deterministically: the
        // anchor earlier in row-major order wins the cell,
        // regardless of evaluation order. A later anchor's
        // claim is stolen (its re-evaluation then obstructs);
        // an earlier anchor's claim obstructs.
        const owner = sheetMap?.get(other.spillOwner);
        if (owner && anchorPrecedes(owner, rec)) obstructed = true;
        else if (!owner) obstructed = true;
      }
    });
    return obstructed;
  }
}
