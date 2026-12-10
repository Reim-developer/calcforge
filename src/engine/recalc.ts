/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Recalculation: iterative batch evaluation with cycle detection.
 *
 * A dirty formula cell evaluates through a batch: its precedent
 * closure is ordered topologically with an explicit stack and
 * evaluated by a moving pointer, so dependency chains of any
 * length evaluate without growing the host stack. Cycle
 * detection stays dynamic: a cell on the evaluation stack that
 * is reached again forms a cycle, and every cell in the cycle
 * receives #CYCLE!. Spill claims and value changes during a
 * batch re-dirty records that already evaluated; rounds repeat
 * until the batch is clean, and a spill feedback loop that
 * never converges resolves to #CYCLE!. Dirty cells re-evaluate
 * lazily on next read, or eagerly via recalculate(). Reads
 * project spilled values through the spill manager and
 * materialize table totals cells through the table engine.
 */
import { cellKey, MAX_COL, MAX_ROW, type CellCoord } from "@/parser/address";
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
  MAX_MATERIALIZED_CELLS,
  MAX_STRING_LENGTH,
  NAME_ERR,
  num,
  REF_ERR,
  VALUE_ERR,
  type CellValue,
  type EvalValue,
} from "@/engine/types";

/** Table state the read path consults (owned by the table engine). */
export interface TablesReader {
  all(): Iterable<TableModel>;
  totalsValueAt(sheet: string, r: number, c: number): CellValue | undefined;
}

/**
 * Structural equality of cell values for change propagation.
 * Spill anchors compare by their stored top-left value; spill
 * rectangle changes propagate through dirtyRectDependents.
 */
function cellValuesEqual(a: CellValue, b: CellValue): boolean {
  switch (a.kind) {
    case "empty":
      return b.kind === "empty";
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

export class Recalculator {
  /** Evaluation stack for cycle detection: keys currently evaluating. */
  private readonly evaluating = new Set<string>();
  private readonly evaluatingStack: string[] = [];
  /** Per-evaluation read sets, for spill-cycle detection. */
  private readonly readFrames: {
    cells: Set<string>;
    rects: { sheet: string; startRow: number; startCol: number; endRow: number; endCol: number }[];
  }[] = [];
  private readonly cycleMembers = new Set<string>();
  /**
   * Cycle membership by cell key, keyed to the precedent
   * graph version it was computed at. Membership is a
   * property of the precedent edges, so it stays valid
   * until an edge changes (the graph version bumps on
   * formula writes, dynamic precedent changes, and spill
   * claim changes). Without this, every batch recomputes
   * the SCC over its records' full precedent closure,
   * which makes recalculating a long chain quadratic.
   */
  private readonly sccCache = new Map<string, { version: number; member: boolean }>();
  /**
   * The current iterative evaluation batch: a topological order
   * over the precedent closure, evaluated by a moving pointer.
   * Reading a dirty record ahead of the pointer (a cycle
   * back-edge, a dynamic precedent) evaluates the order segment
   * up to it first, so static chains never recurse. Cycle
   * membership is precedent-based (every cell of a strongly
   * connected precedent component is #CYCLE!, as in Excel),
   * computed per batch extension; dynamic cycles through
   * INDIRECT or spill feedback are caught by the evaluating
   * stack when evaluation traverses them.
   */
  private batch:
    | {
        order: CellRecord[];
        index: Map<string, number>;
        pointer: number;
        /** Per-sheet dirty array-capable anchors, snapshotted lazily. */
        anchorCache: Map<string, CellRecord[]>;
      }
    | undefined;
  /** Order of the most recently completed outermost batch. */
  private lastOrder: CellRecord[] = [];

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

  /**
   * Whether a record is scheduled later in the current batch and
   * has not started evaluating yet.
   */
  isInBatchAhead(rec: CellRecord): boolean {
    if (!this.batch) return false;
    const idx = this.batch.index.get(cellKey(rec.sheet, rec.row, rec.col));
    return idx !== undefined && idx >= this.batch.pointer;
  }

  getCellValue(sheet: string, r: number, c: number): CellValue {
    const key = cellKey(sheet, r, c);
    // Record the read in the innermost evaluating record's
    // frame only: reads performed by a nested evaluation are
    // that record's reads, not the outer record's. Transitive
    // dependence still reaches the outer record through the
    // precedent graph (cycle membership is precedent-based).
    this.readFrames[this.readFrames.length - 1]?.cells.add(key);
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
      // An anchor reading its own spill cells sees the cells'
      // underlying values, not its previous projections: the
      // projections are being recomputed, and feeding them back
      // would make the result shape depend on evaluation
      // history. Nested readers still see the previous
      // projections; a changed claim re-dirties them.
      const ownerKey = cellKey(owner.sheet, owner.row, owner.col);
      const ownRead = this.evaluatingStack[this.evaluatingStack.length - 1] === ownerKey;
      if (!ownRead) {
        // Ensure the anchor's spill state is current, then project.
        this.getCellValue(owner.sheet, owner.row, owner.col);
        rec = this.store.get(sheet, r, c);
        if (rec?.spillOwner === ownerKey) {
          if (owner.spillCycle) return CYCLE_ERR;
          if (owner.spill) {
            const idx = (r - owner.row) * owner.spill.cols + (c - owner.col);
            return owner.spill.values[idx] ?? EMPTY;
          }
        }
        // The spill was torn down; the cell now stands on its own.
      }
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
  ): EvalValue {
    const rows = endRow - startRow + 1;
    const cols = endCol - startCol + 1;
    if (rows * cols > MAX_MATERIALIZED_CELLS) return VALUE_ERR;
    // Record the whole rectangle for spill-cycle detection:
    // cells without records are reads too (an anchor reading its
    // own future spill cells through a range is a cycle). Only
    // the innermost frame records it, as in getCellValue.
    this.readFrames[this.readFrames.length - 1]?.rects.push({
      sheet,
      startRow,
      startCol,
      endRow,
      endCol,
    });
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

  /**
   * Evaluate a dirty formula record. Static precedents are ordered
   * topologically with an explicit stack and evaluated first, so a
   * dependency chain of any length evaluates iteratively instead
   * of recursing through getCellValue until the host stack
   * overflows. A RangeError escaping evaluation (a dynamic
   * precedent chain deeper than the host stack) degrades the cell
   * to #CALC! rather than crashing the host.
   */
  evaluateRecord(rec: CellRecord): CellValue {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    if (this.evaluating.has(key)) {
      // Provisional cycle value: the cell is mid-evaluation.
      // Cycle membership itself comes from the precedent-graph
      // SCC (dynamic precedents join it once recorded), never
      // from the evaluating stack, which can contain
      // speculative potential-anchor materializations.
      return CYCLE_ERR;
    }
    if (!rec.ast) return rec.literal;
    if (!rec.dirty) return rec.cached;
    if (this.batch) {
      const idx = this.batch.index.get(key);
      if (idx !== undefined) {
        // Evaluate the order segment up to this record, then read
        // its now-current value. A record behind the pointer was
        // re-dirtied mid-batch (a spill resize); evaluate it
        // directly, its reads jumping as needed. Cycle
        // membership is recomputed first: claims landed
        // mid-batch can create precedent edges (through the
        // records they create) that the batch-start SCC missed.
        if (idx >= this.batch.pointer) this.runBatchTo(idx);
        else {
          this.markStaticCycles([rec]);
          this.evaluateOne(rec);
        }
        return rec.cached;
      }
      // A record outside the batch (a dynamic precedent, a spill
      // anchor materializing on read): extend the batch with its
      // own precedent closure so its static chain still evaluates
      // iteratively.
      return this.evaluateBatch(rec);
    }
    // A spill claim during the batch can re-dirty records after
    // they evaluated (an anchor materialized over a coordinate
    // they read, or a precedent's value changed). Re-run rounds
    // over the batch until every record in it is clean; claims
    // converge because a re-evaluation reads the now-materialized
    // spill. A spill feedback loop (an anchor whose spill feeds
    // its own precedents) never converges: after the round cap
    // the still-dirty records are cycles. The cap bounds
    // pathological dynamic spill chains (through INDIRECT) whose
    // feedback depth exceeds it; static spill edges order in the
    // first batch and converge in a few rounds.
    this.evaluateBatch(rec);
    const seen = new Map<string, CellRecord>();
    const collect = (): void => {
      for (const r of this.lastOrder) seen.set(cellKey(r.sheet, r.row, r.col), r);
    };
    collect();
    this.settleRounds(seen, collect);
    return rec.cached;
  }

  /**
   * Re-run evaluation rounds over a settled batch until every
   * record in it is clean (see evaluateRecord for the
   * convergence argument and the round-cap cycle resolution).
   */
  private settleRounds(seen: Map<string, CellRecord>, collect: () => void): void {
    for (let round = 0; round < 64; round += 1) {
      // Dirty records that can still affect this evaluation:
      // records from the batch itself, plus array-capable
      // anchors dirtied mid-batch whose spills may cover
      // coordinates batch records read.
      const dirty = [...this.store.allRecords()].filter(
        (r) =>
          r.ast !== undefined &&
          r.dirty &&
          (seen.has(cellKey(r.sheet, r.row, r.col)) || this.evaluator.couldReturnArray(r.ast)),
      );
      if (dirty.length === 0) break;
      if (round === 63) {
        for (const r of dirty) {
          const attempt = r.spillAttempt;
          const oldRect = r.spill ?? r.spillAttempt;
          const wasCycle = r.spillCycle;
          const previousOwned =
            wasCycle && attempt ? this.spills.ownedCells(r, attempt) : new Set<string>();
          this.spills.teardownSpill(r);
          r.cached = CYCLE_ERR;
          r.cachedLambda = undefined;
          r.dirty = false;
          if (attempt && attempt.rows * attempt.cols > 1) {
            // An anchor in the feedback loop: its spill cells
            // read #CYCLE!, as in finishSpill's cycle path.
            r.spillAttempt = attempt;
            r.spillCycle = true;
            const owned = this.spills.claimCycleCells(r, attempt);
            const unchanged =
              wasCycle &&
              owned.size === previousOwned.size &&
              [...owned].every((k) => previousOwned.has(k));
            if (!unchanged) this.spills.dirtyRectDependents(r, [oldRect, attempt]);
          } else {
            r.spillAttempt = undefined;
            this.spills.dirtyRectDependents(r, [oldRect]);
          }
        }
        break;
      }
      for (const r of dirty) {
        if (!r.dirty) continue;
        this.evaluateBatch(r);
        collect();
      }
    }
  }

  /** Evaluate batch records in order up to and including an index. */
  private runBatchTo(upto: number): void {
    const batch = this.batch;
    if (!batch) return;
    while (batch.pointer <= upto && batch.pointer < batch.order.length) {
      const r = batch.order[batch.pointer];
      batch.pointer += 1;
      if (r?.ast !== undefined && r.dirty) this.evaluateOne(r);
    }
  }

  /** Order and evaluate a record's precedent closure iteratively. */
  private evaluateBatch(rec: CellRecord): CellValue {
    this.evaluateBatchRoots([rec]);
    return rec.cached;
  }

  /**
   * Order and evaluate the precedent closures of several roots
   * in one batch. recalculate() roots the batch at every dirty
   * record so a long dependency chain evaluates in a single
   * batch (one anchor snapshot, one SCC pass) instead of one
   * batch per record.
   */
  private evaluateBatchRoots(roots: readonly CellRecord[]): void {
    const outermost = this.batch === undefined;
    if (outermost) {
      this.batch = { order: [], index: new Map(), pointer: 0, anchorCache: new Map() };
    }
    const batch = this.batch;
    if (!batch) return;
    // Post-order over the precedent closure. Back-edges (cycle
    // edges) are ignored for ordering; cycle membership is
    // computed from the precedent graph in markStaticCycles.
    const order: CellRecord[] = [];
    const state = new Map<string, "visiting" | "done">();
    const stack: { rec: CellRecord; expanded: boolean }[] = roots
      .slice()
      .reverse()
      .map((rec) => ({ rec, expanded: false }));
    while (stack.length > 0) {
      const item = stack.pop();
      if (!item) break;
      const k = cellKey(item.rec.sheet, item.rec.row, item.rec.col);
      if (item.expanded) {
        state.set(k, "done");
        order.push(item.rec);
        continue;
      }
      if (state.has(k) || batch.index.has(k)) continue;
      state.set(k, "visiting");
      stack.push({ rec: item.rec, expanded: true });
      for (const precedent of this.precedentRecordsOf(item.rec)) {
        const pk = cellKey(precedent.sheet, precedent.row, precedent.col);
        if (state.has(pk) || batch.index.has(pk)) continue;
        if (precedent.ast !== undefined && precedent.dirty) {
          stack.push({ rec: precedent, expanded: false });
        }
      }
    }
    for (const r of order) {
      batch.index.set(cellKey(r.sheet, r.row, r.col), batch.order.length);
      batch.order.push(r);
    }
    this.markStaticCycles(order);
    try {
      if (outermost) {
        // Drain any records appended by batch extensions.
        while (batch.pointer < batch.order.length) {
          this.runBatchTo(batch.order.length - 1);
        }
      } else {
        for (const root of roots) {
          const idx = batch.index.get(cellKey(root.sheet, root.row, root.col));
          if (idx !== undefined) this.runBatchTo(idx);
        }
      }
    } catch (error) {
      if (error instanceof RangeError && outermost) {
        for (const root of roots) {
          if (root.dirty) {
            root.cached = CALC_ERR;
            root.dirty = false;
          }
        }
        return;
      }
      throw error;
    } finally {
      if (outermost) {
        this.lastOrder = batch.order;
        this.batch = undefined;
        this.cycleMembers.clear();
      }
    }
  }

  /**
   * Mark precedent-cycle members among a batch extension: cells
   * in a strongly connected component of the precedent graph
   * (size above one, or a self-loop) are cycle members and
   * evaluate to #CYCLE!, as in Excel - including cycles
   * through untaken IF branches. The graph spans the batch
   * records' full precedent closure, clean records included:
   * membership is a property of the precedent graph, so a
   * member re-evaluated after its cycle partner settled is
   * still a member. Edges resolve through spill ownership;
   * potential-anchor ordering edges are excluded because
   * spill coverage is dynamic. Kosaraju's algorithm with
   * explicit stacks, so deep chains never recurse.
   */
  private markStaticCycles(
    records: readonly CellRecord[],
    excludeCoverageOwner?: string,
    unmarkKey?: string,
  ): void {
    if (records.length === 0) return;
    const version = this.graph.version;
    // An exclusion recompute answers a different question
    // (membership without one anchor's coverage edges), so
    // it neither reads nor writes the cache.
    const useCache = excludeCoverageOwner === undefined;
    const cachedMember = (key: string): boolean | undefined => {
      if (!useCache) return undefined;
      const entry = this.sccCache.get(key);
      return entry?.version === version ? entry.member : undefined;
    };
    if (unmarkKey !== undefined) {
      this.cycleMembers.delete(unmarkKey);
      this.sccCache.delete(unmarkKey);
    }
    // A recompute excluding one anchor's coverage edges can
    // un-mark that anchor: its membership may rest entirely
    // on claims its current evaluation is about to tear down
    // (an obstructed spill claims nothing in the settled
    // state, so edges routed through its claims vanish).
    if (excludeCoverageOwner !== undefined) {
      this.cycleMembers.delete(excludeCoverageOwner);
    }
    const nodes = new Map<string, CellRecord>();
    const edges = new Map<string, string[]>();
    const reverse = new Map<string, string[]>();
    const queue: CellRecord[] = [];
    const computed = new Set<string>();
    for (const rec of records) {
      const key = cellKey(rec.sheet, rec.row, rec.col);
      const member = cachedMember(key);
      if (member !== undefined) {
        if (member) {
          this.cycleMembers.add(key);
          if (!rec.dirty) this.graph.markDirty(rec);
        }
        continue;
      }
      if (!nodes.has(key)) {
        nodes.set(key, rec);
        queue.push(rec);
        computed.add(key);
      }
    }
    for (const rec of queue) {
      const key = cellKey(rec.sheet, rec.row, rec.col);
      const targets = new Set<string>();
      for (const precedent of this.graph.precedentRecords(rec, true)) {
        const owner = this.spills.spillOwnerOf(
          precedent.sheet,
          precedent.row,
          precedent.col,
          precedent,
        );
        for (const target of [precedent, owner]) {
          if (target?.ast === undefined) continue;
          const tk = cellKey(target.sheet, target.row, target.col);
          // Coverage edges of the excluded anchor do not
          // count: the precedent record itself (a formula
          // cell in the range) still contributes its edge.
          if (target === owner && tk === excludeCoverageOwner) continue;
          targets.add(tk);
          if (!nodes.has(tk)) {
            nodes.set(tk, target);
            const member = cachedMember(tk);
            if (member === undefined) {
              queue.push(target);
              computed.add(tk);
            } else if (member) {
              // Boundary node: membership already computed at
              // this graph version. Stopping here is sound:
              // a path from the target back to a record being
              // computed would have put that record in the
              // target's own closure when it was cached.
              this.cycleMembers.add(tk);
            }
          }
        }
      }
      edges.set(key, [...targets]);
      for (const tk of targets) {
        const list = reverse.get(tk);
        if (list) list.push(key);
        else reverse.set(tk, [key]);
      }
    }
    // First pass: postorder over the precedent graph.
    const visited = new Set<string>();
    const postorder: string[] = [];
    for (const start of nodes.keys()) {
      if (visited.has(start)) continue;
      const stack: { key: string; expanded: boolean }[] = [{ key: start, expanded: false }];
      while (stack.length > 0) {
        const item = stack.pop();
        if (!item) break;
        if (item.expanded) {
          postorder.push(item.key);
          continue;
        }
        if (visited.has(item.key)) continue;
        visited.add(item.key);
        stack.push({ key: item.key, expanded: true });
        for (const next of edges.get(item.key) ?? []) {
          if (!visited.has(next)) stack.push({ key: next, expanded: false });
        }
      }
    }
    // Second pass: components on the reversed graph.
    const memberKeys = new Set<string>();
    const assigned = new Set<string>();
    for (let i = postorder.length - 1; i >= 0; i -= 1) {
      const start = postorder[i];
      if (!start || assigned.has(start)) continue;
      const component: string[] = [];
      const stack = [start];
      assigned.add(start);
      while (stack.length > 0) {
        const key = stack.pop();
        if (!key) break;
        component.push(key);
        for (const next of reverse.get(key) ?? []) {
          if (!assigned.has(next)) {
            assigned.add(next);
            stack.push(next);
          }
        }
      }
      const selfLoop = component.length === 1 && (edges.get(start) ?? []).includes(start);
      if (component.length > 1 || selfLoop) {
        for (const key of component) {
          memberKeys.add(key);
          this.cycleMembers.add(key);
          // A clean member's cached value predates its
          // membership (an edge can appear when a spill claim
          // creates the record a precedent range reads):
          // dirty it so re-evaluation applies the cycle value.
          const rec = nodes.get(key);
          if (rec && !rec.dirty) this.graph.markDirty(rec);
        }
      }
    }
    if (useCache) {
      for (const key of computed) {
        this.sccCache.set(key, { version, member: memberKeys.has(key) });
      }
    }
  }

  /**
   * Precedent records for ordering: the graph's expanded
   * precedents, resolved through spill ownership, plus potential
   * spill anchors - dirty array-capable formulas above-left of a
   * coordinate this formula reads, whose spills may cover it.
   * Ordering anchors before readers lets spill claims land before
   * the read; back-edges (an anchor depending on its reader) are
   * ignored for ordering and resolve through re-evaluation
   * rounds, diverging only for genuine spill cycles.
   */
  private precedentRecordsOf(rec: CellRecord): CellRecord[] {
    const out = new Map<string, CellRecord>();
    const add = (target: CellRecord | undefined): void => {
      if (target) out.set(cellKey(target.sheet, target.row, target.col), target);
    };
    for (const precedent of this.graph.precedentRecords(rec)) {
      add(precedent);
      add(this.spills.spillOwnerOf(precedent.sheet, precedent.row, precedent.col, precedent));
    }
    const { cells, rects } = this.graph.readCoords(rec);
    const addAnchors = (sheet: string, row: number, col: number): void => {
      add(this.spills.spillOwnerOf(sheet, row, col, undefined));
      for (const anchor of this.potentialAnchors(sheet)) {
        if (anchor === rec) continue;
        if (anchor.row <= row && anchor.col <= col) add(anchor);
      }
    };
    for (const cell of cells) addAnchors(cell.sheet, cell.row, cell.col);
    for (const rect of rects) addAnchors(rect.sheet, rect.endRow, rect.endCol);
    return [...out.values()];
  }

  /**
   * Dirty array-capable formula records on a sheet, snapshotted
   * once per batch. Anchors evaluated since the snapshot stay in
   * the list; ordering skips clean precedents. Outside a batch
   * the list is computed fresh.
   */
  potentialAnchors(sheet: string): CellRecord[] {
    const batch = this.batch;
    if (batch) {
      let anchors = batch.anchorCache.get(sheet);
      if (!anchors) {
        anchors = this.computePotentialAnchors(sheet);
        batch.anchorCache.set(sheet, anchors);
      }
      return anchors;
    }
    return this.computePotentialAnchors(sheet);
  }

  private computePotentialAnchors(sheet: string): CellRecord[] {
    const anchors: CellRecord[] = [];
    for (const other of this.store.recordsOf(sheet)) {
      if (other.ast !== undefined && other.dirty && this.evaluator.couldReturnArray(other.ast)) {
        anchors.push(other);
      }
    }
    return anchors;
  }

  /** Evaluate one record whose precedents are already current. */
  private evaluateOne(rec: CellRecord): CellValue {
    const key = cellKey(rec.sheet, rec.row, rec.col);
    if (this.evaluating.has(key)) {
      return CYCLE_ERR;
    }
    if (!rec.ast) return rec.literal;
    const before = rec.cached;
    // Snapshot the previous spill state for finishSpill's
    // change detection. The spill itself stays claimed during
    // evaluation (nested readers see the previous projections;
    // the anchor's own reads bypass them in getCellValue), so
    // no reader observes a torn-down intermediate state.
    const oldSpill = rec.spill;
    const oldRect = rec.spill ?? rec.spillAttempt;
    const hadClaim = oldSpill !== undefined || rec.spillCycle;
    const wasSpillCycle = rec.spillCycle;
    const previousOwned =
      hadClaim && oldRect ? this.spills.ownedCells(rec, oldRect) : new Set<string>();
    this.evaluating.add(key);
    this.evaluatingStack.push(key);
    const frame = {
      cells: new Set<string>(),
      rects: [] as {
        sheet: string;
        startRow: number;
        startCol: number;
        endRow: number;
        endCol: number;
      }[],
    };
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
        this.graph.recordChanged(rec);
      }
      // Dynamic precedents (INDIRECT/OFFSET targets) replace the
      // previous evaluation's set; a changed set re-derives the
      // dependents index so stale targets stop dirtying this cell.
      const dynamic = mergePrecedents(dynamicFrame.collected);
      const dynamicJson = dynamic ? JSON.stringify(dynamic) : undefined;
      const previousJson = rec.dynamicPrecedents
        ? JSON.stringify(rec.dynamicPrecedents)
        : undefined;
      const dynamicChanged = dynamicJson !== previousJson;
      if (dynamicChanged) {
        rec.dynamicPrecedents = dynamic;
        this.graph.recordChanged(rec);
      }
      // A changed dynamic precedent set can change this cell's
      // cycle membership (an OFFSET base inside its own spill,
      // say): recompute membership with the new precedents and
      // the claims this evaluation landed, and re-evaluate
      // only when membership actually changed. The set is
      // stable on re-evaluation, so this converges in one
      // extra round; an INDIRECT re-target that forms no
      // cycle costs no extra evaluation.
      const redirtyForDynamic = (): void => {
        if (!dynamicChanged) return;
        const wasMember = inCycle;
        this.markStaticCycles([rec], undefined, key);
        if (this.cycleMembers.has(key) !== wasMember) this.graph.markDirty(rec);
      };
      let inCycle = this.cycleMembers.has(key);
      // Membership resting only on this anchor's own spill
      // coverage is phantom when the current evaluation tears
      // that coverage down: a scalar or lambda result claims
      // nothing, and an obstructed spill claims nothing. In
      // the settled state the coverage edges vanish, so
      // recompute membership without them; a genuine cycle
      // (through formula precedents) survives the exclusion.
      const membershipWithoutOwnCoverage = (): boolean => {
        this.markStaticCycles([rec], key);
        return this.cycleMembers.has(key);
      };
      if (result.kind === "range" && result.rows * result.cols > 1) {
        rec.cachedLambda = undefined;
        const readOwnCell = (r: number, c: number): boolean =>
          frame.cells.has(cellKey(rec.sheet, r, c)) ||
          frame.rects.some(
            (rect) =>
              rect.sheet === rec.sheet &&
              r >= rect.startRow &&
              r <= rect.endRow &&
              c >= rect.startCol &&
              c <= rect.endCol,
          );
        let effectiveReadOwnCell = readOwnCell;
        const attempt = {
          rows: Math.min(result.rows, MAX_ROW - rec.row + 1),
          cols: Math.min(result.cols, MAX_COL - rec.col + 1),
        };
        let readsOwnCell = false;
        for (let r = rec.row; r < rec.row + attempt.rows && !readsOwnCell; r += 1) {
          for (let c = rec.col; c < rec.col + attempt.cols; c += 1) {
            if (r === rec.row && c === rec.col) continue;
            if (readOwnCell(r, c)) {
              readsOwnCell = true;
              break;
            }
          }
        }
        if (
          (inCycle || readsOwnCell) &&
          this.spills.spillObstructed(rec, attempt) &&
          !membershipWithoutOwnCoverage()
        ) {
          inCycle = false;
          effectiveReadOwnCell = () => false;
        }
        const spilled = this.spills.finishSpill(
          rec,
          result,
          effectiveReadOwnCell,
          inCycle,
          oldSpill,
          hadClaim,
          wasSpillCycle,
          previousOwned,
        );
        this.noteValueChange(rec, before, spilled);
        redirtyForDynamic();
        return spilled;
      }
      // A scalar or lambda result tears the previous claim
      // down: membership resting only on that claim's
      // coverage edges does not survive into the settled
      // state.
      if (inCycle && hadClaim && !membershipWithoutOwnCoverage()) inCycle = false;
      this.spills.teardownSpill(rec);
      rec.spillAttempt = undefined;
      if (result.kind === "lambda") {
        // A lambda cell displays #CALC! and holds the lambda for
        // invocation through references and calls.
        rec.cachedLambda = inCycle ? undefined : result;
        rec.cached = inCycle ? CYCLE_ERR : CALC_ERR;
        rec.dirty = false;
        if (hadClaim) this.spills.dirtyRectDependents(rec, [oldRect]);
        this.noteValueChange(rec, before, rec.cached);
        redirtyForDynamic();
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
      // A formula result longer than the cell text limit fails
      // with #VALUE! instead of storing an unbounded string.
      if (value.kind === "string" && value.value.length > MAX_STRING_LENGTH) {
        value = VALUE_ERR;
      }
      rec.cached = value;
      rec.dirty = false;
      if (hadClaim) this.spills.dirtyRectDependents(rec, [oldRect]);
      this.noteValueChange(rec, before, value);
      redirtyForDynamic();
      return value;
    } finally {
      this.evaluator.endDynamicCollection(dynamicFrame);
      this.readFrames.pop();
      this.evaluating.delete(key);
      const at = this.evaluatingStack.lastIndexOf(key);
      if (at >= 0) this.evaluatingStack.splice(at, 1);
    }
  }

  /**
   * When an evaluation changes a cell's value, dependents that
   * already evaluated against the old value (spill readers ahead
   * of an anchor in batch order) must re-evaluate. Dependents
   * still dirty are unaffected: dirty propagation stops at them.
   */
  private noteValueChange(rec: CellRecord, before: CellValue, after: CellValue): void {
    if (cellValuesEqual(before, after)) return;
    this.graph.markDependentsDirty(
      rec.sheet,
      rec.row,
      rec.col,
      cellKey(rec.sheet, rec.row, rec.col),
    );
  }

  /** Evaluate every dirty formula cell, volatile-affected included. */
  recalculate(): void {
    this.graph.dirtyAnchorsPending = true;
    this.graph.dirtyVolatileAffected();
    // One batch per pass over every dirty record: spill claims
    // during a pass can dirty records already passed, so repeat
    // until a pass finds nothing dirty. Rounds inside the pass
    // settle spill feedback (with the round-cap cycle
    // resolution) before the next pass re-collects.
    for (let pass = 0; pass < 100; pass += 1) {
      const roots = [...this.store.allRecords()].filter(
        (rec) => rec.ast !== undefined && rec.dirty,
      );
      if (roots.length === 0) break;
      this.evaluateBatchRoots(roots);
      const seen = new Map<string, CellRecord>();
      const collect = (): void => {
        for (const r of this.lastOrder) seen.set(cellKey(r.sheet, r.row, r.col), r);
      };
      collect();
      this.settleRounds(seen, collect);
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
    let result: EvalValue;
    try {
      result = this.evaluator.evaluate(ast, ctx);
    } catch (error) {
      // A dynamic precedent chain deeper than the host stack
      // degrades to #CALC! instead of crashing the host.
      if (error instanceof RangeError) return CALC_ERR;
      throw error;
    }
    if (result.kind === "lambda") return CALC_ERR;
    const value = scalarize(result, origin.row, origin.col);
    // Same materialization as a stored formula result: an empty
    // scalar result is 0.
    return value.kind === "empty" ? num(0) : value;
  }
}
