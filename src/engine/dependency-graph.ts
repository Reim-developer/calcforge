/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Dependency graph: the dependents index over cell precedents,
 * dirty propagation, and the volatile-affected fixpoint.
 *
 * The graph reads precedents from cell records (static precedents
 * from parsing, dynamic precedents from the latest evaluation) and
 * answers two questions for the rest of the engine: which cells
 * depend on a changed cell, and which cells are volatile-affected.
 * Table rectangles and spill-attempt rectangles also create
 * dependencies; both are consulted through narrow interfaces so
 * the graph does not own table or spill state.
 */
import { cellKey, normalizeRange, rangeContains, type RangeCoord } from "@/parser/address";
import { lambdaShape, letShape, type Node, type Precedents } from "@/parser/ast";
import {
  effectivePrecedents,
  mergePrecedents,
  type CellRecord,
  type CellStore,
} from "@/engine/cell-store";
import {
  dataEndRow,
  dataStartRow,
  tableBodyContains,
  tableColumnIndex,
  tableContains,
  totalsRowOf,
  type TableModel,
} from "@/engine/tables";
import type { FunctionRegistry } from "@/functions/registry";

/** Table lookup the graph needs for structured-reference dependencies. */
export interface TableLookup {
  /**
   * The table a structured reference resolves against: the named
   * table, or the table containing the referencing cell when the
   * reference is unqualified.
   */
  resolve(name: string | undefined, sheet: string, r: number, c: number): TableModel | undefined;
  /** Every table model. */
  all(): Iterable<TableModel>;
}

/** A defined name holding a lambda: its body's precedents and volatility. */
export interface NamedLambdaInfo {
  /** Free precedents of the lambda body (parameters excluded). */
  readonly precedents: Precedents;
  /** True when the lambda body contains a volatile call. */
  readonly volatileBody: boolean;
}

/** Spill-attempt rectangles the graph treats as dependencies. */
export interface SpillWatchProvider {
  /** Anchors with a spill attempt; their rectangles watch for changes. */
  watchers(): readonly CellRecord[];
  /** Rebuild the watch list from the given records. */
  rebuildWatch(records: Iterable<CellRecord>): void;
  /** Refresh one record's watch membership after it changes. */
  refreshWatcher(rec: CellRecord): void;
  /** Whether a cell lies inside an anchor's attempted spill rectangle. */
  inAttemptRect(owner: CellRecord, r: number, c: number): boolean;
  /** Visit every cell of a spill rectangle except the anchor itself. */
  forEachRectCell(
    rec: CellRecord,
    rect: { rows: number; cols: number },
    fn: (r: number, c: number) => void,
  ): void;
}

/** One indexed range precedent: a dependent record and its rectangle. */
interface RangeEntry {
  readonly rec: CellRecord;
  readonly startRow: number;
  readonly endRow: number;
  readonly startCol: number;
  readonly endCol: number;
}

/** Ranges taller than this index in the wide list, not row buckets. */
const RANGE_BUCKET_MAX_HEIGHT = 64;

export class DependencyGraph {
  /** Lazily built dependents index; invalidated when formulas change. */
  private dependentsIndex: Map<string, CellRecord[]> | undefined;
  /** Range precedents bucketed by sheet and start row (narrow ranges). */
  private rangeBuckets = new Map<string, Map<number, RangeEntry[]>>();
  /** Range precedents taller than the bucket height, by sheet. */
  private wideRanges = new Map<string, RangeEntry[]>();
  /** Records with 3D range precedents (scanned; spans resolve live). */
  private range3dDependents: CellRecord[] = [];
  /** Records with structured-reference precedents (scanned). */
  private tableDependents: CellRecord[] = [];
  /** Per-record precedents expanded through named lambdas (index build). */
  private expandedPrecedents = new Map<CellRecord, Precedents | undefined>();
  /** Per-record: a referenced named lambda has a volatile body. */
  private namedLambdaVolatile = new Map<CellRecord, boolean>();
  /**
   * True when some formula cell is dirty (or volatile) and might
   * spill over cells being read. Guards anchor evaluation so
   * reading large empty ranges does not rescan every record.
   */
  private dirtyAnchors = false;
  /** True once any formula contains a volatile function. */
  private volatileSeen = false;
  /**
   * Precedent-graph version: bumped whenever precedent edges
   * can change (formula writes, dynamic precedent changes,
   * spill claim changes, index rebuilds). Cycle-membership
   * caching keys on it; value changes and dirtying do not
   * bump it, because membership is a property of the edges.
   */
  private graphVersion = 0;

  /** Current precedent-graph version (see graphVersion). */
  get version(): number {
    return this.graphVersion;
  }

  /** Note that precedent edges may have changed. */
  bumpVersion(): void {
    this.graphVersion += 1;
  }

  constructor(
    private readonly store: CellStore,
    private readonly registry: FunctionRegistry,
    private readonly tables: TableLookup,
    private readonly spills: SpillWatchProvider,
    private readonly volatileRecalc: boolean,
    private readonly namedLambda: (name: string) => NamedLambdaInfo | undefined,
  ) {}

  /** Whether dirty formula cells might spill over cells being read. */
  get dirtyAnchorsPending(): boolean {
    return this.dirtyAnchors;
  }

  set dirtyAnchorsPending(value: boolean) {
    this.dirtyAnchors = value;
  }

  /** Mark a record dirty and note that anchors may need evaluation. */
  markDirty(rec: CellRecord): void {
    rec.dirty = true;
    this.dirtyAnchors = true;
  }

  /** Drop the dependents index; it rebuilds on next use. */
  invalidateIndex(): void {
    this.dependentsIndex = undefined;
  }

  /**
   * Update the dependents index for one changed record in place:
   * remove its old precedent entries, index its new precedents,
   * and propagate any volatility change to its dependents. This
   * keeps repeated setFormula calls proportional to the changed
   * record instead of rebuilding the whole index per write.
   */
  recordChanged(rec: CellRecord): void {
    this.bumpVersion();
    if (!this.dependentsIndex) return;
    const old = this.expandedPrecedents.get(rec);
    if (old) {
      for (const cell of old.cells) {
        const key = cellKey(
          this.canonicalSheet(cell.sheet ?? rec.sheet),
          cell.coord.row,
          cell.coord.col,
        );
        const list = this.dependentsIndex.get(key);
        if (list) {
          const at = list.indexOf(rec);
          if (at >= 0) list.splice(at, 1);
          if (list.length === 0) this.dependentsIndex.delete(key);
        }
      }
      this.removeRangeEntries(rec, old.ranges);
    }
    this.range3dDependents = this.range3dDependents.filter((r) => r !== rec);
    this.tableDependents = this.tableDependents.filter((r) => r !== rec);
    const expanded = this.expandPrecedents(rec);
    this.expandedPrecedents.set(rec, expanded);
    if (expanded) {
      for (const cell of expanded.cells) {
        const key = cellKey(
          this.canonicalSheet(cell.sheet ?? rec.sheet),
          cell.coord.row,
          cell.coord.col,
        );
        const list = this.dependentsIndex.get(key) ?? [];
        list.push(rec);
        this.dependentsIndex.set(key, list);
      }
      for (const range of expanded.ranges) this.addRangeEntry(rec, range);
      if (expanded.ranges3d.length > 0) this.range3dDependents.push(rec);
      if (expanded.tables.length > 0) this.tableDependents.push(rec);
    }
    this.spills.refreshWatcher(rec);
    this.refreshVolatile(rec);
  }

  /** Canonical sheet name for a precedent's as-written sheet. */
  private canonicalSheet(sheet: string): string {
    return this.store.resolveSheetName(sheet) ?? sheet;
  }

  private addRangeEntry(rec: CellRecord, range: RangeCoord): void {
    const sheet = this.canonicalSheet(range.sheet ?? rec.sheet);
    const entry: RangeEntry = {
      rec,
      startRow: Math.min(range.startRow, range.endRow),
      endRow: Math.max(range.startRow, range.endRow),
      startCol: Math.min(range.startCol, range.endCol),
      endCol: Math.max(range.startCol, range.endCol),
    };
    if (entry.endRow - entry.startRow > RANGE_BUCKET_MAX_HEIGHT) {
      const list = this.wideRanges.get(sheet) ?? [];
      list.push(entry);
      this.wideRanges.set(sheet, list);
      return;
    }
    let byRow = this.rangeBuckets.get(sheet);
    if (!byRow) {
      byRow = new Map();
      this.rangeBuckets.set(sheet, byRow);
    }
    const list = byRow.get(entry.startRow) ?? [];
    list.push(entry);
    byRow.set(entry.startRow, list);
  }

  private removeRangeEntries(rec: CellRecord, ranges: readonly RangeCoord[]): void {
    for (const range of ranges) {
      const sheet = this.canonicalSheet(range.sheet ?? rec.sheet);
      const startRow = Math.min(range.startRow, range.endRow);
      const endRow = Math.max(range.startRow, range.endRow);
      if (endRow - startRow > RANGE_BUCKET_MAX_HEIGHT) {
        const list = this.wideRanges.get(sheet);
        if (list) {
          this.wideRanges.set(
            sheet,
            list.filter((e) => e.rec !== rec),
          );
        }
      } else {
        const byRow = this.rangeBuckets.get(sheet);
        const list = byRow?.get(startRow);
        if (byRow && list) {
          byRow.set(
            startRow,
            list.filter((e) => e.rec !== rec),
          );
        }
      }
    }
  }

  /**
   * Recompute one record's volatile-affected flag from its
   * precedents, propagating flips to dependents. Runs only when
   * volatility exists somewhere; otherwise the flag is the
   * record's own volatile bit.
   */
  private refreshVolatile(rec: CellRecord): void {
    const anyVolatile = this.volatileSeen || [...this.namedLambdaVolatile.values()].some(Boolean);
    if (!anyVolatile) {
      rec.volatileAffected = rec.volatile || (this.namedLambdaVolatile.get(rec) ?? false);
      return;
    }
    const queue: CellRecord[] = [rec];
    const seen = new Set<string>();
    for (const current of queue) {
      const key = cellKey(current.sheet, current.row, current.col);
      if (seen.has(key)) continue;
      seen.add(key);
      const p = this.expandedPrecedents.get(current);
      const affected =
        current.volatile ||
        (this.namedLambdaVolatile.get(current) ?? false) ||
        (p ? this.precedentsVolatile(current, p) : false);
      if (affected !== current.volatileAffected) {
        current.volatileAffected = affected;
        queue.push(...this.dependentsOf(current.sheet, current.row, current.col));
      }
    }
  }

  /** Record that a volatile formula exists (enables volatile policy). */
  noteVolatile(): void {
    this.volatileSeen = true;
  }

  /**
   * Whether an AST contains a volatile function call. Scope-aware:
   * a LET/LAMBDA local shadows the registry function of the same
   * name, and a LAMBDA body counts (a cell holding or invoking a
   * volatile-bodied lambda re-evaluates with the volatile policy).
   */
  astIsVolatile(node: Node): boolean {
    let found = false;
    const walk = (n: Node, locals: ReadonlySet<string>): void => {
      if (found) return;
      switch (n.type) {
        case "call": {
          if (n.name === "LET") {
            const shape = letShape(n.args);
            if (shape) {
              const scope = new Set(locals);
              for (const binding of shape.bindings) {
                walk(binding.value, scope);
                if (binding.name !== "") scope.add(binding.name.toUpperCase());
              }
              walk(shape.body, scope);
              break;
            }
          }
          if (n.name === "LAMBDA") {
            const shape = lambdaShape(n.args);
            if (shape) {
              const scope = new Set(locals);
              for (const param of shape.params) {
                if (param.name !== "") scope.add(param.name.toUpperCase());
              }
              walk(shape.body, scope);
              break;
            }
          }
          if (!locals.has(n.name.toUpperCase()) && this.registry.isVolatileId(n.nameId)) {
            found = true;
          }
          for (const a of n.args) walk(a, locals);
          break;
        }
        case "invoke":
          walk(n.callee, locals);
          for (const a of n.args) walk(a, locals);
          break;
        case "unary":
          walk(n.operand, locals);
          break;
        case "binary":
        case "intersect":
          walk(n.left, locals);
          walk(n.right, locals);
          break;
        case "union":
          for (const p of n.parts) walk(p, locals);
          break;
        case "array":
          for (const r of n.rows) for (const c of r) walk(c, locals);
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
    walk(node, new Set<string>());
    return found;
  }

  /** Build the dependents index when it is stale. */
  ensureIndex(): void {
    if (!this.dependentsIndex) this.buildIndex();
  }

  private buildIndex(): void {
    this.bumpVersion();
    this.dependentsIndex = new Map();
    this.rangeBuckets = new Map();
    this.wideRanges = new Map();
    this.range3dDependents = [];
    this.tableDependents = [];
    this.expandedPrecedents = new Map();
    this.namedLambdaVolatile = new Map();
    const records = [...this.store.allRecords()];
    this.spills.rebuildWatch(records);
    for (const rec of records) {
      const p = this.expandPrecedents(rec);
      this.expandedPrecedents.set(rec, p);
      if (!p) continue;
      for (const cell of p.cells) {
        const key = cellKey(
          this.canonicalSheet(cell.sheet ?? rec.sheet),
          cell.coord.row,
          cell.coord.col,
        );
        const list = this.dependentsIndex.get(key) ?? [];
        list.push(rec);
        this.dependentsIndex.set(key, list);
      }
      for (const range of p.ranges) this.addRangeEntry(rec, range);
      if (p.ranges3d.length > 0) this.range3dDependents.push(rec);
      if (p.tables.length > 0) this.tableDependents.push(rec);
    }
    this.computeVolatileAffected(records);
  }

  /**
   * A record's precedents expanded through defined names holding
   * lambdas: a formula calling a named lambda depends on the
   * lambda body's free precedents, transitively through further
   * named lambdas. Also records whether any reached lambda body
   * is volatile.
   */
  private expandPrecedents(rec: CellRecord): Precedents | undefined {
    const base = effectivePrecedents(rec);
    if (!base) return undefined;
    const sets: Precedents[] = [base];
    const visited = new Set<string>();
    const queue = [...base.names];
    let volatileBody = false;
    while (queue.length > 0) {
      const name = queue.shift();
      if (name === undefined) break;
      const key = name.toUpperCase();
      if (visited.has(key)) continue;
      visited.add(key);
      const info = this.namedLambda(name);
      if (!info) continue;
      volatileBody = volatileBody || info.volatileBody;
      sets.push(info.precedents);
      queue.push(...info.precedents.names);
    }
    this.namedLambdaVolatile.set(rec, volatileBody);
    return mergePrecedents(sets);
  }

  /**
   * A cell is volatile-affected when it is volatile itself or any
   * of its (static or dynamic) precedents is volatile-affected.
   * Computed to a fixpoint whenever the dependents index is rebuilt.
   */
  private computeVolatileAffected(records: readonly CellRecord[]): void {
    for (const rec of records) {
      rec.volatileAffected = rec.volatile || (this.namedLambdaVolatile.get(rec) ?? false);
    }
    if (!this.volatileSeen && ![...this.namedLambdaVolatile.values()].some(Boolean)) return;
    let changed = true;
    while (changed) {
      changed = false;
      for (const rec of records) {
        if (rec.volatileAffected) continue;
        const p = this.expandedPrecedents.get(rec);
        if (p && this.precedentsVolatile(rec, p)) {
          rec.volatileAffected = true;
          changed = true;
        }
      }
    }
  }

  private precedentsVolatile(rec: CellRecord, p: Precedents): boolean {
    const recordAt = (sheet: string, r: number, c: number): CellRecord | undefined =>
      this.store.get(this.canonicalSheet(sheet), r, c);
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
      for (const other of this.store.recordsOf(sheet)) {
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
      const span = this.store.sheetSpan(r3.sheetFrom, r3.sheetTo);
      if (span?.some((sheet) => rectVolatile(sheet, r3.range))) return true;
    }
    for (const tableName of p.tables) {
      const t = this.tables.resolve(tableName, rec.sheet, rec.row, rec.col);
      if (!t) continue;
      for (const other of this.store.recordsOf(t.sheet)) {
        if (other.volatileAffected && tableContains(t, other.row, other.col)) return true;
      }
    }
    return false;
  }

  /**
   * Volatile policy: when volatile recalculation is enabled, every
   * volatile-affected cell is dirty after any workbook change, so
   * it re-evaluates on the next read or recalculation pass.
   */
  dirtyVolatileAffected(): void {
    if (!this.volatileRecalc || !this.volatileSeen) return;
    this.ensureIndex();
    for (const rec of this.store.allRecords()) {
      if (rec.ast !== undefined && rec.volatileAffected && !rec.dirty) {
        this.markDirty(rec);
      }
    }
  }

  /** Every formula cell that depends on the given cell. */
  dependentsOf(sheet: string, r: number, c: number): CellRecord[] {
    this.ensureIndex();
    const out: CellRecord[] = [...(this.dependentsIndex?.get(cellKey(sheet, r, c)) ?? [])];
    const isSelf = (rec: CellRecord): boolean =>
      rec.sheet === sheet && rec.row === r && rec.col === c;
    const byRow = this.rangeBuckets.get(sheet);
    if (byRow) {
      for (let startRow = Math.max(1, r - RANGE_BUCKET_MAX_HEIGHT); startRow <= r; startRow += 1) {
        const entries = byRow.get(startRow);
        if (!entries) continue;
        for (const entry of entries) {
          if (entry.endRow < r || entry.startCol > c || entry.endCol < c) continue;
          if (!isSelf(entry.rec)) out.push(entry.rec);
        }
      }
    }
    for (const entry of this.wideRanges.get(sheet) ?? []) {
      if (entry.startRow > r || entry.endRow < r || entry.startCol > c || entry.endCol < c) {
        continue;
      }
      if (!isSelf(entry.rec)) out.push(entry.rec);
    }
    // A structured reference depends on its table's whole
    // rectangle (headers and totals included: renames and totals
    // changes re-resolve the reference).
    for (const rec of this.tableDependents) {
      if (isSelf(rec)) continue;
      const p = this.expandedPrecedents.get(rec);
      if (!p) continue;
      for (const tableName of p.tables) {
        const t = this.tables.resolve(tableName, rec.sheet, rec.row, rec.col);
        if (t?.sheet === sheet && tableContains(t, r, c)) {
          out.push(rec);
          break;
        }
      }
    }
    // A 3D reference depends on the rectangle on every sheet of
    // its span; the span is resolved against current sheet order.
    for (const rec of this.range3dDependents) {
      if (isSelf(rec)) continue;
      const p = this.expandedPrecedents.get(rec);
      if (!p) continue;
      for (const r3 of p.ranges3d) {
        const span = this.store.sheetSpan(r3.sheetFrom, r3.sheetTo);
        if (!span?.includes(sheet)) continue;
        const normalized = normalizeRange({ ...r3.range, sheet });
        if (rangeContains(normalized, sheet, r, c)) {
          out.push(rec);
          break;
        }
      }
    }
    // A spill anchor depends on every cell in its attempted
    // rectangle: a write there can obstruct or unblock the spill.
    for (const owner of this.spills.watchers()) {
      if (owner.sheet !== sheet) continue;
      if (owner.row === r && owner.col === c) continue;
      if (this.spills.inAttemptRect(owner, r, c)) out.push(owner);
    }
    return out;
  }

  /** Mark every transitive dependent of a changed cell dirty. */
  markDependentsDirty(sheet: string, r: number, c: number, excludeKey?: string): void {
    const queue: { sheet: string; row: number; col: number }[] = [{ sheet, row: r, col: c }];
    // A data-body edit changes the column's totals cell: treat the
    // totals coordinate as changed so its dependents dirty too.
    for (const t of this.tables.all()) {
      if (t.sheet === sheet && tableBodyContains(t, r, c)) {
        const totals = totalsRowOf(t);
        if (totals !== undefined) queue.push({ sheet, row: totals, col: c });
      }
    }
    // Coordinates queued for dependent scans and records already
    // processed are tracked separately: enqueueing an anchor's
    // rectangle must not suppress dirtying a record that sits
    // inside that rectangle (a second anchor, for instance).
    const queuedCoords = new Set<string>([cellKey(sheet, r, c)]);
    const processedRecords = new Set<string>();
    if (excludeKey) processedRecords.add(excludeKey);
    for (const current of queue) {
      for (const dep of this.dependentsOf(current.sheet, current.row, current.col)) {
        const key = cellKey(dep.sheet, dep.row, dep.col);
        if (processedRecords.has(key)) continue;
        processedRecords.add(key);
        // A record that is already dirty has dirty dependents:
        // every dirtying path propagates transitively, and a
        // dependent can only become clean by evaluating, which
        // evaluates its precedents first. Stopping here keeps
        // repeated writes along a chain linear instead of
        // re-walking the whole dependent closure per write.
        if (dep.dirty) continue;
        this.markDirty(dep);
        if (!queuedCoords.has(key)) {
          queuedCoords.add(key);
          queue.push({ sheet: dep.sheet, row: dep.row, col: dep.col });
        }
        // Dependents of spilled cells depend on the anchor
        // transitively: enqueue the anchor's rectangle so they are
        // dirtied too.
        const rect = dep.spill ?? dep.spillAttempt;
        if (rect) {
          this.spills.forEachRectCell(dep, rect, (rr, cc) => {
            const cellK = cellKey(dep.sheet, rr, cc);
            if (queuedCoords.has(cellK)) return;
            queuedCoords.add(cellK);
            queue.push({ sheet: dep.sheet, row: rr, col: cc });
          });
        }
      }
    }
  }

  /**
   * Stored records a formula's expanded precedents touch: precedent
   * cells, records inside precedent ranges and table rectangles,
   * and spill anchors. The recalculator orders evaluation over
   * these records iteratively, so dependency chains of any length
   * evaluate without growing the host stack.
   */
  precedentRecords(rec: CellRecord, precise = false): CellRecord[] {
    this.ensureIndex();
    const p = this.expandedPrecedents.get(rec);
    if (!p) return [];
    const out = new Map<string, CellRecord>();
    const add = (target: CellRecord | undefined): void => {
      if (target) out.set(cellKey(target.sheet, target.row, target.col), target);
    };
    const addCell = (sheet: string, r: number, c: number): void => {
      const canonical = this.store.resolveSheetName(sheet) ?? sheet;
      add(this.store.get(canonical, r, c));
    };
    for (const cell of p.cells) {
      addCell(cell.sheet ?? rec.sheet, cell.coord.row, cell.coord.col);
    }
    for (const s of p.spillRefs) {
      addCell(s.sheet ?? rec.sheet, s.coord.row, s.coord.col);
    }
    const addRect = (sheet: string, range: RangeCoord): void => {
      const canonical = this.store.resolveSheetName(sheet) ?? sheet;
      const normalized = normalizeRange({ ...range, sheet: canonical });
      for (const other of this.store.recordsOf(canonical)) {
        if (rangeContains(normalized, canonical, other.row, other.col)) add(other);
      }
    };
    for (const range of p.ranges) addRect(range.sheet ?? rec.sheet, range);
    for (const r3 of p.ranges3d) {
      const span = this.store.sheetSpan(r3.sheetFrom, r3.sheetTo);
      if (span) for (const sheet of span) addRect(sheet, r3.range);
    }
    if (precise) {
      // Cycle membership needs the rectangle each structured
      // reference actually reads: whole-table expansion would
      // make a totals-row SUBTOTAL over a data column its own
      // precedent. Unresolvable references read nothing (they
      // evaluate to an error); table existence changes still
      // dirty dependents through the tables list.
      for (const ref of p.structured) {
        const rect = this.resolveStructuredRect(rec, ref);
        if (rect) addRect(rect.sheet ?? rec.sheet, rect);
      }
    } else {
      for (const tableName of p.tables) {
        const t = this.tables.resolve(tableName, rec.sheet, rec.row, rec.col);
        if (!t) continue;
        for (const other of this.store.recordsOf(t.sheet)) {
          if (tableContains(t, other.row, other.col)) add(other);
        }
      }
    }
    return [...out.values()];
  }

  /**
   * The rectangle a structured reference reads, mirroring the
   * table engine's resolution: column span from the named
   * columns, row band from the specifiers (the last band wins;
   * this-row pins the referencing cell's row).
   */
  private resolveStructuredRect(
    rec: CellRecord,
    ref: Precedents["structured"][number],
  ): RangeCoord | undefined {
    const model = this.tables.resolve(ref.table, rec.sheet, rec.row, rec.col);
    if (!model) return undefined;
    let startCol = model.startCol;
    let endCol = model.endCol;
    if (ref.columnFrom !== undefined) {
      const fromIdx = tableColumnIndex(model, ref.columnFrom);
      if (fromIdx === undefined) return undefined;
      const toIdx = ref.columnTo !== undefined ? tableColumnIndex(model, ref.columnTo) : fromIdx;
      if (toIdx === undefined) return undefined;
      startCol = model.startCol + Math.min(fromIdx, toIdx);
      endCol = model.startCol + Math.max(fromIdx, toIdx);
    }
    const bodyStart = dataStartRow(model);
    const bodyEnd = dataEndRow(model);
    let startRow = bodyStart;
    let endRow = bodyEnd;
    for (const spec of ref.specifiers) {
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
          if (!model.headerRow) return undefined;
          startRow = model.startRow;
          endRow = model.startRow;
          break;
        case "totals": {
          const totals = totalsRowOf(model);
          if (totals === undefined) return undefined;
          startRow = totals;
          endRow = totals;
          break;
        }
        case "thisrow":
          break;
      }
    }
    if (ref.specifiers.includes("thisrow")) {
      const totals = totalsRowOf(model);
      if (rec.row >= bodyStart && rec.row <= bodyEnd) {
        startRow = rec.row;
        endRow = rec.row;
      } else if (totals !== undefined && rec.row === totals) {
        startRow = totals;
        endRow = totals;
      } else {
        return undefined;
      }
    }
    if (endRow < startRow) return undefined;
    return {
      sheet: model.sheet,
      startRow: startRow as never,
      startCol: startCol as never,
      endRow: endRow as never,
      endCol: endCol as never,
    };
  }

  /**
   * Coordinates a formula reads, as cells and rectangles with
   * canonical sheet names: precedent cells, spill references,
   * ranges, 3D ranges per spanned sheet, and table rectangles.
   * The recalculator uses these to order potential spill anchors
   * before readers of coordinates their spills may cover.
   */
  readCoords(rec: CellRecord): {
    cells: { sheet: string; row: number; col: number }[];
    rects: { sheet: string; endRow: number; endCol: number }[];
  } {
    this.ensureIndex();
    const cells: { sheet: string; row: number; col: number }[] = [];
    const rects: { sheet: string; endRow: number; endCol: number }[] = [];
    const p = this.expandedPrecedents.get(rec);
    if (!p) return { cells, rects };
    for (const cell of p.cells) {
      cells.push({
        sheet: this.canonicalSheet(cell.sheet ?? rec.sheet),
        row: cell.coord.row,
        col: cell.coord.col,
      });
    }
    for (const s of p.spillRefs) {
      cells.push({
        sheet: this.canonicalSheet(s.sheet ?? rec.sheet),
        row: s.coord.row,
        col: s.coord.col,
      });
    }
    const addRect = (sheet: string, range: RangeCoord): void => {
      rects.push({
        sheet: this.canonicalSheet(sheet),
        endRow: Math.max(range.startRow, range.endRow),
        endCol: Math.max(range.startCol, range.endCol),
      });
    };
    for (const range of p.ranges) addRect(range.sheet ?? rec.sheet, range);
    for (const r3 of p.ranges3d) {
      const span = this.store.sheetSpan(r3.sheetFrom, r3.sheetTo);
      if (span) for (const sheet of span) addRect(sheet, r3.range);
    }
    for (const tableName of p.tables) {
      const t = this.tables.resolve(tableName, rec.sheet, rec.row, rec.col);
      if (!t) continue;
      rects.push({ sheet: t.sheet, endRow: t.endRow, endCol: t.endCol });
    }
    return { cells, rects };
  }
}
