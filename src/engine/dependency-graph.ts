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
import { tableBodyContains, tableContains, totalsRowOf, type TableModel } from "@/engine/tables";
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
  /** Whether a cell lies inside an anchor's attempted spill rectangle. */
  inAttemptRect(owner: CellRecord, r: number, c: number): boolean;
  /** Visit every cell of a spill rectangle except the anchor itself. */
  forEachRectCell(
    rec: CellRecord,
    rect: { rows: number; cols: number },
    fn: (r: number, c: number) => void,
  ): void;
}

export class DependencyGraph {
  /** Lazily built dependents index; invalidated when formulas change. */
  private dependentsIndex: Map<string, CellRecord[]> | undefined;
  private rangeDependents: CellRecord[] = [];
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
    this.dependentsIndex = new Map();
    this.rangeDependents = [];
    this.expandedPrecedents = new Map();
    this.namedLambdaVolatile = new Map();
    const records = [...this.store.allRecords()];
    this.spills.rebuildWatch(records);
    for (const rec of records) {
      const p = this.expandPrecedents(rec);
      this.expandedPrecedents.set(rec, p);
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
      this.store.get(sheet, r, c);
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
    for (const rec of this.rangeDependents) {
      const p = this.expandedPrecedents.get(rec);
      if (!p) continue;
      if (rec.sheet === sheet && rec.row === r && rec.col === c) continue;
      for (const range of p.ranges) {
        const normalized = normalizeRange({ ...range, sheet: range.sheet ?? rec.sheet });
        if (rangeContains(normalized, sheet, r, c)) {
          out.push(rec);
          break;
        }
      }
      // A structured reference depends on its table's whole
      // rectangle (headers and totals included: renames and totals
      // changes re-resolve the reference).
      for (const tableName of p.tables) {
        const t = this.tables.resolve(tableName, rec.sheet, rec.row, rec.col);
        if (t?.sheet === sheet && tableContains(t, r, c)) {
          out.push(rec);
          break;
        }
      }
      // A 3D reference depends on the rectangle on every sheet of
      // its span; the span is resolved against current sheet order.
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
    const seen = new Set<string>([cellKey(sheet, r, c)]);
    if (excludeKey) seen.add(excludeKey);
    while (queue.length > 0) {
      const current = queue.shift();
      if (!current) break;
      for (const dep of this.dependentsOf(current.sheet, current.row, current.col)) {
        const key = cellKey(dep.sheet, dep.row, dep.col);
        if (seen.has(key)) continue;
        seen.add(key);
        this.markDirty(dep);
        queue.push({ sheet: dep.sheet, row: dep.row, col: dep.col });
        // Dependents of spilled cells depend on the anchor
        // transitively: enqueue the anchor's rectangle so they are
        // dirtied too.
        const rect = dep.spill ?? dep.spillAttempt;
        if (rect) {
          this.spills.forEachRectCell(dep, rect, (rr, cc) => {
            const cellK = cellKey(dep.sheet, rr, cc);
            if (seen.has(cellK)) return;
            seen.add(cellK);
            queue.push({ sheet: dep.sheet, row: rr, col: cc });
          });
        }
      }
    }
  }

  /** Whether any formula cell is currently dirty. */
  anyDirtyAnchor(): boolean {
    for (const rec of this.store.allRecords()) {
      if (rec.ast !== undefined && rec.dirty) return true;
    }
    return false;
  }
}
