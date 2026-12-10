/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Cell storage: the record type for every stored cell and the store
 * that owns sheets of records. The store holds data only; formula
 * evaluation, dependency tracking, and spilling live in the
 * recalculation, graph, and spill modules that operate over it.
 */
import { cellKey } from "@/parser/address";
import type { Node, Precedents } from "@/parser/ast";
import type { LambdaValue } from "@/engine/environment";
import { EMPTY, type CellValue } from "@/engine/types";

export interface SpillState {
  readonly rows: number;
  readonly cols: number;
  /** Materialized values (empty elements become 0), row-major. */
  readonly values: readonly CellValue[];
}

/** One stored cell: literal or formula, cached value, recalc state. */
export interface CellRecord {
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
  /** Lambda held by this cell, when its result is a lambda. */
  cachedLambda: LambdaValue | undefined;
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
 * Static precedents merged with the dynamic precedents from the
 * latest evaluation (INDIRECT/OFFSET targets).
 */
export function effectivePrecedents(rec: CellRecord): Precedents | undefined {
  if (!rec.dynamicPrecedents) return rec.precedents;
  if (!rec.precedents) return rec.dynamicPrecedents;
  return mergePrecedents([rec.precedents, rec.dynamicPrecedents]);
}

/** Union of precedent sets; undefined when the union is empty. */
export function mergePrecedents(list: readonly Precedents[]): Precedents | undefined {
  const cells: Precedents["cells"][number][] = [];
  const ranges: Precedents["ranges"][number][] = [];
  const ranges3d: Precedents["ranges3d"][number][] = [];
  const spillRefs: Precedents["spillRefs"][number][] = [];
  const names: string[] = [];
  const tables: (string | undefined)[] = [];
  const structured: Precedents["structured"][number][] = [];
  for (const p of list) {
    cells.push(...p.cells);
    ranges.push(...p.ranges);
    ranges3d.push(...p.ranges3d);
    spillRefs.push(...p.spillRefs);
    names.push(...p.names);
    tables.push(...p.tables);
    structured.push(...p.structured);
  }
  if (
    cells.length === 0 &&
    ranges.length === 0 &&
    ranges3d.length === 0 &&
    spillRefs.length === 0 &&
    names.length === 0 &&
    tables.length === 0 &&
    structured.length === 0
  ) {
    return undefined;
  }
  return { cells, ranges, ranges3d, spillRefs, names, tables, structured };
}

/** Sheets of cell records, in sheet order. */
export class CellStore {
  private readonly sheets = new Map<string, Map<string, CellRecord>>();
  private readonly order: string[] = [];

  /** Create a sheet when absent; returns true when it was created. */
  ensureSheet(name: string): boolean {
    if (this.sheets.has(name)) return false;
    this.sheets.set(name, new Map());
    this.order.push(name);
    return true;
  }

  hasSheet(name: string): boolean {
    return this.sheets.has(name);
  }

  sheetNames(): string[] {
    return [...this.order];
  }

  /** Canonical sheet name for a case-insensitive match, when one exists. */
  resolveSheetName(sheet: string): string | undefined {
    if (this.sheets.has(sheet)) return sheet;
    const lower = sheet.toLowerCase();
    for (const name of this.order) {
      if (name.toLowerCase() === lower) return name;
    }
    return undefined;
  }

  /** Sheets between two endpoints (inclusive, either order). */
  sheetSpan(sheetFrom: string, sheetTo: string): string[] | undefined {
    const from = this.resolveSheetName(sheetFrom);
    const to = this.resolveSheetName(sheetTo);
    if (from === undefined || to === undefined) return undefined;
    const i = this.order.indexOf(from);
    const j = this.order.indexOf(to);
    return this.order.slice(Math.min(i, j), Math.max(i, j) + 1);
  }

  /** The record map of a sheet, when the sheet exists. */
  sheetMap(sheet: string): Map<string, CellRecord> | undefined {
    return this.sheets.get(sheet);
  }

  /** The record at a coordinate, when one is stored. */
  get(sheet: string, r: number, c: number): CellRecord | undefined {
    return this.sheets.get(sheet)?.get(cellKey(sheet, r, c));
  }

  /** The record at a coordinate, creating an empty one when absent. */
  record(sheet: string, r: number, c: number): CellRecord {
    this.ensureSheet(sheet);
    const sheetMap = this.sheets.get(sheet);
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
        cachedLambda: undefined,
        spillAttempt: undefined,
        spillCycle: false,
        spillOwner: undefined,
        numberFormat: undefined,
      };
      sheetMap?.set(key, rec);
    }
    return rec;
  }

  /** Every stored record, sheet by sheet. */
  *allRecords(): IterableIterator<CellRecord> {
    for (const sheetMap of this.sheets.values()) {
      yield* sheetMap.values();
    }
  }

  /** Every stored record of one sheet. */
  recordsOf(sheet: string): IterableIterator<CellRecord> {
    return (this.sheets.get(sheet)?.values() ?? []) as IterableIterator<CellRecord>;
  }
}
