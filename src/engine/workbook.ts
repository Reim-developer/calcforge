/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Workbook: sheets of cells, formula parsing, dependency graph with
 * incremental recalculation, and cycle detection.
 *
 * Recalculation model: evaluating a formula cell recursively evaluates
 * its precedents first (depth-first). A cell currently on the evaluation
 * stack that is reached again forms a cycle; every cell in the cycle
 * receives #CYCLE!. Changing a cell marks its transitive dependents
 * dirty (including formulas whose ranges contain the changed cell);
 * dirty cells re-evaluate lazily on next read, or eagerly via
 * recalculate().
 */
import {
  cellKey,
  coordOf,
  coordToA1,
  normalizeRange,
  rangeContains,
  type CellAddress,
  type CellCoord,
  type RangeCoord,
} from "../parser/address.js";
import { collectPrecedents, type Node, type Precedents } from "../parser/ast.js";
import { scalarize } from "./coercion.js";
import { Evaluator, type WorkbookReader } from "./evaluator.js";
import { datetimeFunctions } from "../functions/datetime.js";
import { infoFunctions } from "../functions/info.js";
import { logicalFunctions } from "../functions/logical.js";
import { lookupFunctions } from "../functions/lookup.js";
import { mathFunctions } from "../functions/math.js";
import { FunctionRegistry } from "../functions/registry.js";
import { statisticalFunctions } from "../functions/statistical.js";
import { textFunctions } from "../functions/text.js";
import { parseFormula } from "../parser/parser.js";
import {
  CYCLE_ERR,
  EMPTY,
  err,
  NAME_ERR,
  toCellValue,
  type CellInput,
  type CellValue,
  type EvalValue,
} from "./types.js";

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
  /** Lazily built dependents index; invalidated when formulas change. */
  private dependentsIndex: Map<string, CellRecord[]> | undefined;
  private rangeDependents: CellRecord[] = [];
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
      };
      sheetMap?.set(key, rec);
    }
    return rec;
  }

  setCell(sheet: string, address: CellAddress | string, value: CellInput): void {
    const coord = coordOf(address);
    const rec = this.record(sheet, coord.row, coord.col);
    rec.formula = undefined;
    rec.ast = undefined;
    rec.precedents = undefined;
    rec.volatile = false;
    rec.parseError = false;
    rec.literal = toCellValue(value);
    rec.cached = rec.literal;
    rec.dirty = false;
    this.markDependentsDirty(sheet, coord.row, coord.col);
  }

  setFormula(sheet: string, address: CellAddress | string, formula: string): void {
    const coord = coordOf(address);
    const rec = this.record(sheet, coord.row, coord.col);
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
    this.dependentsIndex = undefined;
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
    const rec = this.sheets.get(sheet)?.get(cellKey(sheet, r, c));
    if (!rec) return EMPTY;
    if (rec.ast === undefined) {
      return rec.parseError ? err("#NAME?") : rec.literal;
    }
    if (!rec.dirty && !rec.volatile) return rec.cached;
    return this.evaluateRecord(rec);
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
    try {
      const ctx = this.evaluator.makeContext(
        rec.sheet,
        rec.row,
        rec.col,
        this.nowFn,
        this.randomFn,
      );
      const result = this.evaluator.evaluate(rec.ast, ctx);
      let value = scalarize(result, rec.row, rec.col);
      if (this.cycleMembers.has(key)) {
        value = CYCLE_ERR;
        this.cycleMembers.delete(key);
      }
      rec.cached = value;
      rec.dirty = false;
      return value;
    } finally {
      this.evaluating.delete(key);
    }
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
    for (const sheetMap of this.sheets.values()) {
      for (const rec of sheetMap.values()) {
        if (!rec.precedents) continue;
        for (const cell of rec.precedents.cells) {
          const key = cellKey(cell.sheet ?? rec.sheet, cell.coord.row, cell.coord.col);
          const list = this.dependentsIndex.get(key) ?? [];
          list.push(rec);
          this.dependentsIndex.set(key, list);
        }
        if (rec.precedents.ranges.length > 0) this.rangeDependents.push(rec);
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
    }
    return out;
  }

  private markDependentsDirty(sheet: string, r: number, c: number): void {
    const queue: { sheet: string; row: number; col: number }[] = [{ sheet, row: r, col: c }];
    const seen = new Set<string>([cellKey(sheet, r, c)]);
    while (queue.length > 0) {
      const current = queue.shift();
      if (!current) break;
      for (const dep of this.dependentsOf(current.sheet, current.row, current.col)) {
        const key = cellKey(dep.sheet, dep.row, dep.col);
        if (seen.has(key)) continue;
        seen.add(key);
        dep.dirty = true;
        queue.push({ sheet: dep.sheet, row: dep.row, col: dep.col });
      }
    }
  }

  /** Evaluate every formula cell (dirty or volatile). */
  recalculate(): void {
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
    .registerAll(infoFunctions);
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
