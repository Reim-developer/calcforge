/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Workbook-scope defined names.
 *
 * A defined name stores an evaluated value (scalar, array, or
 * lambda). Defining or redefining a name dirties every formula
 * that references it, invalidates the dependency index (a named
 * lambda's body precedents may have changed), and re-runs the
 * volatile policy. The dependency graph reads lambda precedents
 * and volatility through {@link DefinedNames.lambdaInfo}.
 */
import { collectPrecedents } from "@/parser/ast";
import { parseFormula } from "@/parser/parser";
import { effectivePrecedents, type CellStore } from "@/engine/cell-store";
import type { DependencyGraph, NamedLambdaInfo } from "@/engine/dependency-graph";
import type { Evaluator } from "@/engine/evaluator";
import { toCellValue, type CellInput, type EvalValue } from "@/engine/types";

export class DefinedNames {
  private readonly values = new Map<string, EvalValue>();
  private graph: DependencyGraph | undefined;

  constructor(
    private readonly store: CellStore,
    private readonly evaluator: Evaluator,
    private readonly now: () => Date,
    private readonly random: () => number,
  ) {}

  /** Wire the dependency graph (constructed after this store). */
  attachGraph(graph: DependencyGraph): void {
    this.graph = graph;
  }

  /** Define or redefine a name holding a value. */
  define(name: string, value: CellInput | EvalValue): void {
    this.storeValue(
      name,
      typeof value === "object" && value !== null && "kind" in value ? value : toCellValue(value),
    );
  }

  /**
   * Define a name holding a lambda, from LAMBDA formula text (with
   * or without a leading "="), for example
   * `defineLambda("FACTORIAL", "LAMBDA(n,IF(n<=1,1,n*FACTORIAL(n-1)))")`.
   * The lambda may call itself by name (recursion). Formulas then
   * invoke it as `FACTORIAL(5)`.
   *
   * @throws Error when the formula does not evaluate to a lambda.
   */
  defineLambda(name: string, formula: string): void {
    const body = formula.startsWith("=") ? formula.slice(1) : formula;
    const sheet = this.store.sheetNames()[0] ?? "Sheet1";
    let ast;
    try {
      ast = parseFormula(body);
    } catch {
      throw new Error(`defineLambda: unparseable formula for ${name}`);
    }
    const ctx = this.evaluator.makeContext(sheet, 1, 1, this.now, this.random);
    const value = this.evaluator.evaluate(ast, ctx);
    if (value.kind !== "lambda") {
      throw new Error(`defineLambda: formula for ${name} does not evaluate to a lambda`);
    }
    this.storeValue(name, { ...value, source: body });
  }

  /** The value stored under a name (sheet-qualified forms resolve too). */
  resolve(name: string): EvalValue | undefined {
    const direct = this.values.get(name.toUpperCase());
    if (direct !== undefined) return direct;
    const bang = name.indexOf("!");
    if (bang > 0) {
      return this.values.get(name.slice(bang + 1).toUpperCase());
    }
    return undefined;
  }

  /** Graph provider: a defined name's lambda precedents and volatility. */
  lambdaInfo(name: string): NamedLambdaInfo | undefined {
    const value = this.values.get(name.toUpperCase());
    if (value?.kind !== "lambda") return undefined;
    return {
      precedents: collectPrecedents(
        value.body,
        { row: value.originRow as never, col: value.originCol as never },
        new Set(value.params.map((p) => p.name.toUpperCase())),
      ),
      volatileBody: value.volatileBody,
    };
  }

  /** All defined names, for the workbook snapshot. */
  entries(): readonly { readonly name: string; readonly value: EvalValue }[] {
    return [...this.values].map(([name, value]) => ({ name, value }));
  }

  private storeValue(name: string, value: EvalValue): void {
    this.values.set(name.toUpperCase(), value);
    const graph = this.graph;
    if (!graph) return;
    if (value.kind === "lambda" && value.volatileBody) graph.noteVolatile();
    // Formulas referencing the name (statically or through INDIRECT)
    // re-evaluate against the new value.
    const upper = name.toUpperCase();
    for (const rec of this.store.allRecords()) {
      const p = effectivePrecedents(rec);
      if (p?.names.some((n) => n.toUpperCase() === upper)) {
        graph.markDirty(rec);
        graph.markDependentsDirty(rec.sheet, rec.row, rec.col);
      }
    }
    graph.invalidateIndex();
    graph.dirtyVolatileAffected();
  }
}
