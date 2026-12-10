/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 029: MAP arity and precedents through LET.
 *
 * MAP requires the lambda to accept exactly one argument per
 * array (mismatch is #VALUE!). Precedents flow through LET
 * bindings: editing a cell a binding reads dirties the formula;
 * editing an unrelated cell does not. A counting custom function
 * makes re-evaluation observable; volatile recalculation is
 * disabled so only dependency-driven dirtying is exercised.
 */
import { describe, expect, it } from "vitest";
import { defaultRegistry, defineFunction, num, Workbook } from "calcforge";

describe("regression 029: MAP arity and LET precedents", () => {
  it("MAP arity mismatch is #VALUE!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setCell("A2", 2);
    s.setFormula("B1", "MAP(A1:A2,LAMBDA(x,y,x+y))");
    expect(s.getValue("B1")).toEqual({ kind: "error", code: "#VALUE!" });
    s.setFormula("B2", "MAP(A1:A2,A1:A2,LAMBDA(x,x))");
    expect(s.getValue("B2")).toEqual({ kind: "error", code: "#VALUE!" });
    s.setFormula("B3", "MAP(A1:A2,5)");
    expect(s.getValue("B3")).toEqual({ kind: "error", code: "#VALUE!" });
  });

  it("editing a LET-captured cell dirties; unrelated edits do not", () => {
    let ticks = 0;
    const registry = defaultRegistry().register(
      defineFunction({
        name: "TICK",
        args: ["number"] as const,
        impl: (_ctx, x) => {
          ticks += 1;
          return num(x);
        },
      }),
    );
    const wb = new Workbook({ functions: registry, volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 3);
    s.setCell("B1", 99);
    s.setFormula("C1", "TICK(LET(v,A1*2,v+1))");
    expect(s.getNumber("C1")).toBe(7);
    expect(ticks).toBe(1);
    s.setCell("B1", 100);
    expect(s.getNumber("C1")).toBe(7);
    expect(ticks).toBe(1);
    s.setCell("A1", 10);
    expect(s.getNumber("C1")).toBe(21);
    expect(ticks).toBe(2);
  });

  it("precedents flow through named-lambda bodies", () => {
    let ticks = 0;
    const registry = defaultRegistry().register(
      defineFunction({
        name: "TICK",
        args: ["number"] as const,
        impl: (_ctx, x) => {
          ticks += 1;
          return num(x);
        },
      }),
    );
    const wb = new Workbook({ functions: registry, volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 10);
    s.setCell("B1", 99);
    wb.defineLambda("ADDA", "LAMBDA(x,x+A1)");
    s.setFormula("C1", "TICK(ADDA(1))");
    expect(s.getNumber("C1")).toBe(11);
    expect(ticks).toBe(1);
    s.setCell("B1", 100);
    expect(s.getNumber("C1")).toBe(11);
    expect(ticks).toBe(1);
    s.setCell("A1", 20);
    expect(s.getNumber("C1")).toBe(21);
    expect(ticks).toBe(2);
  });
});
