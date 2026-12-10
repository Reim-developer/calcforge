/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 026: lambda closure capture.
 *
 * A LAMBDA captures the lexical environment in force where it is
 * created. Two lambdas created under different bindings of the
 * same name must keep distinct captures; a single shared or
 * by-reference environment would make both read the last binding.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 026: closure capture", () => {
  it("two lambdas capture distinct environments", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula(
      "A1",
      "LET(mk,LAMBDA(n,LAMBDA(x,x+n)),LET(f,mk(1),LET(g,mk(2),f(10)*100+g(10))))",
    );
    // f captures n=1 -> 11; g captures n=2 -> 12; 11*100+12 = 1112.
    expect(s.getNumber("A1")).toBe(1112);
  });

  it("capture survives rebinding the captured name", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "LET(a,5,LET(f,LAMBDA(x,x+a),LET(a,100,f(1))))");
    expect(s.getNumber("A1")).toBe(6);
  });

  it("nested lambdas capture outer parameters", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "LET(add,LAMBDA(a,LAMBDA(b,a+b)),add(30)(12))");
    expect(s.getNumber("A1")).toBe(42);
  });

  it("a lambda cell keeps its captured environment", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("B1", 7);
    s.setFormula("A1", "LET(k,B1,LAMBDA(x,x+k))");
    s.setFormula("A2", "A1(1)");
    expect(s.getNumber("A2")).toBe(8);
    // The capture is a value snapshot: editing B1 re-evaluates A1
    // (B1 is a precedent of the LET binding), producing a fresh
    // closure over the new value.
    s.setCell("B1", 70);
    expect(s.getNumber("A2")).toBe(71);
  });
});
