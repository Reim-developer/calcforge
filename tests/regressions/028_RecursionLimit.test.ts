/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 028: lambda recursion depth limit.
 *
 * Unbounded recursion must return an error value (#CALC!), never
 * overflow the host stack. The limit is 256 nested invocations:
 * measured on the reference host, 300 nested invocations evaluate
 * cleanly and 384 overflow, so 256 keeps margin for deeper
 * expression shapes and smaller host stacks.
 */
import { describe, expect, it } from "vitest";
import { MAX_LAMBDA_DEPTH, Workbook } from "calcforge";

describe("regression 028: recursion depth limit", () => {
  it("the exported limit is 256", () => {
    expect(MAX_LAMBDA_DEPTH).toBe(256);
  });

  it("deep recursion returns #CALC! instead of crashing", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineLambda("CD", "LAMBDA(n,IF(n<=0,0,CD(n-1)+1))");
    s.setFormula("A1", "CD(100000)");
    expect(s.getValue("A1")).toEqual({ kind: "error", code: "#CALC!" });
    // The workbook stays usable after the limit error.
    s.setFormula("A2", "CD(200)");
    expect(s.getNumber("A2")).toBe(200);
    s.setFormula("A3", "1+1");
    expect(s.getNumber("A3")).toBe(2);
  });

  it("recursion at the limit boundary still computes", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineLambda("CD", "LAMBDA(n,IF(n<=0,0,CD(n-1)+1))");
    s.setFormula("A1", "CD(255)");
    expect(s.getNumber("A1")).toBe(255);
    s.setFormula("A2", "CD(256)");
    expect(s.getValue("A2")).toEqual({ kind: "error", code: "#CALC!" });
  });

  it("LET-bound lambdas recurse by name", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "LET(f,LAMBDA(n,IF(n<=1,1,n*f(n-1))),f(6))");
    expect(s.getNumber("A1")).toBe(720);
  });

  it("mutual recursion through defined names is bounded too", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineLambda("ISEVEN2", "LAMBDA(n,IF(n=0,TRUE,ISODD2(n-1)))");
    wb.defineLambda("ISODD2", "LAMBDA(n,IF(n=0,FALSE,ISEVEN2(n-1)))");
    s.setFormula("A1", "ISEVEN2(10)");
    expect(s.getBoolean("A1")).toBe(true);
    s.setFormula("A2", "ISEVEN2(100000)");
    expect(s.getValue("A2")).toEqual({ kind: "error", code: "#CALC!" });
  });
});
