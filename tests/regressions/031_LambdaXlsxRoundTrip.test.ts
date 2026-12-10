/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 031: lambda XLSX round-trip.
 *
 * LET/LAMBDA formulas and LAMBDA defined names must survive
 * workbookToXlsx -> workbookFromXlsx with the same values: the
 * writer stores the family with the _xlfn. prefix, the reader
 * imports lambda defined names as callable lambdas, and a
 * lambda cell remains invocable after reload.
 */
import { describe, expect, it } from "vitest";
import { Workbook, workbookFromXlsx, workbookToXlsx } from "calcforge";

describe("regression 031: lambda XLSX round-trip", () => {
  it("LET, named recursion, MAP, and lambda cells round-trip", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineLambda("FACTORIAL", "LAMBDA(n,IF(n<=1,1,n*FACTORIAL(n-1)))");
    s.setCell("A1", 3);
    s.setCell("A2", 1);
    s.setCell("A3", 2);
    s.setFormula("B1", "LET(x,A1*2,x+1)");
    s.setFormula("B2", "FACTORIAL(6)");
    s.setFormula("B3", "SUM(MAP(A1:A3,LAMBDA(x,x*x)))");
    s.setFormula("B4", "LAMBDA(x,x+10)");
    s.setFormula("B5", "B4(5)");
    s.setFormula("B6", "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(7)");

    const reloaded = workbookFromXlsx(workbookToXlsx(wb));
    const r = reloaded.sheet("Sheet1");
    expect(r.getNumber("B1")).toBe(7);
    expect(r.getNumber("B2")).toBe(720);
    expect(r.getNumber("B3")).toBe(14);
    expect(r.getValue("B4")).toEqual({ kind: "error", code: "#CALC!" });
    expect(r.getNumber("B5")).toBe(15);
    expect(r.getNumber("B6")).toBe(7);

    // The imported named lambda stays callable for new formulas.
    r.setFormula("C1", "FACTORIAL(5)");
    expect(r.getNumber("C1")).toBe(120);
  });

  it("a second write of the reloaded workbook is byte-identical", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineLambda("DBL", "LAMBDA(x,x*2)");
    s.setFormula("A1", "DBL(21)");
    const first = workbookToXlsx(wb);
    const second = workbookToXlsx(workbookFromXlsx(first));
    expect(Buffer.from(second).equals(Buffer.from(first))).toBe(true);
  });
});
