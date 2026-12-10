/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 030: ISOMITTED.
 *
 * ISOMITTED reports whether an optional LAMBDA parameter was
 * omitted by the caller: TRUE when omitted, FALSE when a value
 * was passed. It is #VALUE! for anything that is not a LAMBDA
 * parameter of the enclosing invocation. An omitted parameter
 * read as a value behaves as an empty cell.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 030: ISOMITTED", () => {
  it("true when omitted, false when given", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "LAMBDA(x,[y],ISOMITTED(y))(5)");
    expect(s.getBoolean("A1")).toBe(true);
    s.setFormula("A2", "LAMBDA(x,[y],ISOMITTED(y))(5,3)");
    expect(s.getBoolean("A2")).toBe(false);
    s.setFormula("A3", "LAMBDA(x,[y],ISOMITTED(x))(5)");
    expect(s.getBoolean("A3")).toBe(false);
  });

  it("an omitted parameter reads as empty in arithmetic", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "LAMBDA(x,[y],y+1)(5)");
    expect(s.getNumber("A1")).toBe(1);
    s.setFormula("A2", "LAMBDA(x,[y],IF(ISOMITTED(y),100,y))(5)");
    expect(s.getNumber("A2")).toBe(100);
  });

  it("non-parameters are #VALUE!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "ISOMITTED(5)");
    expect(s.getValue("A1")).toEqual({ kind: "error", code: "#VALUE!" });
    s.setFormula("A2", "LET(y,3,ISOMITTED(y))");
    expect(s.getValue("A2")).toEqual({ kind: "error", code: "#VALUE!" });
    s.setFormula("A3", "ISOMITTED(NOSUCH)");
    expect(s.getValue("A3")).toEqual({ kind: "error", code: "#VALUE!" });
  });

  it("omission is per-invocation, not per-definition", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineLambda("F", "LAMBDA(x,[y],IF(ISOMITTED(y),x*10,x+y))");
    s.setFormula("A1", "F(2)");
    s.setFormula("A2", "F(2,3)");
    expect(s.getNumber("A1")).toBe(20);
    expect(s.getNumber("A2")).toBe(5);
  });
});
