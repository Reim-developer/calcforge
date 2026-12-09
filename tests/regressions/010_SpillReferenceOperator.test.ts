/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 010: the spill-range operator (A1#) refers to the whole
 * spill range of the formula at A1, in functions, arithmetic, and
 * after the spill resizes. A spill reference to a cell that does not
 * spill is #REF!; to a blocked spill, #SPILL!.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 010: spill-range operator", () => {
  it("SUM over a spill reference tracks the spill", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    s.setFormula("B1", "SUM(A1#)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 6 });
    s.setFormula("A1", "SEQUENCE(4)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 10 });
  });

  it("spill references work in arithmetic and INDEX", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    s.setFormula("B1", "A1#*10");
    expect(wb.getValue("Sheet1", "B3")).toEqual({ kind: "number", value: 30 });
    s.setFormula("C1", "INDEX(A1#,2)");
    expect(wb.getValue("Sheet1", "C1")).toEqual({ kind: "number", value: 2 });
    s.setFormula("C2", "ROWS(A1#)");
    expect(wb.getValue("Sheet1", "C2")).toEqual({ kind: "number", value: 3 });
  });

  it("spill reference to a scalar cell is #REF!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 5);
    s.setFormula("B1", "SUM(A1#)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "error", code: "#REF!" });
    s.setFormula("A1", "1+1");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "error", code: "#REF!" });
  });

  it("spill reference to a blocked spill is #SPILL!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A2", "block");
    s.setFormula("A1", "SEQUENCE(3)");
    s.setFormula("B1", "SUM(A1#)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "error", code: "#SPILL!" });
  });
});
