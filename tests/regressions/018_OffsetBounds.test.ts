/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 018: OFFSET bounds and range results.
 *
 * OFFSET previously scalarized its result (so SUM(OFFSET(...))
 * summed one cell), was not volatile, and did not check the far
 * sheet bounds. Out-of-bounds results are #REF!; in-bounds range
 * results feed aggregates and spill.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 018: OFFSET bounds", () => {
  it("range results feed aggregates and spill", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setCell("A2", 2);
    s.setCell("A3", 3);
    s.setCell("B1", 10);
    s.setFormula("D1", "SUM(OFFSET(A1,0,0,3))");
    s.setFormula("D2", "SUM(OFFSET(A1,1,0,2,2))");
    s.setFormula("E1", "OFFSET(A1,0,0,3,1)");
    expect(s.getNumber("D1")).toBe(6);
    expect(s.getNumber("D2")).toBe(5);
    expect(s.getNumber("E1")).toBe(1);
    expect(s.getNumber("E2")).toBe(2);
    expect(s.getNumber("E3")).toBe(3);
  });

  it("out-of-bounds results are #REF!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    const cases = [
      "OFFSET(A1,-1,0)",
      "OFFSET(A1,0,-1)",
      "OFFSET(A1,0,0,0)",
      "OFFSET(A1,0,0,1,0)",
      "OFFSET(XFD1,0,1)",
      "OFFSET(A1048576,1,0)",
      "OFFSET(A1048575,0,0,3)",
      "OFFSET(A1,0,0,-2)",
    ];
    cases.forEach((formula, i) => {
      s.setFormula(`D${i + 1}`, formula);
      expect(s.getValue(`D${i + 1}`)).toEqual({ kind: "error", code: "#REF!" });
    });
  });

  it("OFFSET follows edits to its target range", () => {
    const wb = new Workbook({ volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setCell("A2", 2);
    s.setCell("C1", 1);
    s.setFormula("D1", "SUM(OFFSET(A1,C1,0,1))");
    expect(s.getNumber("D1")).toBe(2);
    s.setCell("C1", 0);
    expect(s.getNumber("D1")).toBe(1);
    s.setCell("A1", 7);
    expect(s.getNumber("D1")).toBe(7);
  });
});
