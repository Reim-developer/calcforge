/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 019: intersection and union reference operators.
 *
 * The space operator intersects two references (#NULL! when the
 * overlap is empty); commas inside parentheses union reference
 * areas. Both were previously parse errors.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function grid(): Workbook {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");
  s.setCell("A1", 1);
  s.setCell("A2", 2);
  s.setCell("A3", 3);
  s.setCell("B1", 4);
  s.setCell("B2", 5);
  s.setCell("B3", 6);
  return wb;
}

describe("regression 019: reference operators", () => {
  it("intersection evaluates to the overlap", () => {
    const wb = grid();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "SUM(A1:B3 B2:B3)");
    s.setFormula("D2", "SUM(A1:A3 A3:B3)");
    s.setFormula("D3", "A1:B3 B2:B3");
    expect(s.getNumber("D1")).toBe(11);
    expect(s.getNumber("D2")).toBe(3);
    expect(s.getNumber("D3")).toBe(5);
    expect(s.getNumber("D4")).toBe(6);
  });

  it("empty intersection is #NULL!", () => {
    const wb = grid();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "A1:A2 B1:B2");
    s.setFormula("D2", "SUM(A1:B1 A3:B3)");
    expect(s.getValue("D1")).toEqual({ kind: "error", code: "#NULL!" });
    expect(s.getValue("D2")).toEqual({ kind: "error", code: "#NULL!" });
  });

  it("union feeds aggregates and spills; scalar use is #VALUE!", () => {
    const wb = grid();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "SUM((A1:A3,B1:B3))");
    s.setFormula("D2", "COUNT((A1:A3,B1:B3))");
    s.setFormula("D3", "(A1:A3,B1:B3)+1");
    s.setFormula("E1", "(A1:A3,B1:B3)");
    expect(s.getNumber("D1")).toBe(21);
    expect(s.getNumber("D2")).toBe(6);
    expect(s.getValue("D3")).toEqual({ kind: "error", code: "#VALUE!" });
    expect(s.getNumber("E1")).toBe(1);
    expect(s.getNumber("E4")).toBe(4);
    expect(s.getNumber("E6")).toBe(6);
  });

  it("INDEX selects a union area with area_num", () => {
    const wb = grid();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "INDEX((A1:A3,B1:B3),2,1,2)");
    s.setFormula("D2", "INDEX((A1:A3,B1:B3),2,1)");
    s.setFormula("D3", "INDEX((A1:A3,B1:B3),1,1,3)");
    expect(s.getNumber("D1")).toBe(5);
    expect(s.getValue("D2")).toEqual({ kind: "error", code: "#VALUE!" });
    expect(s.getValue("D3")).toEqual({ kind: "error", code: "#REF!" });
  });

  it("intersection distributes over union operands", () => {
    const wb = grid();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "SUM((A1:A3,B1:B3) A2:B2)");
    expect(s.getNumber("D1")).toBe(7);
  });

  it("operator precedents dirty dependents", () => {
    const wb = grid();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "SUM(A1:B3 B2:B3)");
    expect(s.getNumber("D1")).toBe(11);
    s.setCell("B3", 60);
    expect(s.getNumber("D1")).toBe(65);
  });
});
