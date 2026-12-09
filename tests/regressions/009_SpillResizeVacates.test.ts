/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 009: spill resize vacates cells. When a spill result
 * shrinks, previously covered cells return to empty; when it grows,
 * newly covered cells take the spilled values. Dependents of vacated
 * cells observe the empty value.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 009: spill resize vacates cells", () => {
  it("shrinking a FILTER result clears the vacated cell", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 5);
    s.setCell("A2", 6);
    s.setCell("A3", 7);
    s.setFormula("B1", "FILTER(A1:A3,A1:A3>4)");
    s.setFormula("C3", "B3+100");
    expect(wb.getValue("Sheet1", "B3")).toEqual({ kind: "number", value: 7 });
    expect(wb.getValue("Sheet1", "C3")).toEqual({ kind: "number", value: 107 });
    s.setCell("A3", 1);
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "number", value: 6 });
    expect(wb.getValue("Sheet1", "B3")).toEqual({ kind: "empty" });
    expect(wb.getValue("Sheet1", "C3")).toEqual({ kind: "number", value: 100 });
    s.setCell("A3", 9);
    expect(wb.getValue("Sheet1", "B3")).toEqual({ kind: "number", value: 9 });
    expect(wb.getValue("Sheet1", "C3")).toEqual({ kind: "number", value: 109 });
  });

  it("a spill that becomes scalar releases its whole range", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 2);
    s.setFormula("B1", "SEQUENCE(A1)");
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "number", value: 2 });
    s.setCell("A1", 1);
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 1 });
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "empty" });
  });

  it("replacing a spilling formula with a literal clears the range", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "number", value: 3 });
    s.setCell("A1", 42);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 42 });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "empty" });
    expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "empty" });
  });
});
