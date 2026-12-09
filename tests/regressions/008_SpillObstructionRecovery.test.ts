/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 008: spill obstruction and recovery. A non-empty cell in
 * a spill range blocks the spill with #SPILL! (no partial spill);
 * clearing the obstruction restores the spill and its dependents.
 * Writing a formula into a spilled cell obstructs the same way.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function num(wb: Workbook, address: string): number | string {
  const v = wb.getValue("Sheet1", address);
  return v.kind === "number" ? v.value : v.kind === "error" ? v.code : v.kind;
}

describe("regression 008: spill obstruction and recovery", () => {
  it("a literal in the spill range blocks with #SPILL!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    expect(num(wb, "A2")).toBe(2);
    s.setCell("A2", 99);
    expect(num(wb, "A1")).toBe("#SPILL!");
    expect(num(wb, "A2")).toBe(99);
    expect(num(wb, "A3")).toBe("empty");
    s.setCell("A2", null);
    expect(num(wb, "A1")).toBe(1);
    expect(num(wb, "A2")).toBe(2);
    expect(num(wb, "A3")).toBe(3);
  });

  it("a formula in the spill range blocks with #SPILL!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    s.setFormula("A3", "1+1");
    expect(num(wb, "A1")).toBe("#SPILL!");
    expect(num(wb, "A3")).toBe(2);
    s.setCell("A3", null);
    expect(num(wb, "A3")).toBe(3);
  });

  it("dependents of the spill see #SPILL! while blocked", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    s.setFormula("B1", "SUM(A1#)");
    expect(num(wb, "B1")).toBe(6);
    s.setCell("A2", 0);
    expect(num(wb, "B1")).toBe("#SPILL!");
    s.setCell("A2", null);
    expect(num(wb, "B1")).toBe(6);
  });

  it("an obstruction present before first evaluation blocks immediately", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A2", "block");
    s.setFormula("A1", "SEQUENCE(3)");
    expect(num(wb, "A1")).toBe("#SPILL!");
  });
});
