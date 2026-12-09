/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 016: INDIRECT dependency re-targeting.
 *
 * INDIRECT resolves its target at evaluation time. The resolved
 * target must become a real dependency, and when the text cell
 * re-points the reference, the old target must stop dirtying the
 * INDIRECT cell (no stale-dependency leak). A counting custom
 * function makes re-evaluation observable; volatile recalculation
 * is disabled so only dependency-driven dirtying is exercised.
 */
import { describe, expect, it } from "vitest";
import { defaultRegistry, defineFunction, num, Workbook } from "calcforge";

describe("regression 016: INDIRECT re-targeting", () => {
  it("follows the text cell and drops the stale target", () => {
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
    s.setCell("B1", 20);
    s.setCell("C1", "A1");
    s.setFormula("D1", "TICK(INDIRECT(C1))");

    expect(s.getNumber("D1")).toBe(10);
    expect(ticks).toBe(1);
    // Clean read: no re-evaluation.
    expect(s.getNumber("D1")).toBe(10);
    expect(ticks).toBe(1);

    // The resolved target is a real dependency.
    s.setCell("A1", 11);
    expect(s.getNumber("D1")).toBe(11);
    expect(ticks).toBe(2);

    // Re-point the reference at B1.
    s.setCell("C1", "B1");
    expect(s.getNumber("D1")).toBe(20);
    expect(ticks).toBe(3);

    // Editing the old target must not re-evaluate the cell.
    s.setCell("A1", 99);
    expect(s.getNumber("D1")).toBe(20);
    expect(ticks).toBe(3);

    // Editing the new target must.
    s.setCell("B1", 21);
    expect(s.getNumber("D1")).toBe(21);
    expect(ticks).toBe(4);
  });

  it("range text and sheet-qualified text resolve", () => {
    const wb = new Workbook({ volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setCell("A2", 2);
    s.setCell("A3", 3);
    const other = wb.sheet("Data");
    other.setCell("B2", 42);
    s.setFormula("D1", 'SUM(INDIRECT("A1:A3"))');
    s.setFormula("D2", 'INDIRECT("Data!B2")');
    expect(s.getNumber("D1")).toBe(6);
    expect(s.getNumber("D2")).toBe(42);
    s.setCell("A2", 5);
    expect(s.getNumber("D1")).toBe(9);
  });

  it("invalid text and R1C1 mode", () => {
    const wb = new Workbook({ volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 10);
    s.setFormula("D1", 'INDIRECT("not a ref")');
    s.setFormula("D2", 'INDIRECT("A1",FALSE)');
    s.setFormula("D3", 'INDIRECT("R1C1",FALSE)');
    s.setFormula("D4", 'INDIRECT("R1C[-3]",FALSE)');
    expect(s.getValue("D1")).toEqual({ kind: "error", code: "#REF!" });
    expect(s.getValue("D2")).toEqual({ kind: "error", code: "#REF!" });
    expect(s.getNumber("D3")).toBe(10);
    expect(s.getNumber("D4")).toBe(10);
  });
});
