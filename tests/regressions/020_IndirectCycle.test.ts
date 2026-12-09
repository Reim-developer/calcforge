/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 020: cycles through INDIRECT.
 *
 * A reference resolved by INDIRECT participates in cycle detection
 * like a static reference: self-reference and mutual reference
 * evaluate to #CYCLE!, and breaking the cycle restores values.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 020: INDIRECT cycles", () => {
  it("self-reference through INDIRECT is #CYCLE!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", 'INDIRECT("A1")');
    expect(s.getValue("A1")).toEqual({ kind: "error", code: "#CYCLE!" });
  });

  it("mutual INDIRECT cycle is #CYCLE! on both cells", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", 'INDIRECT("C1")');
    s.setFormula("C1", 'INDIRECT("B1")');
    expect(s.getValue("B1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(s.getValue("C1")).toEqual({ kind: "error", code: "#CYCLE!" });
  });

  it("breaking the cycle restores values", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", 'INDIRECT("C1")');
    s.setFormula("C1", 'INDIRECT("B1")');
    expect(s.getValue("B1")).toEqual({ kind: "error", code: "#CYCLE!" });
    s.setCell("C1", 5);
    expect(s.getNumber("B1")).toBe(5);
  });

  it("a text cell pointing at its own INDIRECT cell cycles", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "B1");
    s.setFormula("B1", "INDIRECT(A1)");
    expect(s.getValue("B1")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
