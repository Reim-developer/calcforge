/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 012: spill-induced cycles. A formula whose array result
 * depends (directly or transitively) on a cell inside its own spill
 * range is a cycle: the anchor and its spilled cells evaluate to
 * #CYCLE!, and breaking the cycle restores the spill.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 012: spill-induced cycles", () => {
  it("direct self-reference through the spill range", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)+A2");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "error", code: "#CYCLE!" });
  });

  it("transitive cycle through an intermediate cell", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(2)+B1");
    s.setFormula("B1", "A2*2");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "error", code: "#CYCLE!" });
  });

  it("breaking the cycle restores the spill", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(2)+B1");
    s.setFormula("B1", "A2*2");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    s.setCell("B1", 10);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 11 });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 12 });
  });

  it("reading a spilled cell from outside is not a cycle", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(3)");
    s.setFormula("B1", "A2+A3");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 5 });
  });
});
