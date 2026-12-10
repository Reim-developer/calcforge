/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 036: spill cycle through a range read on first
 * evaluation.
 *
 * D1 = SCAN(0,E1:F1,LAMBDA(acc,x,acc+x)) spills over D1:E1 and
 * reads E1 through the range, so it is a spill cycle. On first
 * evaluation E1 held no record, and range reads only recorded
 * cells with records in the spill-cycle read frame, so the
 * cycle went undetected and D1 evaluated to 0. After an edit
 * forced re-evaluation (E1 then held a spill record) the same
 * workbook reported #CYCLE!: incremental and from-scratch
 * recalculation disagreed. Range reads now record the whole
 * rectangle.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 036: spill cycle through a range read", () => {
  it("a spill reading its own cells through a range is a cycle on first evaluation", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "SCAN(0,E1:F1,LAMBDA(acc,x,acc+x))");
    s.setCell("F1", "");
    expect(wb.getValue("Sheet1", "D1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "E1")).toEqual({ kind: "error", code: "#CYCLE!" });
  });

  it("a spill reading a disjoint range is not a cycle", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", "SCAN(0,F1:G1,LAMBDA(acc,x,acc+x))");
    s.setCell("F1", 3);
    s.setCell("G1", 4);
    expect(wb.getValue("Sheet1", "D1")).toEqual({ kind: "number", value: 3 });
    expect(wb.getValue("Sheet1", "E1")).toEqual({ kind: "number", value: 7 });
  });
});
