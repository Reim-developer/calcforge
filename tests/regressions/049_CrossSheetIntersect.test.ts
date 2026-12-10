/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 049: a cross-sheet intersection has no
 * precedents.
 *
 * Rectangles on different sheets never overlap, so their
 * intersection is the constant #NULL!. Precedent collection
 * used to fall back to both operand ranges when the sheets
 * differed, inventing precedent edges the evaluation never
 * reads: A2 below gained an edge to its own spill cell A3
 * through the fallback range, so incremental evaluation
 * (where the spill claim had created the A3 record)
 * reported #CYCLE! while a from-scratch evaluation
 * reported #NULL!. Cross-sheet intersections now narrow
 * to the empty overlap, as in Excel.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("Sheet2");
  wb.addSheet("My Sheet");
  wb.setCell("Sheet1", "A1", "Item");
  if (!editAfter) {
    wb.setFormula("Sheet1", "A4", "Sheet1:Sheet2!A1:A2");
    wb.setFormula("Sheet1", "A2", "((-SUM(A3:A3 'My Sheet'!A1:A1))+{0.0;TRUE})");
    wb.setCell("Sheet1", "D1", false);
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("Sheet1", "A4", "Sheet1:Sheet2!A1:A2");
    wb.getValue("Sheet1", "A4");
    wb.setFormula("Sheet1", "A2", "((-SUM(A3:A3 'My Sheet'!A1:A1))+{0.0;TRUE})");
    wb.getValue("Sheet1", "A2");
    wb.setCell("Sheet1", "D1", false);
    wb.recalculate();
  }
  return wb;
}

describe("regression 049: cross-sheet intersections are constant", () => {
  it("the anchor spills #NULL! values, not a cycle", () => {
    for (const editAfter of [true, false]) {
      const wb = build(editAfter);
      expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#NULL!" });
      expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "error", code: "#NULL!" });
    }
  });

  it("editing the fallback range does not dirty the formula", () => {
    const wb = new Workbook();
    wb.addSheet("Sheet2");
    wb.setFormula("Sheet1", "A1", "SUM(B1:B1 Sheet2!A1:A1)");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#NULL!" });
    wb.setCell("Sheet1", "B1", 5);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#NULL!" });
  });
});
