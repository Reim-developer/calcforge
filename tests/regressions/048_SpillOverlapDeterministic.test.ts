/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 048: overlapping spills resolve by anchor
 * position, not evaluation order.
 *
 * F1 spills into F1:F2 and E2 into E2:F3; the rectangles
 * share F2. Whichever anchor evaluated first used to win
 * the shared cell, so incremental evaluation (F1 first)
 * obstructed E2 while a from-scratch rebuild (a precedent
 * read pulling E2 first) obstructed F1. The anchor earlier
 * in row-major order now owns shared cells deterministically:
 * F1 (row 1) wins, E2 reports #SPILL!, in both orders.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook({ now: () => new Date("2026-12-10T05:00:00Z") });
  wb.addSheet("Sheet2");
  wb.setFormula("Sheet2", "F1", '({0.0;""}+NOW())');
  if (!editAfter) {
    wb.setFormula("Sheet1", "A2", "(INDEX(Sheet2!A2:E1,1,1)+Rate)");
    wb.setFormula("Sheet2", "E2", '{"","";0}');
  }
  wb.defineName("Rate", 0.1);
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("Sheet1", "A2", "(INDEX(Sheet2!A2:E1,1,1)+Rate)");
    wb.setFormula("Sheet2", "E2", '{"","";0}');
    wb.recalculate();
  }
  return wb;
}

describe("regression 048: overlapping spills resolve by position", () => {
  it("the row-major earlier anchor wins the shared cell", () => {
    for (const editAfter of [true, false]) {
      const wb = build(editAfter);
      expect(wb.getValue("Sheet2", "E2")).toEqual({ kind: "error", code: "#SPILL!" });
      expect(wb.getValue("Sheet2", "F1").kind).toBe("number");
      expect(wb.getValue("Sheet2", "F2")).toEqual({ kind: "error", code: "#VALUE!" });
    }
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["E2", "F1", "F2", "F3"]) {
      expect(incremental.getValue("Sheet2", address)).toEqual(rebuilt.getValue("Sheet2", address));
    }
  });
});
