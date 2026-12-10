/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 037: overlapping spill attempts must converge.
 *
 * Two anchors whose spill rectangles overlap (A2 attempting
 * A2:F4, E1 claiming E1:E3) re-dirtied each other on every
 * re-evaluation: the obstructed anchor dirtied the claiming
 * anchor's dependents although no projection had changed, and
 * the claiming anchor re-spilled identical values and dirtied
 * back. Re-evaluation rounds never converged and the round cap
 * misreported the pair as #CYCLE! after an unrelated edit,
 * while a from-scratch rebuild reported #SPILL!. Obstructed
 * attempts that never claimed cells and identical re-spills no
 * longer dirty rect dependents.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("My Sheet");
  wb.setFormula(
    "My Sheet",
    "A2",
    "LET(a_1,(SUM(A1:A1 A1:A1)),b_2,((Sales[Qty]+A1)+(A1:F1)),a_1+b_2)",
  );
  wb.setFormula("My Sheet", "E1", "Sales[Qty]");
  if (!editAfter) wb.setCell("My Sheet", "A1", false);
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Amount");
  wb.addTable("Sheet1", "Sales", "A1:C5", { headerRow: true, totalsRow: true });
  wb.recalculate();
  if (editAfter) {
    wb.setCell("My Sheet", "A1", false);
    wb.recalculate();
  }
  return wb;
}

describe("regression 037: overlapping spill attempts converge", () => {
  it("the obstructed anchor reports #SPILL! after an edit, not #CYCLE!", () => {
    const wb = build(true);
    expect(wb.getValue("My Sheet", "A2")).toEqual({ kind: "error", code: "#SPILL!" });
    expect(wb.getValue("My Sheet", "E1")).toEqual({ kind: "number", value: 0 });
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["A2", "E1", "E2", "E3", "B2", "F4"]) {
      expect(incremental.getValue("My Sheet", address)).toEqual(
        rebuilt.getValue("My Sheet", address),
      );
    }
  });
});
