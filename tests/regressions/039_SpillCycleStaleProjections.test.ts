/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 039: a spill-cycle anchor must not read its own
 * stale projections while re-evaluating.
 *
 * The anchor below is a spill cycle: its 3x6 result reads A1
 * and A1:F1, so its spill cells read #CYCLE!. On
 * re-evaluation, the LET binding SUM(A1:D1 D1:C1) read the
 * previous claim's #CYCLE! projections at C1:D1, the binding
 * became a scalar error, LET propagated it, and the scalar
 * result tore the claim down - so the spill cells read empty
 * after an unrelated edit but #CYCLE! from scratch. An anchor
 * reading its own spill cells now sees their underlying
 * values instead of its previous projections, so its result
 * shape is history-independent.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;
const FORMULA = "LET(a_1,(SUM(A1:D1 D1:C1)),b_2,((Sales[Qty]+A1)+(A1:F1)),a_1+b_2)";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("My Sheet");
  wb.setFormula("My Sheet", "A1", FORMULA);
  if (!editAfter) wb.setCell("Sheet1", "A2", false);
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Amount");
  wb.addTable("Sheet1", "Sales", "A1:C5", { headerRow: true, totalsRow: true });
  wb.recalculate();
  if (editAfter) {
    wb.setCell("Sheet1", "A2", false);
    wb.recalculate();
  }
  return wb;
}

describe("regression 039: spill-cycle anchors ignore stale projections", () => {
  it("spill cells stay #CYCLE! after an unrelated edit", () => {
    const wb = build(true);
    expect(wb.getValue("My Sheet", "A1")).toEqual(CYCLE);
    expect(wb.getValue("My Sheet", "A2")).toEqual(CYCLE);
    expect(wb.getValue("My Sheet", "F3")).toEqual(CYCLE);
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["A1", "A2", "C1", "F3", "B2"]) {
      expect(incremental.getValue("My Sheet", address)).toEqual(
        rebuilt.getValue("My Sheet", address),
      );
    }
  });
});
