/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 040: dirty propagation must not skip an anchor
 * inside another anchor's rectangle.
 *
 * markDependentsDirty tracked queued coordinates and processed
 * records in one set. Processing the first anchor enqueued
 * its whole spill rectangle into that set, so when the second
 * anchor - sitting inside the first anchor's rectangle - was
 * reached as a dependent, its key was already "seen" and it
 * was never marked dirty. Writing a literal into the second
 * anchor's spill then left it reporting its old spill values
 * instead of #SPILL!. Queued coordinates and processed
 * records are now tracked separately.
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
  wb.setFormula("My Sheet", "E2", "Sales[#All]");
  if (!editAfter) wb.setCell("My Sheet", "F2", false);
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Amount");
  wb.addTable("Sheet1", "Sales", "A1:C5", { headerRow: true, totalsRow: true });
  wb.recalculate();
  if (editAfter) {
    wb.setCell("My Sheet", "F2", false);
    wb.recalculate();
  }
  return wb;
}

describe("regression 040: dirty propagation reaches anchors in rectangles", () => {
  it("writing into a spill obstructs it even inside another attempt", () => {
    const wb = build(true);
    expect(wb.getValue("My Sheet", "E2")).toEqual({ kind: "error", code: "#SPILL!" });
    expect(wb.getValue("My Sheet", "F2")).toEqual({ kind: "boolean", value: false });
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["A2", "E2", "F2", "G6"]) {
      expect(incremental.getValue("My Sheet", address)).toEqual(
        rebuilt.getValue("My Sheet", address),
      );
    }
  });
});
