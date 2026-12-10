/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 041: an intersection's precedents are its overlap.
 *
 * The anchor's spill covers E2, and its formula intersects
 * E2:D1 with D1:A1 - an overlap of D1 only, which evaluation
 * reads exclusively. Precedent collection used to record both
 * operand ranges in full, so once the spill claim created the
 * E2 record, the anchor gained a precedent edge to its own
 * spill cell and re-evaluation reported #CYCLE! where a
 * from-scratch evaluation (no E2 record yet) spilled fine.
 * Intersection precedents now narrow to the static overlap,
 * as in Excel.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean, qualified: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("My Sheet");
  const right = qualified ? "'My Sheet'!D1:A1" : "D1:A1";
  wb.setFormula(
    "My Sheet",
    "A2",
    `LET(a_1,(SUM(E2:D1 ${right})),b_2,((Sales[Qty]+A1)+(A1:F1)),a_1+b_2)`,
  );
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

describe("regression 041: intersection precedents narrow to the overlap", () => {
  it("an anchor intersecting past its spill cell is not a cycle", () => {
    for (const qualified of [false, true]) {
      const wb = build(true, qualified);
      expect(wb.getValue("My Sheet", "A2")).toEqual({ kind: "number", value: 0 });
      expect(wb.getValue("My Sheet", "E2")).toEqual({ kind: "number", value: 0 });
    }
  });

  it("incremental and from-scratch evaluation agree", () => {
    for (const qualified of [false, true]) {
      const incremental = build(true, qualified);
      const rebuilt = build(false, qualified);
      for (const address of ["A2", "E2", "F4", "D1"]) {
        expect(incremental.getValue("My Sheet", address)).toEqual(
          rebuilt.getValue("My Sheet", address),
        );
      }
    }
  });

  it("editing outside the overlap does not dirty the formula", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A5", "SUM(A1:B2 B2:C3)");
    wb.setCell("Sheet1", "B2", 10);
    expect(wb.getValue("Sheet1", "A5")).toEqual({ kind: "number", value: 10 });
    wb.setCell("Sheet1", "A1", 99);
    expect(wb.getValue("Sheet1", "A5")).toEqual({ kind: "number", value: 10 });
    wb.setCell("Sheet1", "B2", 7);
    expect(wb.getValue("Sheet1", "A5")).toEqual({ kind: "number", value: 7 });
  });
});
