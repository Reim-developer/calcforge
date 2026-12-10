/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 052: writing into a spill-covered cell ends
 * its coverage immediately.
 *
 * D1 spills into D2. Writing a formula into D2 left D1's
 * coverage marker on the D2 record until D1 next
 * evaluated, so precedent resolution still routed D2
 * through D1: Sheet2!A1, whose 3D precedents include D2,
 * gained a phantom edge to D1, closing a cycle
 * D1 <-> Sheet2!A1 that exists in neither the final
 * workbook nor a from-scratch evaluation. Incremental
 * evaluation reported #CYCLE! where the rebuild reported
 * #SPILL!. Coverage now ends at the write: a
 * content-bearing cell is never spill-covered.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("Sheet2");
  wb.setFormula("Sheet1", "D1", "Sheet2!A2:A1");
  wb.setFormula("Sheet2", "A1", "(SUM((A1:A1,A1:A1))+((Sheet1:Sheet2!A2:D2)))");
  if (!editAfter) {
    wb.setFormula("Sheet1", "D2", '(+(TRUE+""))');
    wb.setFormula("Sheet1", "A2", '""');
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("Sheet1", "D2", '(+(TRUE+""))');
    wb.getValue("Sheet1", "D2");
    wb.setFormula("Sheet1", "A2", '""');
    wb.getValue("Sheet1", "A2");
    wb.recalculate();
  }
  return wb;
}

describe("regression 052: writes end spill coverage", () => {
  it("the phantom cycle does not form", () => {
    for (const editAfter of [true, false]) {
      const wb = build(editAfter);
      expect(wb.getValue("Sheet1", "D1")).toEqual({ kind: "error", code: "#SPILL!" });
      expect(wb.getValue("Sheet1", "D2")).toEqual({ kind: "error", code: "#VALUE!" });
      expect(wb.getValue("Sheet2", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    }
  });

  it("writing a literal into a spill cell obstructs the anchor", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", "SEQUENCE(3)");
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 2 });
    wb.setCell("Sheet1", "A2", 99);
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 99 });
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#SPILL!" });
    wb.setCell("Sheet1", "A2", null);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 1 });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 2 });
  });
});
