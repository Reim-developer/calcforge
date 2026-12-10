/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 053: an obstructed spill sustains no cycle
 * through its own coverage.
 *
 * D1 spills into D1:D3, and Sheet2!A1 reads D2 through a
 * 3D precedent, so while D1 claims D2 the two form a
 * cycle. Writing a formula into D3 obstructs D1's spill:
 * in the settled state D1 claims nothing, D2 stands
 * empty, and no cycle exists. Incremental evaluation used
 * to keep the phantom cycle alive - D1's cycle claim
 * re-claimed D2, sustaining the very edge its membership
 * rested on - and reported #CYCLE! where a from-scratch
 * evaluation reported #SPILL!. Membership resting only
 * on an anchor's own coverage is now recomputed without
 * that coverage when the evaluation tears it down.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("Sheet2");
  wb.setFormula("Sheet1", "D1", "Sheet2!A3:A1");
  wb.setFormula("Sheet2", "A1", "(SUM((A1:A1,A1:A1))+((Sheet1:Sheet2!A2:D2)))");
  if (!editAfter) {
    wb.setFormula("Sheet1", "D3", '(+(TRUE+""))');
    wb.setFormula("Sheet1", "A2", '""');
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("Sheet1", "D3", '(+(TRUE+""))');
    wb.getValue("Sheet1", "D3");
    wb.setFormula("Sheet1", "A2", '""');
    wb.getValue("Sheet1", "A2");
    wb.recalculate();
  }
  return wb;
}

describe("regression 053: obstructed spills sustain no cycle", () => {
  it("the obstructed anchor reports #SPILL! in both orders", () => {
    for (const editAfter of [true, false]) {
      const wb = build(editAfter);
      expect(wb.getValue("Sheet1", "D1")).toEqual({ kind: "error", code: "#SPILL!" });
      expect(wb.getValue("Sheet1", "D2")).toEqual({ kind: "empty" });
      expect(wb.getValue("Sheet1", "D3")).toEqual({ kind: "error", code: "#VALUE!" });
      expect(wb.getValue("Sheet2", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    }
  });

  it("clearing the obstruction restores the spill and the cycle", () => {
    const wb = build(true);
    wb.setCell("Sheet1", "D3", null);
    wb.recalculate();
    expect(wb.getValue("Sheet1", "D1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "D2")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
