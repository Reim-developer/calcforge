/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 051: nested evaluations do not pollute the
 * outer record's spill-cycle read frame.
 *
 * D1 reads A2, whose value comes from A1's spill claim.
 * Ensuring the claim current evaluates A1 nested inside
 * D1's evaluation, and A1's reads (a range covering E1)
 * used to be recorded in every open read frame, including
 * D1's: D1 then looked like it had read its own spill
 * cell E1 and reported #CYCLE! incrementally, while a
 * from-scratch evaluation (A1 already evaluated) reported
 * #SPILL! for the obstructed spill. Reads are now recorded
 * in the innermost frame only; transitive dependence
 * reaches the outer record through the precedent graph.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook({ now: () => new Date("2026-12-10T05:00:00Z") });
  wb.addSheet("My Sheet");
  wb.setFormula("Sheet1", "A2", "REDUCE(0,'My Sheet'!A1:F1,LAMBDA(acc,x,acc+x))");
  wb.setFormula("My Sheet", "D1", "(({0,0}+(Rate))+A2)");
  wb.defineName("Rate", 0.1);
  if (!editAfter) {
    wb.setFormula("My Sheet", "A1", "(((TRUE+A3:F2)+(Rate+A1)))");
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("My Sheet", "A1", "(((TRUE+A3:F2)+(Rate+A1)))");
    wb.getValue("My Sheet", "A1");
    wb.recalculate();
  }
  return wb;
}

describe("regression 051: read frames are innermost-only", () => {
  it("the obstructed spill reports #SPILL! in both orders", () => {
    for (const editAfter of [true, false]) {
      const wb = build(editAfter);
      expect(wb.getValue("My Sheet", "D1")).toEqual({ kind: "error", code: "#SPILL!" });
      expect(wb.getValue("My Sheet", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
      expect(wb.getValue("My Sheet", "E1")).toEqual({ kind: "error", code: "#CYCLE!" });
    }
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["A1", "D1", "E1", "A2", "D2"]) {
      expect(incremental.getValue("My Sheet", address)).toEqual(
        rebuilt.getValue("My Sheet", address),
      );
    }
  });
});
