/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 050: cycle membership recomputes for records
 * re-evaluated mid-batch.
 *
 * A1's spill claim creates the A2 record that gives D1 a
 * precedent edge back to A1, forming a cycle D1 <-> A1
 * mid-batch. D1, re-dirtied by the claim and read again
 * behind the batch pointer, was evaluated directly with
 * the batch-start cycle membership (computed before the
 * claim existed), so it reported #SPILL! from scratch
 * while incremental evaluation reported #CYCLE!.
 * Membership is now recomputed before such direct
 * evaluations.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("My Sheet");
  wb.setFormula("Sheet1", "A2", "REDUCE(0,'My Sheet'!A1:F1,LAMBDA(acc,x,acc+x))");
  wb.setFormula("My Sheet", "D1", "(({0,0}+(Rate))+A2)");
  wb.defineName("Rate", 0.1);
  if (!editAfter) {
    wb.setFormula("My Sheet", "A1", "(((TRUE+A1:F2)+(Rate+A1)))");
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("My Sheet", "A1", "(((TRUE+A1:F2)+(Rate+A1)))");
    wb.recalculate();
  }
  return wb;
}

describe("regression 050: mid-batch membership recomputation", () => {
  it("the claim-formed cycle applies from scratch", () => {
    const wb = build(false);
    expect(wb.getValue("My Sheet", "D1")).toEqual(CYCLE);
    expect(wb.getValue("My Sheet", "A1")).toEqual(CYCLE);
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["D1", "A1", "E1", "A2"]) {
      expect(incremental.getValue("My Sheet", address)).toEqual(
        rebuilt.getValue("My Sheet", address),
      );
    }
  });
});
