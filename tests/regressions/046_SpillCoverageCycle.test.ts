/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 046: a cycle formed through spill coverage
 * applies from scratch too.
 *
 * D1 spills over D2; A2 reads a range covering D2 and D1
 * reads A2, so the pair is a precedent cycle through the
 * spill. From scratch, the D2 record does not exist when
 * the cycle is first computed, so the A2 -> D1 edge is
 * missing and D1 settles on its spill values; the claim
 * then creates the D2 record and the edge, but D1 was
 * never re-evaluated because A2's value did not change.
 * Cycle members whose cached values predate their
 * membership are now dirtied when membership is computed,
 * so both orders settle on #CYCLE!.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.setCell("Sheet1", "A1", "Item");
  wb.setFormula("Sheet1", "D1", "(OFFSET(A1,0,0)+SCAN(0,A1:A2,LAMBDA(acc,x,acc+x)))");
  if (!editAfter) {
    wb.setFormula("Sheet1", "A2", "((BYROW(A2:E2,LAMBDA(r,SUM(r))))+((A1%)+(A1#+0)))");
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("Sheet1", "A2", "((BYROW(A2:E2,LAMBDA(r,SUM(r))))+((A1%)+(A1#+0)))");
    wb.recalculate();
  }
  return wb;
}

describe("regression 046: spill-coverage cycles apply from scratch", () => {
  it("both anchors report #CYCLE! from scratch", () => {
    const wb = build(false);
    expect(wb.getValue("Sheet1", "D1")).toEqual(CYCLE);
    expect(wb.getValue("Sheet1", "A2")).toEqual(CYCLE);
    expect(wb.getValue("Sheet1", "D2")).toEqual(CYCLE);
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const address of ["D1", "A2", "D2"]) {
      expect(incremental.getValue("Sheet1", address)).toEqual(rebuilt.getValue("Sheet1", address));
    }
  });
});
