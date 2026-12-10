/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 047: a changed dynamic precedent set
 * re-evaluates its cell.
 *
 * D1's OFFSET base is D2, inside D1's own spill, so D1 is
 * a precedent cycle through its spill cell. From scratch,
 * the D2 record does not exist until D1 first spills, so
 * the cycle edge appears only after that evaluation - and
 * nothing re-dirtied D1 (its own claim excludes it, and
 * its other precedents were stable), leaving D1 on its
 * spill values while incremental evaluation reported
 * #CYCLE!. A cell whose dynamic precedent set changes now
 * re-evaluates once with the new precedents in the graph.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.setCell("Sheet1", "A1", "Item");
  wb.setFormula("Sheet1", "D1", "(OFFSET(D2,0,1)+SCAN(0,A1:A2,LAMBDA(acc,x,acc+x)))");
  if (!editAfter) {
    wb.setFormula("Sheet1", "A2", "((BYROW(E1:E1,LAMBDA(r,SUM(r))))+((A1%)+(A1#+0)))");
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula("Sheet1", "A2", "((BYROW(E1:E1,LAMBDA(r,SUM(r))))+((A1%)+(A1#+0)))");
    wb.recalculate();
  }
  return wb;
}

describe("regression 047: dynamic precedent changes re-evaluate", () => {
  it("the OFFSET-base spill cycle applies from scratch", () => {
    const wb = build(false);
    expect(wb.getValue("Sheet1", "D1")).toEqual(CYCLE);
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
