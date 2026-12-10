/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 043: cycle membership survives a partner settling.
 *
 * Cycle membership was computed over the dirty precedent
 * subgraph only. When one member of a two-cell cycle
 * evaluated and its value change re-dirtied the other, the
 * second member's batch saw its partner clean, found no
 * cycle, and overwrote #CYCLE! with its own short-circuited
 * result (#NULL! from a cross-sheet intersection that never
 * reads the partner's value). Membership is now computed
 * over the full precedent closure, clean records included:
 * it is a property of the precedent graph, not of which
 * records happen to be dirty. The cycle runs through an
 * untaken IF branch (a precedent, per regression 038); the
 * taken branch is the short-circuiting intersection.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("Sheet2");
  wb.setFormula("Sheet1", "A1", "IF(FALSE,Sheet2!A1,SUM(A2:A2 Sheet2!A1:A1))");
  wb.setFormula("Sheet2", "A1", "Sheet1!A1+1");
  wb.recalculate();
  if (editAfter) {
    wb.setCell("Sheet1", "B2", 0);
    wb.recalculate();
  }
  return wb;
}

describe("regression 043: cycle membership spans clean partners", () => {
  it("both members stay #CYCLE! after settling", () => {
    const wb = build(true);
    expect(wb.getValue("Sheet1", "A1")).toEqual(CYCLE);
    expect(wb.getValue("Sheet2", "A1")).toEqual(CYCLE);
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    expect(incremental.getValue("Sheet1", "A1")).toEqual(rebuilt.getValue("Sheet1", "A1"));
    expect(rebuilt.getValue("Sheet1", "A1")).toEqual(CYCLE);
  });
});
