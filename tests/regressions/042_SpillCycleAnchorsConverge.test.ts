/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 042: overlapping spill-cycle anchors converge.
 *
 * Two anchors in one precedent cycle whose spill rectangles
 * overlap used to steal each other's claimed cells on every
 * re-evaluation: each claim re-dirtied the other anchor,
 * re-evaluation rounds never converged, and recalculation
 * burned its round and pass caps (a generated workbook took
 * minutes). Cycle claims now skip formula cells and cells
 * held by another cycle anchor, and re-claiming the same
 * cells dirties nobody, so the pair settles immediately.
 * Every cell of the cycle and its spill rectangles reads
 * #CYCLE!.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;

describe("regression 042: overlapping spill-cycle anchors converge", () => {
  it("mutually cyclic anchors settle on #CYCLE!", { timeout: 30_000 }, () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D1", "SEQUENCE(3)+D2");
    wb.setFormula("Sheet1", "D2", "SUM(D1:D3)+SEQUENCE(3)");
    wb.recalculate();
    for (const address of ["D1", "D2", "D3", "D4"]) {
      expect(wb.getValue("Sheet1", address)).toEqual(CYCLE);
    }
  });

  it("recalculation stays settled after unrelated edits", { timeout: 30_000 }, () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D1", "SEQUENCE(3)+D2");
    wb.setFormula("Sheet1", "D2", "SUM(D1:D3)+SEQUENCE(3)");
    wb.recalculate();
    wb.setCell("Sheet1", "A1", 1);
    wb.recalculate();
    expect(wb.getValue("Sheet1", "D1")).toEqual(CYCLE);
    expect(wb.getValue("Sheet1", "D3")).toEqual(CYCLE);
  });

  it("breaking the cycle restores spills", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D1", "SEQUENCE(3)+D2");
    wb.setFormula("Sheet1", "D2", "SUM(D1:D3)+SEQUENCE(3)");
    wb.recalculate();
    wb.setCell("Sheet1", "D2", null);
    wb.setFormula("Sheet1", "D1", "SEQUENCE(3)+10");
    expect(wb.getValue("Sheet1", "D1")).toEqual({ kind: "number", value: 11 });
    expect(wb.getValue("Sheet1", "D3")).toEqual({ kind: "number", value: 13 });
  });
});
