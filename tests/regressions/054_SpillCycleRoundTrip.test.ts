/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 054: spill-cycle anchors round-trip through
 * XLSX as cycles, not obstructions.
 *
 * A2 reads A3:A4 and spills into A2:A3, so it reads its
 * own spill cell and reports #CYCLE!. The XLSX snapshot
 * wrote the anchor without an array range (only live
 * spills carried one) and wrote A3's #CYCLE! projection
 * as a literal error cell; on reload that literal
 * obstructed the spill and A2 reported #SPILL!.
 * Spill-cycle anchors now carry their attempt rectangle
 * as the array range, so the reader skips the covered
 * projections and the cycle re-forms.
 */
import { describe, expect, it } from "vitest";
import { Workbook, workbookFromXlsx, workbookToXlsx } from "calcforge";

describe("regression 054: spill cycles survive XLSX round-trips", () => {
  it("write -> read preserves the cycle", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A2", "SCAN(0,A4:A3,LAMBDA(acc,x,acc+x))");
    wb.recalculate();
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "error", code: "#CYCLE!" });

    const reloaded = workbookFromXlsx(workbookToXlsx(wb));
    reloaded.recalculate();
    expect(reloaded.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(reloaded.getValue("Sheet1", "A3")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(reloaded.getValue("Sheet1", "A4")).toEqual({ kind: "empty" });
  });

  it("a second round-trip is stable", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A2", "SCAN(0,A4:A3,LAMBDA(acc,x,acc+x))");
    const once = workbookFromXlsx(workbookToXlsx(wb));
    const twice = workbookFromXlsx(workbookToXlsx(once));
    twice.recalculate();
    expect(twice.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
