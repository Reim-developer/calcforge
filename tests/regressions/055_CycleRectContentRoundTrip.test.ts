/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 055: genuine content inside a spill-cycle
 * rectangle survives XLSX round-trips.
 *
 * A1 reads A1:A2 and spills into A1:A2; A2 holds the
 * literal 0. The cycle claim used to mark A2 as covered
 * despite its content, and the XLSX snapshot then wrote
 * A1 with an array range over A1:A2, so the reader
 * skipped A2 as a spill projection and the reloaded A2
 * read #CYCLE! instead of 0. Cycle claims now skip
 * content-bearing cells, and a cycle anchor whose claim
 * does not cover its whole rectangle writes no array
 * range (its projection cells are omitted; the content
 * cells load as themselves).
 */
import { describe, expect, it } from "vitest";
import { Workbook, workbookFromXlsx, workbookToXlsx } from "calcforge";

describe("regression 055: content in a cycle rectangle round-trips", () => {
  it("the literal under the cycle claim is preserved", () => {
    const wb = new Workbook();
    wb.setCell("Sheet1", "A2", 0);
    wb.setFormula("Sheet1", "A1", "A1:A2");
    wb.recalculate();
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 0 });

    const reloaded = workbookFromXlsx(workbookToXlsx(wb));
    reloaded.recalculate();
    expect(reloaded.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(reloaded.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 0 });
  });

  it("clearing the content lets the cycle claim the cell", () => {
    const wb = new Workbook();
    wb.setCell("Sheet1", "A2", 0);
    wb.setFormula("Sheet1", "A1", "A1:A2");
    wb.recalculate();
    wb.setCell("Sheet1", "A2", null);
    wb.recalculate();
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
