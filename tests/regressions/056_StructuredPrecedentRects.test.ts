/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 056: cycle membership resolves structured
 * references to the rectangle they read.
 *
 * Precedent expansion treated every structured reference
 * as depending on the whole table rectangle. That is safe
 * for dirtying, but precedent-based cycle membership
 * turned it into phantom self-cycles: a totals-row
 * SUBTOTAL(109,Sales[Qty]) sits inside the table
 * rectangle, so it became its own precedent and reported
 * #CYCLE! instead of the column total; a this-row
 * [@Qty] formula inside the table cycled the same way.
 * Membership now resolves each structured reference to
 * its actual rectangle (column span, row band, this-row
 * pin), mirroring evaluation.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(): Workbook {
  const wb = new Workbook();
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Price");
  wb.setCell("Sheet1", "A2", "a");
  wb.setCell("Sheet1", "B2", 3);
  wb.setCell("Sheet1", "C2", 10);
  wb.setCell("Sheet1", "A3", "b");
  wb.setCell("Sheet1", "B3", 4);
  wb.setCell("Sheet1", "C3", 20);
  wb.addTable("Sheet1", "Sales", "A1:C4", { headerRow: true, totalsRow: true });
  wb.setFormula("Sheet1", "B4", "SUBTOTAL(109,Sales[Qty])");
  wb.setFormula("Sheet1", "E1", "SUM(Sales[[#All],[Qty]])");
  wb.setFormula("Sheet1", "C2", "[@Qty]*2");
  wb.recalculate();
  return wb;
}

describe("regression 056: structured precedents resolve precisely", () => {
  it("a totals-row SUBTOTAL over a data column is not a cycle", () => {
    const wb = build();
    expect(wb.getValue("Sheet1", "B4")).toEqual({ kind: "number", value: 7 });
  });

  it("#All reads header, data, and totals of the column", () => {
    const wb = build();
    expect(wb.getValue("Sheet1", "E1")).toEqual({ kind: "number", value: 14 });
  });

  it("a this-row reference inside the table is not a cycle", () => {
    const wb = build();
    expect(wb.getValue("Sheet1", "C2")).toEqual({ kind: "number", value: 6 });
  });

  it("a totals formula reading #All of its own column is a cycle", () => {
    const wb = build();
    wb.setFormula("Sheet1", "B4", "SUM(Sales[[#All],[Qty]])");
    wb.recalculate();
    expect(wb.getValue("Sheet1", "B4")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
