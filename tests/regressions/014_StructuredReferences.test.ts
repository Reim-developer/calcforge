/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 014: structured references (Excel Tables).
 *
 * Covers this-row resolution, totals-row computation and dirty
 * tracking, column ranges, escaped column names, table expansion on
 * writes below the table, header renames, and error forms. Each case
 * fails against an engine without table support.
 */
import { describe, expect, it } from "vitest";
import { Workbook, type Sheet } from "calcforge";

function salesWorkbook(): { wb: Workbook; s: Sheet } {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");
  s.setCell("A1", "Item");
  s.setCell("B1", "Qty");
  s.setCell("C1", "Price");
  s.setCell("A2", "apple");
  s.setCell("B2", 3);
  s.setCell("C2", 10);
  s.setCell("A3", "pear");
  s.setCell("B3", 4);
  s.setCell("C3", 20);
  s.setCell("A4", "fig");
  s.setCell("B4", 5);
  s.setCell("C4", 30);
  wb.addTable("Sheet1", "Sales", "A1:C5", {
    totalsRow: true,
    columns: [
      { name: "Item" },
      { name: "Qty", totalsFunction: "sum" },
      { name: "Price", totalsFunction: "average" },
    ],
  });
  return { wb, s };
}

describe("regression 014: structured references", () => {
  it("column references read the data body", () => {
    const { s } = salesWorkbook();
    s.setFormula("E1", "=SUM(Sales[Qty])");
    expect(s.getValue("E1")).toEqual({ kind: "number", value: 12 });
    s.setFormula("E2", "=SUM(Sales[[#Data],[Qty]:[Price]])");
    expect(s.getValue("E2")).toEqual({ kind: "number", value: 72 });
    s.setFormula("E3", "=SUM(Sales[[#All],[Qty]])");
    // Data (12) plus the totals cell (12); the header text is ignored.
    expect(s.getValue("E3")).toEqual({ kind: "number", value: 24 });
  });

  it("totals row computes and tracks data edits", () => {
    const { s } = salesWorkbook();
    expect(s.getValue("B5")).toEqual({ kind: "number", value: 12 });
    expect(s.getValue("C5")).toEqual({ kind: "number", value: 20 });
    s.setFormula("E1", "=B5*2");
    expect(s.getValue("E1")).toEqual({ kind: "number", value: 24 });
    s.setCell("B3", 40);
    expect(s.getValue("B5")).toEqual({ kind: "number", value: 48 });
    expect(s.getValue("E1")).toEqual({ kind: "number", value: 96 });
  });

  it("this-row references resolve against the formula row", () => {
    const { s } = salesWorkbook();
    s.setFormula("D3", "=Sales[@Qty]*Sales[@Price]");
    expect(s.getValue("D3")).toEqual({ kind: "number", value: 80 });
    s.setFormula("C2", "=[@Qty]*2");
    expect(s.getValue("C2")).toEqual({ kind: "number", value: 6 });
    s.setFormula("E9", "=[@Qty]");
    expect(s.getValue("E9")).toEqual({ kind: "error", code: "#VALUE!" });
    s.setFormula("E10", "=Sales[@Qty]");
    expect(s.getValue("E10")).toEqual({ kind: "error", code: "#VALUE!" });
  });

  it("unknown table or column is #REF!, totals without totals row is #REF!", () => {
    const { wb, s } = salesWorkbook();
    s.setFormula("E1", "=SUM(Nope[Qty])");
    expect(s.getValue("E1")).toEqual({ kind: "error", code: "#REF!" });
    s.setFormula("E2", "=SUM(Sales[Nope])");
    expect(s.getValue("E2")).toEqual({ kind: "error", code: "#REF!" });
    wb.addTable("Sheet1", "Plain", "A8:B10", { columns: ["X", "Y"] });
    s.setFormula("E3", "=Plain[#Totals]");
    expect(s.getValue("E3")).toEqual({ kind: "error", code: "#REF!" });
  });

  it("escaped special characters in column names", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "Qty [kg]");
    s.setCell("A2", 2);
    s.setCell("A3", 3);
    wb.addTable("Sheet1", "Weights", "A1:A3");
    s.setFormula("C1", "=SUM(Weights[Qty '[kg']])");
    expect(s.getValue("C1")).toEqual({ kind: "number", value: 5 });
  });

  it("writing below the table inserts a data row above the totals row", () => {
    const { wb, s } = salesWorkbook();
    s.setFormula("E1", "=SUM(Sales[Qty])");
    s.setCell("A6", "plum");
    expect(wb.getTable("Sales")?.ref).toBe("A1:C6");
    expect(s.getValue("A5")).toEqual({ kind: "string", value: "plum" });
    s.setCell("B5", 7);
    expect(s.getValue("B6")).toEqual({ kind: "number", value: 19 });
    expect(s.getValue("E1")).toEqual({ kind: "number", value: 19 });
    const row = wb.appendTableRow("Sales", ["kiwi", 2, 50]);
    expect(row).toBe(6);
    expect(wb.getTable("Sales")?.ref).toBe("A1:C7");
    expect(s.getValue("B7")).toEqual({ kind: "number", value: 21 });
  });

  it("renaming a header cell renames the column", () => {
    const { s } = salesWorkbook();
    s.setFormula("E1", "=SUM(Sales[Qty])");
    expect(s.getValue("E1")).toEqual({ kind: "number", value: 12 });
    s.setCell("B1", "Quantity");
    expect(s.getValue("E1")).toEqual({ kind: "error", code: "#REF!" });
    s.setFormula("E2", "=SUM(Sales[Quantity])");
    expect(s.getValue("E2")).toEqual({ kind: "number", value: 12 });
  });

  it("SUBTOTAL excludes nested SUBTOTAL cells", () => {
    const { s } = salesWorkbook();
    s.setCell("B8", 3);
    s.setCell("B9", 4);
    s.setCell("B10", 5);
    s.setFormula("B11", "=SUBTOTAL(109,B8:B9)");
    s.setFormula("E1", "=SUBTOTAL(109,B8:B11)");
    // B11 is itself a SUBTOTAL and is excluded: 3 + 4 + 5 = 12.
    expect(s.getValue("E1")).toEqual({ kind: "number", value: 12 });
    s.setFormula("E2", "=SUBTOTAL(103,Sales[Item])");
    expect(s.getValue("E2")).toEqual({ kind: "number", value: 3 });
  });
});
