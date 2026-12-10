/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: Excel Tables and structured references - defining a
// table, reading columns with Table[Column], this-row references,
// totals-row aggregation, and appending rows.
import { Workbook } from "calcforge";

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

const info = wb.addTable("Sheet1", "Sales", "A1:C5", {
  totalsRow: true,
  columns: [
    { name: "Item" },
    { name: "Qty", totalsFunction: "sum" },
    { name: "Price", totalsFunction: "average" },
  ],
});
console.log(`Table ref: ${info.ref}`); // A1:C5

// The totals row computes from the data body.
console.log(`Totals Qty (sum): ${s.getNumber("B5")}`); // 12
console.log(`Totals Price (average): ${s.getNumber("C5")}`); // 20

// Structured references read whole columns and column ranges.
s.setFormula("E1", "=SUM(Sales[Qty])");
console.log(`SUM(Sales[Qty]): ${s.getNumber("E1")}`); // 12
s.setFormula("E2", "=SUM(Sales[[#Data],[Qty]:[Price]])");
console.log(`SUM(Sales[[#Data],[Qty]:[Price]]): ${s.getNumber("E2")}`); // 72

// This-row references resolve against the formula cell's row.
s.setFormula("D3", "=Sales[@Qty]*Sales[@Price]");
console.log(`Pear revenue (this row): ${s.getNumber("D3")}`); // 80

// Appending a row grows the table and moves the totals row down.
const row = wb.appendTableRow("Sales", ["plum", 7, 40]);
console.log(`Appended at row: ${row}`); // 5
console.log(`Table ref after append: ${wb.getTable("Sales")?.ref}`); // A1:C6
console.log(`Totals Qty after append: ${s.getNumber("B6")}`); // 19
console.log(`SUM(Sales[Qty]) after append: ${s.getNumber("E1")}`); // 19
