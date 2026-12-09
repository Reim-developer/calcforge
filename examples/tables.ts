/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel Tables and structured references: defining a table, reading
 * columns with Table[Column], this-row references, totals-row
 * aggregation, and appending rows.
 */
import assert from "node:assert/strict";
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
assert.equal(info.ref, "A1:C5");

// The totals row computes from the data body.
assert.deepEqual(s.getValue("B5"), { kind: "number", value: 12 });
assert.deepEqual(s.getValue("C5"), { kind: "number", value: 20 });

// Structured references read whole columns and column ranges.
s.setFormula("E1", "=SUM(Sales[Qty])");
assert.deepEqual(s.getValue("E1"), { kind: "number", value: 12 });
s.setFormula("E2", "=SUM(Sales[[#Data],[Qty]:[Price]])");
assert.deepEqual(s.getValue("E2"), { kind: "number", value: 72 });

// This-row references resolve against the formula cell's row.
s.setFormula("D3", "=Sales[@Qty]*Sales[@Price]");
assert.deepEqual(s.getValue("D3"), { kind: "number", value: 80 });

// Appending a row grows the table and moves the totals row down.
const row = wb.appendTableRow("Sales", ["plum", 7, 40]);
assert.equal(row, 5);
assert.equal(wb.getTable("Sales")?.ref, "A1:C6");
assert.deepEqual(s.getValue("B6"), { kind: "number", value: 19 });
assert.deepEqual(s.getValue("E1"), { kind: "number", value: 19 });

console.log("tables example OK");
