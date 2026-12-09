/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Writing XLSX files: serialize a workbook with workbookToXlsx and
 * read it back with workbookFromXlsx, preserving formulas, values,
 * number formats, and tables.
 */
import assert from "node:assert/strict";
import { Workbook, dateToSerial, workbookFromXlsx, workbookToXlsx } from "calcforge";

const wb = new Workbook();
const s = wb.sheet("Sheet1");
s.setCell("A1", "Item");
s.setCell("B1", "Qty");
s.setCell("A2", "apple");
s.setCell("B2", 3);
s.setCell("A3", "pear");
s.setCell("B3", 4);
wb.addTable("Sheet1", "Sales", "A1:B4", {
  totalsRow: true,
  columns: [{ name: "Item" }, { name: "Qty", totalsFunction: "sum" }],
});
s.setFormula("D1", "=SUM(Sales[Qty])");
s.setCell("A6", dateToSerial(new Date(Date.UTC(2026, 0, 15))));
s.setNumberFormat("A6", "yyyy-mm-dd");

const bytes = workbookToXlsx(wb);
assert.ok(bytes.length > 0);

const restored = workbookFromXlsx(bytes);
const r = restored.sheet("Sheet1");
assert.deepEqual(r.getValue("D1"), { kind: "number", value: 7 });
assert.deepEqual(r.getValue("B4"), { kind: "number", value: 7 });
assert.equal(r.getNumberFormat("A6"), "yyyy-mm-dd");
assert.equal(restored.getTable("Sales")?.ref, "A1:B4");

// Output is reproducible: identical workbooks give identical bytes.
assert.deepEqual(workbookToXlsx(wb), bytes);

console.log("xlsx-write example OK");
