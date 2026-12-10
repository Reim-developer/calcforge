/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: writing XLSX files - serialize a workbook with
// workbookToXlsx and read it back with workbookFromXlsx,
// preserving formulas, values, number formats, and tables.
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
console.log(`XLSX size: ${bytes.length} bytes`); // a few KB

const restored = workbookFromXlsx(bytes);
const r = restored.sheet("Sheet1");
console.log(`SUM(Sales[Qty]) after round-trip: ${r.getNumber("D1")}`); // 7
console.log(`Totals row after round-trip: ${r.getNumber("B4")}`); // 7
console.log(`Number format after round-trip: ${r.getNumberFormat("A6")}`); // yyyy-mm-dd
console.log(`Table ref after round-trip: ${restored.getTable("Sales")?.ref}`); // A1:B4

// Output is reproducible: identical workbooks give identical bytes.
const again = workbookToXlsx(wb);
const identical = again.length === bytes.length && again.every((byte, i) => byte === bytes[i]);
console.log(`Byte-identical rewrite: ${identical}`); // true
