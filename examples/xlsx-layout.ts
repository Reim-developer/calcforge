/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: sheet layout - merged cells, freeze panes, column
// widths, and row heights, preserved through an XLSX round-trip.
import { Workbook, workbookFromXlsx, workbookToXlsx } from "calcforge";

const wb = new Workbook();
const s = wb.sheet("Sheet1");

s.setCell("A1", "Quarterly report");
s.merge("A1:C1");
s.setCell("A2", "Item");
s.setCell("B2", "Qty");
s.setCell("C2", "Price");
s.setCell("A3", "apple");
s.setCell("B3", 3);
s.setCell("C3", 2);
s.setCell("A4", "pear");
s.setCell("B4", 4);
s.setCell("C4", 5);
s.setFormula("A5", "Total");
s.setFormula("B5", "=SUM(B3:B4)");
s.freezePanes("A3");
s.setColumnWidth("A", 24);
s.setColumnWidth("B", 10);
s.setRowHeight(1, 30);

// Covered cells read as empty; the anchor holds the value.
console.log(`Covered cell B1 kind: ${s.getValue("B1").kind}`); // empty
console.log(`Total qty: ${s.getNumber("B5")}`); // 7

const restored = workbookFromXlsx(workbookToXlsx(wb));
const r = restored.sheet("Sheet1");
console.log(`Title after round-trip: ${r.getString("A1")}`); // Quarterly report
console.log(`Merges: ${r.merges().join(", ")}`); // A1:C1
console.log(`Frozen panes: ${r.frozenPanes()}`); // A3
console.log(`Column A width: ${r.getColumnWidth("A")}`); // 24
console.log(`Row 1 height: ${r.getRowHeight(1)}`); // 30
