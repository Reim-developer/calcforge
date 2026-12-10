/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: dynamic arrays. A formula whose result is an array spills
// into the adjacent empty cells; the spill-range operator (D1#)
// refers to the whole spill. Blocking a spill cell yields #SPILL!
import { Workbook } from "calcforge";

const wb = new Workbook();
const sheet = wb.sheet("Sales");

sheet.setCell("A1", "Widget");
sheet.setCell("A2", "Gadget");
sheet.setCell("A3", "Gizmo");
sheet.setCell("B1", 120);
sheet.setCell("B2", 45);
sheet.setCell("B3", 80);

// Products with at least 80 units, sorted by units descending.
sheet.setFormula("D1", "SORT(FILTER(A1:B3,B1:B3>=80),2,-1)");
console.log(`Top product: ${sheet.getString("D1")}`); // Widget
console.log(`Top units: ${sheet.getNumber("E1")}`); // 120
console.log(`Runner-up: ${sheet.getString("D2")}`); // Gizmo

// The spill reference tracks the spill as inputs change. INDEX with
// a zero row returns the whole units column of the spill range.
sheet.setFormula("D4", "SUM(INDEX(D1#,0,2))");
console.log(`Units in spill: ${sheet.getNumber("D4")}`); // 200
sheet.setCell("B2", 200);
console.log(`After Gadget sells 200: ${sheet.getNumber("D4")}`); // 400
console.log(`Top product now: ${sheet.getString("D1")}`); // Gadget

// Writing into a spilled cell obstructs the spill.
sheet.setCell("E2", 0);
const blocked = sheet.getValue("D1");
console.log(`Blocked spill: ${blocked.kind === "error" ? blocked.code : blocked.kind}`); // #SPILL!
sheet.setCell("E2", null);
console.log(`Recovered: ${sheet.getString("D1")}`); // Gadget
