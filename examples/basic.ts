/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: build a small sales model, recalculate after an input change,
// and read typed results.
import { Workbook } from "calcforge";

const wb = new Workbook();
const sheet = wb.sheet("Sales");

sheet.setCell("A1", "Product");
sheet.setCell("B1", "Units");
sheet.setCell("C1", "Price");
sheet.setCell("A2", "Widget");
sheet.setCell("B2", 120);
sheet.setCell("C2", 9.5);
sheet.setCell("A3", "Gadget");
sheet.setCell("B3", 45);
sheet.setCell("C3", 24);

sheet.setFormula("D2", "B2*C2");
sheet.setFormula("D3", "B3*C3");
sheet.setFormula("D4", "SUM(D2:D3)");
sheet.setFormula("D5", "ROUND(D4*0.1,2)");
sheet.setFormula("D6", "D4+D5");
sheet.setFormula("A4", 'IF(D4>2000,"strong quarter","soft quarter")');

console.log(`Widget revenue: ${sheet.getNumber("D2")}`); // 1140
console.log(`Gadget revenue: ${sheet.getNumber("D3")}`); // 1080
console.log(`Total: ${sheet.getNumber("D4")}`); // 2220
console.log(`Tax: ${sheet.getNumber("D5")}`); // 222
console.log(`Grand total: ${sheet.getNumber("D6")}`); // 2442
console.log(`Verdict: ${sheet.getString("A4")}`); // strong quarter

// Changing an input recalculates only the affected formulas.
sheet.setCell("B2", 200);
console.log(`Widget revenue: ${sheet.getNumber("D2")}`); // 1900
console.log(`Gadget revenue: ${sheet.getNumber("D3")}`); // 1080
console.log(`Total: ${sheet.getNumber("D4")}`); // 2980
console.log(`Tax: ${sheet.getNumber("D5")}`); // 298
console.log(`Grand total: ${sheet.getNumber("D6")}`); // 3278
console.log(`Verdict: ${sheet.getString("A4")}`); // strong quarter
