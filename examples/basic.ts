/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: build a small sales model, recalculate after an input change,
// and read typed results. Run with: npx tsx examples/basic.ts
// (or compile the package and run against dist).
import { Workbook } from "../src/index.js";

const wb = new Workbook();
const sheet = wb.sheet("Sales");

// Inputs.
sheet.setCell("A1", "Product");
sheet.setCell("B1", "Units");
sheet.setCell("C1", "Price");
sheet.setCell("A2", "Widget");
sheet.setCell("B2", 120);
sheet.setCell("C2", 9.5);
sheet.setCell("A3", "Gadget");
sheet.setCell("B3", 45);
sheet.setCell("C3", 24);

// Formulas: revenue per row, total, tax, grand total.
sheet.setFormula("D2", "B2*C2");
sheet.setFormula("D3", "B3*C3");
sheet.setFormula("D4", "SUM(D2:D3)");
sheet.setFormula("D5", "ROUND(D4*0.1,2)");
sheet.setFormula("D6", "D4+D5");
sheet.setFormula("A4", 'IF(D4>2000,"strong quarter","soft quarter")');

console.log("Widget revenue:", sheet.getNumber("D2"));
console.log("Gadget revenue:", sheet.getNumber("D3"));
console.log("Total:", sheet.getNumber("D4"));
console.log("Tax:", sheet.getNumber("D5"));
console.log("Grand total:", sheet.getNumber("D6"));
console.log("Verdict:", sheet.getString("A4"));

// Change an input; dependents recalculate incrementally.
sheet.setCell("B2", 200);
console.log("After Widget units -> 200, grand total:", sheet.getNumber("D6"));
