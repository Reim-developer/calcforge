/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: lookup and criteria functions over a small table, plus a
// custom function registered through the typed registry.
// Run with: npx tsx examples/lookup-and-custom-functions.ts
import { defaultRegistry, defineFunction, num, Workbook } from "../src/index.js";

const registry = defaultRegistry().register(
  defineFunction({
    name: "DISCOUNT",
    args: ["number", "number"] as const,
    impl: (_ctx, price, rate) => num(price * (1 - rate)),
  }),
);

const wb = new Workbook({ functions: registry });
const sheet = wb.sheet("Sheet1");

sheet.setCell("A1", "apple");
sheet.setCell("B1", 10);
sheet.setCell("A2", "banana");
sheet.setCell("B2", 20);
sheet.setCell("A3", "cherry");
sheet.setCell("B3", 30);

sheet.setFormula("D1", 'VLOOKUP("banana",A1:B3,2,FALSE)');
sheet.setFormula("D2", 'XLOOKUP("cherry",A1:A3,B1:B3)');
sheet.setFormula("D3", 'COUNTIF(B1:B3,">15")');
sheet.setFormula("D4", 'SUMIF(B1:B3,">15")');
sheet.setFormula("D5", "DISCOUNT(D4,0.1)");
sheet.setFormula("D6", 'IFERROR(VLOOKUP("fig",A1:B3,2,FALSE),"not stocked")');

console.log("banana price:", sheet.getNumber("D1"));
console.log("cherry price:", sheet.getNumber("D2"));
console.log("items over 15:", sheet.getNumber("D3"));
console.log("sum over 15:", sheet.getNumber("D4"));
console.log("discounted:", sheet.getNumber("D5"));
console.log("fig lookup:", sheet.getString("D6"));
