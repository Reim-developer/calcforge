/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: LET and LAMBDA. LET names intermediate results so a
// formula reads top to bottom; LAMBDA defines reusable functions,
// including recursive ones through a defined name. MAP, REDUCE,
// SCAN, and BYROW apply a lambda across arrays.
import { Workbook } from "calcforge";

const wb = new Workbook();
const sheet = wb.sheet("Sales");

// Prices in A, quantities in B.
sheet.setCell("A1", 10);
sheet.setCell("A2", 20);
sheet.setCell("A3", 30);
sheet.setCell("B1", 2);
sheet.setCell("B2", 3);
sheet.setCell("B3", 4);

// LET: name the subtotal and the tax instead of repeating SUM.
sheet.setFormula("D1", "LET(subtotal,SUM(A1:A3),tax,subtotal*0.1,subtotal+tax)");
console.log(`Total with tax (LET): ${sheet.getNumber("D1")}`); // 66

// A named recursive lambda: FACTORIAL calls itself by name.
wb.defineLambda("FACTORIAL", "LAMBDA(n,IF(n<=1,1,n*FACTORIAL(n-1)))");
sheet.setFormula("D2", "FACTORIAL(6)");
console.log(`FACTORIAL(6): ${sheet.getNumber("D2")}`); // 720

// MAP squares each price; SUM totals the mapped array.
sheet.setFormula("D3", "SUM(MAP(A1:A3,LAMBDA(p,p*p)))");
console.log(`Sum of squares (MAP): ${sheet.getNumber("D3")}`); // 1400

// REDUCE folds the prices into a product.
sheet.setFormula("D4", "REDUCE(1,A1:A3,LAMBDA(acc,p,acc*p))");
console.log(`Product (REDUCE): ${sheet.getNumber("D4")}`); // 6000

// SCAN spills the running total after each price.
sheet.setFormula("D5", "SCAN(0,A1:A3,LAMBDA(acc,p,acc+p))");
console.log(
  `Running totals (SCAN): ${sheet.getNumber("D5")}, ${sheet.getNumber("D6")}, ${sheet.getNumber("D7")}`,
); // 10, 30, 60

// BYROW computes revenue per row: price times quantity.
sheet.setFormula("F1", "BYROW(A1:B3,LAMBDA(row,INDEX(row,1)*INDEX(row,2)))");
console.log(
  `Row revenues (BYROW): ${sheet.getNumber("F1")}, ${sheet.getNumber("F2")}, ${sheet.getNumber("F3")}`,
); // 20, 60, 120

// A lambda stored in a cell displays #CALC! until invoked; the
// cell reference followed by arguments calls it.
sheet.setFormula("H1", "LAMBDA(x,x*2)");
const lambdaCell = sheet.getValue("H1");
console.log(`Lambda cell value: ${lambdaCell.kind === "error" ? lambdaCell.code : "?"}`); // #CALC!
sheet.setFormula("H2", "H1(21)");
console.log(`Lambda cell H1(21): ${sheet.getNumber("H2")}`); // 42

// Optional parameters: [y] may be omitted; ISOMITTED detects it.
sheet.setFormula("H3", "LAMBDA(x,[y],IF(ISOMITTED(y),x*2,x+y))(5)");
console.log(`Optional param omitted: ${sheet.getNumber("H3")}`); // 10
sheet.setFormula("H4", "LAMBDA(x,[y],IF(ISOMITTED(y),x*2,x+y))(5,3)");
console.log(`Optional param given: ${sheet.getNumber("H4")}`); // 8
