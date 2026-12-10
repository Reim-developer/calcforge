/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: the intersection (space) and union (comma in
// parentheses) reference operators, with INDEX area selection over
// a union.
import { Workbook } from "calcforge";

const wb = new Workbook();
const s = wb.sheet("Sheet1");

// Quarterly figures: rows are products, columns are quarters.
s.setCell("A1", 10);
s.setCell("B1", 20);
s.setCell("C1", 30);
s.setCell("A2", 40);
s.setCell("B2", 50);
s.setCell("C2", 60);

// Intersection: product row 2 restricted to quarter columns B:C.
s.setFormula("E1", "SUM(A2:C2 B1:C2)");
// Union: quarter A and quarter C across both products.
s.setFormula("E2", "SUM((A1:A2,C1:C2))");
// INDEX picks one area of the union, then one cell inside it.
s.setFormula("E3", "INDEX((A1:A2,C1:C2),2,1,2)");
// An empty intersection is #NULL!.
s.setFormula("E4", "A1:A2 B1:B2");
// An intersection spills like any other range result.
s.setFormula("E6", "A1:C2 B1:B2");

console.log(`Intersection SUM: ${s.getNumber("E1")}`); // 110
console.log(`Union SUM: ${s.getNumber("E2")}`); // 140
console.log(`INDEX area 2: ${s.getNumber("E3")}`); // 60
const empty = s.getValue("E4");
console.log(`Empty intersection: ${empty.kind === "error" ? empty.code : empty.kind}`); // #NULL!
console.log(`Spilled intersection: ${s.getNumber("E6")}, ${s.getNumber("E7")}`); // 20, 50
