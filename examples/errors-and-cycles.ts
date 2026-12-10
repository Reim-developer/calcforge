/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: errors are values; cycles produce #CYCLE! and never hang.
import { Workbook } from "calcforge";

const wb = new Workbook();
const s = wb.sheet("Sheet1");

s.setFormula("A1", "1/0");
s.setFormula("A2", 'IFERROR(A1,"caught")');
s.setFormula("A3", "SQRT(-1)");
s.setFormula("A4", "NOSUCHFN(1)");
s.setFormula("B1", "B2+1");
s.setFormula("B2", "B1+1");
s.setFormula("C1", "ISERROR(A1)");

// Errors come back as values, so callers branch on them directly.
console.log(`1/0: ${JSON.stringify(s.getValue("A1"))}`); // {"kind":"error","code":"#DIV/0!"}
console.log(`IFERROR: ${s.getString("A2")}`); // caught
console.log(`SQRT(-1): ${JSON.stringify(s.getValue("A3"))}`); // {"kind":"error","code":"#NUM!"}
console.log(`NOSUCHFN(1): ${JSON.stringify(s.getValue("A4"))}`); // {"kind":"error","code":"#NAME?"}
console.log(`Cycle B1: ${JSON.stringify(s.getValue("B1"))}`); // {"kind":"error","code":"#CYCLE!"}
console.log(`Cycle B2: ${JSON.stringify(s.getValue("B2"))}`); // {"kind":"error","code":"#CYCLE!"}
console.log(`ISERROR(A1): ${s.getBoolean("C1")}`); // true

// Replacing one side of the cycle with a constant resolves both cells.
s.setCell("B2", 5);
console.log(`After breaking the cycle, B1: ${s.getNumber("B1")}`); // 6
