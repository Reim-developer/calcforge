/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: volatile functions (NOW, TODAY, RAND, INDIRECT, OFFSET)
// and the volatile recalculation policy. The clock and the random
// source are injected through WorkbookOptions, so every value here
// is deterministic.
import { Workbook } from "calcforge";

let now = new Date(2026, 11, 10, 9, 30, 0);
const wb = new Workbook({ now: () => now, random: () => 0.42 });
const s = wb.sheet("Sheet1");

s.setCell("A1", 10);
s.setCell("A2", 20);
s.setCell("A3", 30);
s.setCell("B1", "A2");

s.setFormula("C1", "TODAY()");
s.setFormula("C2", "ROUND((NOW()-TODAY())*24,2)");
s.setFormula("C3", "RAND()");
s.setFormula("C4", "INDIRECT(B1)");
s.setFormula("C5", "SUM(OFFSET(A1,0,0,3))");
s.setFormula("C6", "C4*2");

console.log(`Hour at 09:30: ${s.getNumber("C2")}`); // 9.5
console.log(`RAND: ${s.getNumber("C3")}`); // 0.42
console.log(`INDIRECT(B1): ${s.getNumber("C4")}`); // 20
console.log(`SUM(OFFSET(A1,0,0,3)): ${s.getNumber("C5")}`); // 60
console.log(`C4*2: ${s.getNumber("C6")}`); // 40

// Re-pointing the text cell moves the dependency: the INDIRECT
// cell and its dependent follow.
s.setCell("B1", "A3");
console.log(`INDIRECT(B1) after re-target: ${s.getNumber("C4")}`); // 30
console.log(`C4*2 after re-target: ${s.getNumber("C6")}`); // 60

// Volatile cells and their dependents refresh on recalculate.
now = new Date(2026, 11, 10, 18, 0, 0);
wb.recalculate();
console.log(`Hour at 18:00: ${s.getNumber("C2")}`); // 18
