/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: criteria-based aggregation and statistics.
import { Workbook } from "calcforge";

const wb = new Workbook();
const s = wb.sheet("Sheet1");

const values = [10, 20, 30, 40, 50];
values.forEach((v, i) => s.setCell(`A${i + 1}`, v));

s.setFormula("B1", "AVERAGE(A1:A5)");
s.setFormula("B2", "MEDIAN(A1:A5)");
s.setFormula("B3", 'COUNTIF(A1:A5,">25")');
s.setFormula("B4", 'SUMIFS(A1:A5,A1:A5,">15",A1:A5,"<45")');
s.setFormula("B5", "STDEV.P(A1:A5)");
s.setFormula("B6", "LARGE(A1:A5,2)");

console.log(`AVERAGE: ${s.getNumber("B1")}`); // 30
console.log(`MEDIAN: ${s.getNumber("B2")}`); // 30
console.log(`COUNTIF >25: ${s.getNumber("B3")}`); // 3
console.log(`SUMIFS 15..45: ${s.getNumber("B4")}`); // 90
console.log(`STDEV.P: ${s.getNumber("B5")}`); // 14.142135623730951
console.log(`LARGE 2nd: ${s.getNumber("B6")}`); // 40
