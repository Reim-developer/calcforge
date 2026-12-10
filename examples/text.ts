/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: text functions and number formatting with TEXT.
import { Workbook } from "calcforge";

const wb = new Workbook();
const s = wb.sheet("Sheet1");

s.setCell("A1", "Hello World");
s.setFormula("B1", "UPPER(A1)");
s.setFormula("B2", "MID(A1,7,5)");
s.setFormula("B3", 'TEXTJOIN("-",TRUE,"a","","b")');
s.setFormula("B4", 'SUBSTITUTE(A1,"World","calcforge")');
s.setFormula("B5", 'TEXT(1234.5,"#,##0.00")');
s.setFormula("B6", 'TEXT(0.5,"0%")');
s.setFormula("B7", "LEN(A1)");
s.setFormula("B8", 'TEXTSPLIT("red,green,blue",",")');
s.setFormula("B9", 'TEXTBEFORE("report-2026-final","-",-1)');
s.setFormula("B10", 'TEXTAFTER("report-2026-final","-",-1)');

console.log(`UPPER: ${s.getString("B1")}`); // HELLO WORLD
console.log(`MID: ${s.getString("B2")}`); // World
console.log(`TEXTJOIN: ${s.getString("B3")}`); // a-b
console.log(`SUBSTITUTE: ${s.getString("B4")}`); // Hello calcforge
console.log(`TEXT: ${s.getString("B5")}`); // 1,234.50
console.log(`TEXT percent: ${s.getString("B6")}`); // 50%
console.log(`LEN: ${s.getNumber("B7")}`); // 11
console.log(`TEXTSPLIT: ${s.getString("B8")}, ${s.getString("C8")}, ${s.getString("D8")}`); // red, green, blue
console.log(`TEXTBEFORE: ${s.getString("B9")}`); // report-2026
console.log(`TEXTAFTER: ${s.getString("B10")}`); // final
