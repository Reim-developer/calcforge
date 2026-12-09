/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: Excel 1900 date serials, including the fictitious
// 1900-02-29, and date arithmetic.
import { Workbook } from "../src/index.js";
import { check, printWhenMain } from "./check.js";

export function run(): string[] {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");

  s.setFormula("A1", "DATE(2024,1,15)");
  s.setFormula("A2", "YEAR(A1)");
  s.setFormula("A3", "MONTH(A1)");
  s.setFormula("A4", "DAY(A1)");
  s.setFormula("A5", "DATE(1900,2,29)");
  s.setFormula("A6", "DATE(1900,3,1)");
  s.setFormula("A7", "EDATE(DATE(2024,1,31),1)");
  s.setFormula("A8", "EOMONTH(DATE(2024,2,10),0)");
  s.setFormula("A9", 'DATEDIF(DATE(2020,1,1),DATE(2024,1,1),"Y")');
  s.setFormula("A10", 'TEXT(A1,"yyyy-mm-dd")');

  check(s.getNumber("A1"), 45306, "serial 2024-01-15");
  check(s.getNumber("A2"), 2024, "year");
  check(s.getNumber("A3"), 1, "month");
  check(s.getNumber("A4"), 15, "day");
  check(s.getNumber("A5"), 60, "fictitious 1900-02-29");
  check(s.getNumber("A6"), 61, "1900-03-01");
  check(s.getNumber("A9"), 4, "datedif years");
  check(s.getString("A10"), "2024-01-15", "text format");

  return [
    `2024-01-15 serial: ${s.getNumber("A1")}`,
    `1900-02-29 serial: ${s.getNumber("A5")}`,
    `EDATE +1 month: ${s.getNumber("A7")}`,
    `EOMONTH Feb 2024: ${s.getNumber("A8")}`,
    `Formatted: ${s.getString("A10")}`,
  ];
}

printWhenMain(run(), import.meta.url);
