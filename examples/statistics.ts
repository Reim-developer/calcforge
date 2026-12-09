/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: criteria-based aggregation and statistics.
import { Workbook } from "../src/index.js";
import { check, printWhenMain } from "./check.js";

export function run(): string[] {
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

  check(s.getNumber("B1"), 30, "average");
  check(s.getNumber("B2"), 30, "median");
  check(s.getNumber("B3"), 3, "countif");
  check(s.getNumber("B4"), 90, "sumifs");
  check(s.getNumber("B6"), 40, "large");

  return [
    `AVERAGE: ${s.getNumber("B1")}`,
    `MEDIAN: ${s.getNumber("B2")}`,
    `COUNTIF >25: ${s.getNumber("B3")}`,
    `SUMIFS 15..45: ${s.getNumber("B4")}`,
    `STDEV.P: ${s.getNumber("B5")}`,
  ];
}

printWhenMain(run(), import.meta.url);
