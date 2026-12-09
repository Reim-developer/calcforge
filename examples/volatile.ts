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
import { check, printWhenMain } from "./check";

export function run(): string[] {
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

  check(s.getNumber("C2"), 9.5, "hour of day at 09:30");
  check(s.getNumber("C3"), 0.42, "injected random");
  check(s.getNumber("C4"), 20, "INDIRECT reads A2");
  check(s.getNumber("C5"), 60, "OFFSET range sums");
  check(s.getNumber("C6"), 40, "dependent of INDIRECT");

  // Re-pointing the text cell moves the dependency: the INDIRECT
  // cell and its dependent follow.
  s.setCell("B1", "A3");
  check(s.getNumber("C4"), 30, "INDIRECT re-targeted to A3");
  check(s.getNumber("C6"), 60, "dependent followed");

  // Volatile cells and their dependents refresh on recalculate.
  now = new Date(2026, 11, 10, 18, 0, 0);
  wb.recalculate();
  check(s.getNumber("C2"), 18, "hour of day at 18:00");

  return [
    `Hour at 09:30: 9.5`,
    `INDIRECT(B1) after re-target: ${s.getNumber("C4")}`,
    `SUM(OFFSET(A1,0,0,3)): ${s.getNumber("C5")}`,
    `Hour at 18:00: ${s.getNumber("C2")}`,
  ];
}

printWhenMain(run(), import.meta.url);
