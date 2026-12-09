/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: dynamic arrays. A formula whose result is an array spills
// into the adjacent empty cells; the spill-range operator (D1#)
// refers to the whole spill. Blocking a spill cell yields #SPILL!
import { Workbook } from "calcforge";
import { check, printWhenMain } from "./check";

export function run(): string[] {
  const lines: string[] = [];
  const wb = new Workbook();
  const sheet = wb.sheet("Sales");

  sheet.setCell("A1", "Widget");
  sheet.setCell("A2", "Gadget");
  sheet.setCell("A3", "Gizmo");
  sheet.setCell("B1", 120);
  sheet.setCell("B2", 45);
  sheet.setCell("B3", 80);

  // Products with at least 80 units, sorted by units descending.
  sheet.setFormula("D1", "SORT(FILTER(A1:B3,B1:B3>=80),2,-1)");
  lines.push(`Top product: ${sheet.getString("D1")}`);
  lines.push(`Runner-up: ${sheet.getString("D2")}`);
  check(sheet.getString("D1"), "Widget", "D1 is Widget");
  check(sheet.getNumber("E1"), 120, "E1 is 120");

  // The spill reference tracks the spill as inputs change. INDEX with
  // a zero row returns the whole units column of the spill range.
  sheet.setFormula("D4", "SUM(INDEX(D1#,0,2))");
  lines.push(`Units in spill: ${sheet.getNumber("D4")}`);
  check(sheet.getNumber("D4"), 200, "spill sum is 200");
  sheet.setCell("B2", 200);
  lines.push(`After Gadget sells 200: ${sheet.getNumber("D4")}`);
  check(sheet.getNumber("D4"), 400, "spill sum tracks resize");
  check(sheet.getString("D1"), "Gadget", "Gadget now leads");

  // Writing into a spilled cell obstructs the spill.
  sheet.setCell("E2", 0);
  const blocked = sheet.getValue("D1");
  lines.push(`Blocked spill: ${blocked.kind === "error" ? blocked.code : blocked.kind}`);
  check(blocked.kind === "error" && blocked.code === "#SPILL!", true, "spill is blocked");
  sheet.setCell("E2", null);
  lines.push(`Recovered: ${sheet.getString("D1")}`);
  check(sheet.getString("D1"), "Gadget", "spill recovers");

  return lines;
}

printWhenMain(run(), import.meta.url);
