/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: criteria functions and modern lookup (XLOOKUP, XMATCH).
import { Workbook } from "calcforge";
import { check, printWhenMain } from "./check";

export function run(): string[] {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");

  const regions = ["North", "South", "North", "East", "South"];
  const amounts = [120, 80, 200, 50, 150];
  regions.forEach((r, i) => s.setCell(`A${i + 1}`, r));
  amounts.forEach((a, i) => s.setCell(`B${i + 1}`, a));

  s.setFormula("D1", 'SUMIF(A1:A5,"North",B1:B5)');
  s.setFormula("D2", 'COUNTIFS(A1:A5,"S*",B1:B5,">100")');
  s.setFormula("D3", 'MAXIFS(B1:B5,A1:A5,"South")');
  s.setFormula("D4", 'AVERAGEIFS(B1:B5,A1:A5,"North",B1:B5,">150")');
  s.setFormula("D5", 'COUNTIF(A1:A5,"<>North")');

  check(s.getNumber("D1"), 320, "sumif");
  check(s.getNumber("D2"), 1, "countifs wildcard and comparison");
  check(s.getNumber("D3"), 150, "maxifs");
  check(s.getNumber("D4"), 200, "averageifs");
  check(s.getNumber("D5"), 3, "countif not-equal");

  // XLOOKUP with approximate matching and a multi-column return.
  const tiers = [0, 100, 250, 500];
  const labels = ["basic", "plus", "pro", "max"];
  tiers.forEach((t, i) => s.setCell(`A${i + 8}`, t));
  labels.forEach((l, i) => s.setCell(`B${i + 8}`, l));
  s.setFormula("D8", 'XLOOKUP(320,A8:A11,B8:B11,"none",-1)');
  s.setFormula("D9", "XMATCH(250,A8:A11)");
  s.setFormula("D10", 'XLOOKUP("pro",B8:B11,A8:B11)');

  check(s.getString("D8"), "pro", "xlookup next-smaller");
  check(s.getNumber("D9"), 3, "xmatch position");
  check(s.getNumber("D10"), 250, "xlookup multi-column first");
  check(s.getString("E10"), "pro", "xlookup multi-column spill");

  return [
    `SUMIF North: ${s.getNumber("D1")}`,
    `COUNTIFS S* over 100: ${s.getNumber("D2")}`,
    `MAXIFS South: ${s.getNumber("D3")}`,
    `XLOOKUP tier for 320: ${s.getString("D8")}`,
    `XMATCH 250: ${s.getNumber("D9")}`,
  ];
}

printWhenMain(run(), import.meta.url);
