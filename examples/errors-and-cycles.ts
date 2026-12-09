/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: errors are values; cycles produce #CYCLE! and never hang.
import { Workbook } from "../src/index.js";
import { check, printWhenMain } from "./check.js";

export function run(): string[] {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");

  s.setFormula("A1", "1/0");
  s.setFormula("A2", 'IFERROR(A1,"caught")');
  s.setFormula("A3", "SQRT(-1)");
  s.setFormula("A4", "NOSUCHFN(1)");
  s.setFormula("B1", "B2+1");
  s.setFormula("B2", "B1+1");
  s.setFormula("C1", "ISERROR(A1)");

  check(s.getValue("A1"), { kind: "error", code: "#DIV/0!" }, "div0");
  check(s.getString("A2"), "caught", "iferror");
  check(s.getValue("A3"), { kind: "error", code: "#NUM!" }, "sqrt");
  check(s.getValue("A4"), { kind: "error", code: "#NAME?" }, "unknown function");
  check(s.getValue("B1"), { kind: "error", code: "#CYCLE!" }, "cycle b1");
  check(s.getValue("B2"), { kind: "error", code: "#CYCLE!" }, "cycle b2");
  check(s.getBoolean("C1"), true, "iserror");

  s.setCell("B2", 5);
  check(s.getNumber("B1"), 6, "cycle broken");

  return [
    `1/0: ${JSON.stringify(s.getValue("A1"))}`,
    `IFERROR: ${s.getString("A2")}`,
    `SQRT(-1): ${JSON.stringify(s.getValue("A3"))}`,
    `After breaking the cycle, B1: ${s.getNumber("B1")}`,
  ];
}

printWhenMain(run(), import.meta.url);
