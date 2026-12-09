/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: load an XLSX workbook, recalculate it, and compare against
// the cached values stored in the file.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { readXlsx, workbookFromXlsx } from "../src/index.js";
import { check, printWhenMain } from "./check.js";

export function run(path = join(__dirname, "..", "tests", "corpus", "math.xlsx")): string[] {
  const data = new Uint8Array(readFileSync(path));

  const parsed = readXlsx(data);
  const wb = workbookFromXlsx(data);
  wb.recalculate();

  let checked = 0;
  let mismatches = 0;
  for (const cell of parsed.cells) {
    if (!cell.formula) continue;
    checked += 1;
    const actual = wb.getValue(cell.sheet, cell.address);
    const same =
      actual.kind === cell.cached.kind &&
      (actual.kind !== "number" ||
        Math.abs(actual.value - (cell.cached as { value: number }).value) < 1e-9);
    if (!same) mismatches += 1;
  }
  check(mismatches, 0, "xlsx mismatches");

  return [
    `Sheets: ${parsed.sheets.join(", ")}`,
    `Cells: ${parsed.cells.length}`,
    `Formula cells checked: ${checked}, mismatches: ${mismatches}`,
  ];
}

printWhenMain(run(), import.meta.url);
