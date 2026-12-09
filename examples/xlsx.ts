/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Example: load an XLSX workbook, recalculate it, and compare against
// the cached values stored in the file.
// Run with: npx tsx examples/xlsx.ts [path-to-file.xlsx]
import { readFileSync } from "node:fs";
import { readXlsx, workbookFromXlsx } from "../src/index.js";

const path = process.argv[2] ?? "tests/corpus/math.xlsx";
const data = new Uint8Array(readFileSync(path));

const parsed = readXlsx(data);
console.log(`Sheets: ${parsed.sheets.join(", ")}`);
console.log(`Cells: ${parsed.cells.length}`);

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
console.log(`Formula cells checked: ${checked}, mismatches: ${mismatches}`);
