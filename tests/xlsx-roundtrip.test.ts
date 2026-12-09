/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * XLSX round-trip gate: load -> write -> load must preserve values,
 * formulas, number formats, tables, and defined names; writing the
 * same workbook twice must produce identical bytes.
 */
import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import {
  Workbook,
  workbookFromXlsx,
  workbookToXlsx,
  type CellValue,
  type WorkbookSnapshot,
} from "calcforge";

const CORPUS_DIR = join(__dirname, "corpus");

function cellMap(
  snapshot: WorkbookSnapshot,
): Map<string, { value: CellValue; formula: string | undefined; format: string | undefined }> {
  const map = new Map<
    string,
    { value: CellValue; formula: string | undefined; format: string | undefined }
  >();
  for (const sheet of snapshot.sheets) {
    for (const cell of sheet.cells) {
      map.set(`${sheet.name}!${cell.address}`, {
        value: cell.value,
        formula: cell.formula,
        format: cell.numberFormat,
      });
    }
  }
  return map;
}

function expectRoundTrip(wb: Workbook): void {
  wb.recalculate();
  const before = wb.snapshot();
  const bytes = workbookToXlsx(wb);
  const restored = workbookFromXlsx(bytes);
  restored.recalculate();
  const after = restored.snapshot();

  const beforeCells = cellMap(before);
  const afterCells = cellMap(after);
  const problems: string[] = [];
  for (const [key, cell] of beforeCells) {
    const other = afterCells.get(key);
    if (!other) {
      problems.push(`${key}: missing after round-trip`);
      continue;
    }
    if (JSON.stringify(cell.value) !== JSON.stringify(other.value)) {
      problems.push(
        `${key}: value ${JSON.stringify(cell.value)} -> ${JSON.stringify(other.value)}`,
      );
    }
    if ((cell.formula === undefined) !== (other.formula === undefined)) {
      problems.push(`${key}: formula presence changed`);
    }
    if (cell.format !== other.format) {
      problems.push(`${key}: format ${cell.format} -> ${other.format}`);
    }
  }
  for (const key of afterCells.keys()) {
    if (!beforeCells.has(key)) problems.push(`${key}: appeared after round-trip`);
  }
  expect(problems).toEqual([]);
  expect(after.tables).toEqual(before.tables);
  expect(after.definedNames.map((d) => d.name).sort()).toEqual(
    before.definedNames.map((d) => d.name).sort(),
  );
}

describe("xlsx round-trip", () => {
  const files = readdirSync(CORPUS_DIR).filter((f) => f.endsWith(".xlsx"));
  for (const file of files) {
    it(`${file}: write -> load preserves cells, tables, and names`, () => {
      const bytes = readFileSync(join(CORPUS_DIR, file));
      expectRoundTrip(workbookFromXlsx(bytes));
    });
  }

  it("writing the same workbook twice gives identical bytes", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "x");
    s.setFormula("A2", "=SUM(A1:A1)");
    const a = workbookToXlsx(wb);
    const b = workbookToXlsx(wb);
    expect(Buffer.from(a).equals(Buffer.from(b))).toBe(true);
  });

  it("dates round-trip as serials with their number format", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 46037);
    s.setNumberFormat("A1", "yyyy-mm-dd");
    s.setFormula("A2", "=A1+1");
    s.setNumberFormat("A2", "yyyy-mm-dd");
    expectRoundTrip(wb);
  });
});
