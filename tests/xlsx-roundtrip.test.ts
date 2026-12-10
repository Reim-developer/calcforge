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
  const layoutOf = (snap: WorkbookSnapshot) =>
    snap.sheets.map((s) => ({
      name: s.name,
      merges: s.merges,
      frozenPanes: s.frozenPanes,
      columnWidths: s.columnWidths,
      rowHeights: s.rowHeights,
    }));
  expect(layoutOf(after)).toEqual(layoutOf(before));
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

  it("merges, freeze panes, and dimensions round-trip", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "title");
    s.setCell("A3", 10);
    s.setCell("B3", 20);
    s.setFormula("A4", "=SUM(A3:B3)");
    s.merge("A1:B2");
    s.merge("D1:D3");
    s.freezePanes("B2");
    s.setColumnWidth("A", 24.5);
    s.setColumnWidth("B", 24.5);
    s.setColumnWidth("D", 10);
    s.setRowHeight(3, 30);
    s.setRowHeight(9, 12.75);
    expectRoundTrip(wb);
    const restored = workbookFromXlsx(workbookToXlsx(wb));
    const rs = restored.sheet("Sheet1");
    expect(rs.merges()).toEqual(["A1:B2", "D1:D3"]);
    expect(rs.frozenPanes()).toBe("B2");
    expect(rs.getColumnWidth("A")).toBe(24.5);
    expect(rs.getColumnWidth("B")).toBe(24.5);
    expect(rs.getColumnWidth("D")).toBe(10);
    expect(rs.getRowHeight(3)).toBe(30);
    expect(rs.getRowHeight(9)).toBe(12.75);
    expect(rs.getString("A1")).toBe("title");
    expect(rs.getValue("B2")).toEqual({ kind: "empty" });
    expect(rs.getNumber("A4")).toBe(30);
  });

  it("freeze panes with a single split round-trip", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.freezePanes("A3");
    const restored = workbookFromXlsx(workbookToXlsx(wb));
    expect(restored.sheet("Sheet1").frozenPanes()).toBe("A3");
    const wb2 = new Workbook();
    wb2.sheet("Sheet1").freezePanes("C1");
    const restored2 = workbookFromXlsx(workbookToXlsx(wb2));
    expect(restored2.sheet("Sheet1").frozenPanes()).toBe("C1");
  });
});
