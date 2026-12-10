/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Round-trip properties (fast-check, fixed seeds; scale run
 * counts with CALCFORGE_FUZZ_SCALE, see arbitraries.ts):
 *
 * - workbookToXlsx -> workbookFromXlsx preserves every cell
 *   value (formulas recompute identically; formula text may
 *   differ in _xlfn spelling only).
 * - workbookToXlsx is deterministic: writing the same workbook
 *   twice yields identical bytes.
 */
import fc from "fast-check";
import { describe, it } from "vitest";
import { Workbook, workbookFromXlsx, workbookToXlsx, type CellValue } from "calcforge";
import {
  fuzzRuns,
  GRID_COLS,
  GRID_ROWS,
  SHEETS,
  workbookSpecArb,
  type WorkbookSpec,
} from "./arbitraries";

const FIXED_NOW = new Date("2026-12-10T05:00:00Z");

function buildWorkbook(spec: WorkbookSpec, withLayout: boolean): Workbook {
  const wb = new Workbook({ now: () => FIXED_NOW, random: () => 0.5 });
  wb.addSheet("Sheet2");
  wb.addSheet("My Sheet");
  for (const [sheet, cells] of spec) {
    for (const [address, cell] of cells) {
      if (cell.kind === "formula") wb.setFormula(sheet, address, cell.text);
      else wb.setCell(sheet, address, cell.value);
    }
  }
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Amount");
  wb.addTable("Sheet1", "Sales", "A1:C5", { headerRow: true, totalsRow: true });
  wb.defineName("Rate", 0.1);
  wb.defineName("Tax", 0.2);
  wb.defineLambda("FACT", "LAMBDA(n,IF(n<=1,1,n*FACT(n-1)))");
  if (withLayout) {
    wb.setCell("Sheet2", "A9", "merged");
    wb.merge("Sheet2", "A9:B9");
    wb.setNumberFormat("Sheet1", "C2", "#,##0.00");
    wb.freezePanes("Sheet1", "B2");
    wb.setColumnWidth("Sheet1", 2, 18);
    wb.setRowHeight("Sheet1", 3, 30);
  }
  return wb;
}

function valuesEqual(a: CellValue, b: CellValue): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case "empty":
      return true;
    case "number":
      return b.kind === "number" && (Object.is(a.value, b.value) || a.value === b.value);
    case "string":
      return b.kind === "string" && a.value === b.value;
    case "boolean":
      return b.kind === "boolean" && a.value === b.value;
    case "error":
      return b.kind === "error" && a.code === b.code;
  }
}

describe("fuzz: xlsx round-trips", () => {
  it("write -> read preserves every cell value", { timeout: 180_000 }, () => {
    fc.assert(
      fc.property(workbookSpecArb, fc.boolean(), (spec, withLayout) => {
        const original = buildWorkbook(spec, withLayout);
        original.recalculate();
        const bytes = workbookToXlsx(original);
        const reloaded = workbookFromXlsx(bytes, {
          now: () => FIXED_NOW,
          random: () => 0.5,
        });
        reloaded.recalculate();
        for (const sheet of SHEETS) {
          for (const col of GRID_COLS) {
            for (let row = 1; row <= GRID_ROWS + 2; row += 1) {
              const address = `${col}${row}`;
              const before = original.getValue(sheet, address);
              const after = reloaded.getValue(sheet, address);
              if (!valuesEqual(before, after)) {
                throw new Error(
                  `round-trip mismatch at ${sheet}!${address}: before=${JSON.stringify(before)} after=${JSON.stringify(after)}`,
                );
              }
            }
          }
        }
        if (withLayout) {
          const format = reloaded.getNumberFormat("Sheet1", "C2");
          if (format !== "#,##0.00") {
            throw new Error(`number format lost: ${String(format)}`);
          }
        }
      }),
      { seed: 20261240, numRuns: fuzzRuns(100) },
    );
  });

  it("writing the same workbook twice yields identical bytes", { timeout: 120_000 }, () => {
    fc.assert(
      fc.property(workbookSpecArb, (spec) => {
        const wb = buildWorkbook(spec, false);
        wb.recalculate();
        const first = workbookToXlsx(wb);
        const second = workbookToXlsx(wb);
        if (first.length !== second.length || first.some((byte, i) => byte !== second[i])) {
          throw new Error("workbookToXlsx is not deterministic");
        }
      }),
      { seed: 20261241, numRuns: fuzzRuns(60) },
    );
  });
});
