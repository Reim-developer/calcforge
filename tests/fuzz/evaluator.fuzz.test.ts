/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Evaluator properties (fast-check, fixed seeds; scale run
 * counts with CALCFORGE_FUZZ_SCALE, see arbitraries.ts):
 *
 * - Generated workbooks always evaluate to CellValues: getValue
 *   and recalculate never throw and never hang, including
 *   self-referential formulas (cycles resolve to #CYCLE!).
 * - Recalculation consistency: incremental recalculation after
 *   random edits equals a from-scratch rebuild of the final
 *   workbook, cell by cell. The grammar reaches spills, tables,
 *   lambdas, and volatile functions (fixed injected clock).
 * - Resource bounds: huge array constructions and concatenation
 *   growth return cap errors instead of exhausting memory
 *   (regression 034).
 */
import fc from "fast-check";
import { describe, it } from "vitest";
import { Workbook, type CellValue } from "calcforge";
import {
  addressArb,
  cellSpecArb,
  fuzzRuns,
  GRID_COLS,
  GRID_ROWS,
  SHEETS,
  workbookSpecArb,
  type CellSpec,
  type WorkbookSpec,
} from "./arbitraries";

const FIXED_NOW = new Date("2026-12-10T05:00:00Z");

function seededRandom(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state * 1664525 + 1013904223) >>> 0;
    return state / 0x100000000;
  };
}

function applyCell(wb: Workbook, sheet: string, address: string, cell: CellSpec): void {
  if (cell.kind === "formula") wb.setFormula(sheet, address, cell.text);
  else wb.setCell(sheet, address, cell.value);
}

/** Build a workbook from a spec, with the Sales table and names. */
function buildWorkbook(spec: WorkbookSpec): Workbook {
  const wb = new Workbook({ now: () => FIXED_NOW, random: seededRandom(42) });
  wb.addSheet("Sheet2");
  wb.addSheet("My Sheet");
  for (const [sheet, cells] of spec) {
    for (const [address, cell] of cells) applyCell(wb, sheet, address, cell);
  }
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Amount");
  wb.addTable("Sheet1", "Sales", "A1:C5", { headerRow: true, totalsRow: true });
  wb.defineName("Rate", 0.1);
  wb.defineName("Tax", 0.2);
  wb.defineLambda("FACT", "LAMBDA(n,IF(n<=1,1,n*FACT(n-1)))");
  return wb;
}

function readGrid(wb: Workbook): Map<string, CellValue> {
  const values = new Map<string, CellValue>();
  for (const sheet of SHEETS) {
    for (const col of GRID_COLS) {
      for (let row = 1; row <= GRID_ROWS + 2; row += 1) {
        values.set(`${sheet}!${col}${row}`, wb.getValue(sheet, `${col}${row}`));
      }
    }
  }
  return values;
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

describe("fuzz: evaluator", () => {
  it("generated workbooks always yield CellValues, never throw", { timeout: 180_000 }, () => {
    fc.assert(
      fc.property(workbookSpecArb, (spec) => {
        const wb = buildWorkbook(spec);
        wb.recalculate();
        const kinds: ReadonlySet<string> = new Set([
          "empty",
          "number",
          "string",
          "boolean",
          "error",
        ]);
        for (const value of readGrid(wb).values()) {
          if (!kinds.has(value.kind)) {
            throw new Error(`unexpected cell value kind: ${JSON.stringify(value)}`);
          }
        }
      }),
      { seed: 20261220, numRuns: fuzzRuns(200) },
    );
  });

  it("incremental recalculation equals a from-scratch rebuild", { timeout: 180_000 }, () => {
    // Edits exclude the Sales header row (a header edit renames a
    // table column) and the expansion zone below the table (a
    // write there inserts a data row and grows the table): a
    // rebuild registering the table over final cells cannot
    // reproduce either by construction.
    const editArb = fc
      .tuple(fc.constantFrom(...SHEETS), addressArb, cellSpecArb)
      .filter(([sheet, address]) => {
        if (sheet !== "Sheet1") return true;
        if (["A1", "B1", "C1"].includes(address)) return false;
        const row = Number(address.slice(1));
        const col = address.charCodeAt(0) - 64;
        return !(col <= 3 && row >= 6);
      });
    fc.assert(
      fc.property(
        workbookSpecArb,
        fc.array(editArb, { minLength: 1, maxLength: 12 }),
        (spec, edits) => {
          const incremental = buildWorkbook(spec);
          incremental.recalculate();
          const finalSpec = new Map<string, Map<string, CellSpec>>();
          for (const [sheet, cells] of spec) finalSpec.set(sheet, new Map(cells));
          for (const [sheet, address, cell] of edits) {
            applyCell(incremental, sheet, address, cell);
            finalSpec.get(sheet)?.set(address, cell);
            // Read one cell mid-edit-sequence to force lazy paths.
            incremental.getValue(sheet, address);
          }
          incremental.recalculate();
          const rebuilt = buildWorkbook(finalSpec);
          rebuilt.recalculate();
          const expected = readGrid(rebuilt);
          for (const [key, value] of readGrid(incremental)) {
            const other = expected.get(key);
            if (!other || !valuesEqual(value, other)) {
              throw new Error(
                `recalc mismatch at ${key}: incremental=${JSON.stringify(value)} rebuilt=${JSON.stringify(other)}`,
              );
            }
          }
        },
      ),
      { seed: 20261221, numRuns: fuzzRuns(150) },
    );
  });

  it("resource-bound formulas return cap errors, never hang or throw", { timeout: 120_000 }, () => {
    fc.assert(
      fc.property(
        fc.oneof(
          // Sizes start beyond the 8,388,608-cell cap: the
          // property exercises cap errors, and a just-under-cap
          // spill would spend seconds claiming millions of
          // cells per run.
          fc.integer({ min: 8_388_609, max: 1_000_000_000_000 }).map((n) => `SEQUENCE(${n})`),
          fc
            .tuple(
              fc.integer({ min: 3_000, max: 1_000_000 }),
              fc.integer({ min: 3_000, max: 1_000_000 }),
            )
            .map(([r, c]) => `MAKEARRAY(${r},${c},LAMBDA(r,c,1))`),
          fc.integer({ min: 12, max: 40 }).map((k) => {
            const bindings = ['s_0,"0123456789"'];
            for (let i = 1; i <= k; i += 1) bindings.push(`s_${i},s_${i - 1}&s_${i - 1}`);
            return `LET(${bindings.join(",")},LEN(s_${k}))`;
          }),
          fc.integer({ min: 1_000, max: 100_000 }).map((n) => `TEXTSPLIT(REPT("a,",${n}),",")`),
          fc
            .integer({ min: 1_000_000, max: 1_000_000_000 })
            .map((n) => `SUM(A1:XFD${n > 1_048_576 ? 1_048_576 : n})`),
        ),
        (formula) => {
          const wb = new Workbook();
          wb.setFormula("Sheet1", "A1", formula);
          const value = wb.getValue("Sheet1", "A1");
          // Any CellValue is acceptable here (a spill anchor reads
          // as its top-left value); the failure modes are throwing
          // and hanging. Exact cap errors are pinned in
          // regression 034.
          const kinds: ReadonlySet<string> = new Set([
            "empty",
            "number",
            "string",
            "boolean",
            "error",
          ]);
          if (!kinds.has(value.kind)) {
            throw new Error(`unexpected result for ${formula}: ${JSON.stringify(value)}`);
          }
        },
      ),
      { seed: 20261222, numRuns: fuzzRuns(24) },
    );
  });
});
