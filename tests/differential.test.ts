/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Differential gate: every formula cell in tests/corpus/*.xlsx carries a
 * cached value computed by LibreOffice. calcforge must reproduce it.
 * Numbers compare with a relative tolerance of 1e-9 (absolute 1e-9 near
 * zero); text, booleans, and errors compare exactly.
 *
 * Divergences that are known LibreOffice-vs-Excel semantic differences
 * are listed in KNOWN_DIVERGENCES with a classification; anything else
 * fails the gate.
 */
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { readXlsx, Workbook, type CellValue } from "calcforge";

const CORPUS_DIR = join(__dirname, "corpus");

interface Divergence {
  readonly classification: string;
  readonly expected: string;
}

/**
 * Key: "<workbook>:<sheet>!<address>". `expected` is the value calcforge
 * produces (Excel semantics); LibreOffice's cached value differs for the
 * stated reason.
 */
const KNOWN_DIVERGENCES: Record<string, Divergence> = {
  // LibreOffice counts logical values inside SUM ranges; Excel ignores them.
  "coercion:Sheet1!B5": {
    classification: "oracle: LibreOffice SUM includes booleans in ranges; Excel ignores them",
    expected: "0",
  },
  // LibreOffice does not apply Excel's number < text < boolean ordering
  // when comparing against boolean operands.
  "coercion:Sheet1!B9": {
    classification: "oracle: LibreOffice text<boolean comparison differs from Excel ordering",
    expected: "TRUE",
  },
  "coercion:Sheet1!B10": {
    classification: "oracle: LibreOffice number<boolean comparison differs from Excel ordering",
    expected: "TRUE",
  },
  // LibreOffice's 1900 date system has no fictitious 1900-02-29 in DATE:
  // DATE(1900,2,29) rolls to 1900-03-01 and January/February 1900 serials
  // sit one above Excel's. Excel serials: 1900-02-28=59, 1900-02-29=60.
  "datetime:Sheet1!B5": {
    classification: "oracle: LibreOffice DATE(1900,2,29) rolls to Mar 1; Excel serial 60",
    expected: "60",
  },
  "datetime:Sheet1!B7": {
    classification: "oracle: LibreOffice 1900-02-28 serial is 60; Excel serial 59",
    expected: "59",
  },
  "datetime:Sheet1!B25": {
    classification:
      "oracle: LibreOffice WEEKDAY(1900-01-01)=2 (real Monday); Excel reports 1 in its fictitious calendar",
    expected: "1",
  },
  // LibreOffice TYPE(TRUE()) returns 1; Excel returns 4 for logicals.
  "errors:Sheet1!B11": {
    classification: "oracle: LibreOffice TYPE of TRUE() is 1; Excel is 4",
    expected: "4",
  },
  // LibreOffice MODE with no repeated value returns #VALUE!; Excel #N/A.
  "statistical:Sheet1!B22": {
    classification: "oracle: LibreOffice MODE no-repeat error is #VALUE!; Excel is #N/A",
    expected: "#N/A",
  },
  // LibreOffice exports circular references to XLSX as #VALUE! (its
  // Err:522 has no XLSX error code). calcforge reports #CYCLE!.
  "cycles:Sheet1!A1": {
    classification: "oracle: LibreOffice XLSX export maps circular reference to #VALUE!",
    expected: "#CYCLE!",
  },
  "cycles:Sheet1!A2": {
    classification: "oracle: LibreOffice XLSX export maps circular reference to #VALUE!",
    expected: "#CYCLE!",
  },
  "cycles:Sheet1!B1": {
    classification: "oracle: LibreOffice XLSX export maps circular reference to #VALUE!",
    expected: "#CYCLE!",
  },
  // LibreOffice 24.2 does not implement XLOOKUP; values follow Excel
  // semantics and are covered by unit tests.
  "lookup:Sheet1!A12": { classification: "oracle: LibreOffice 24.2 lacks XLOOKUP", expected: "10" },
  "lookup:Sheet1!A13": { classification: "oracle: LibreOffice 24.2 lacks XLOOKUP", expected: "-1" },
  // LibreOffice SQRT of a negative returns #VALUE!; Excel returns #NUM!.
  "math:Sheet1!B13": {
    classification: "oracle: LibreOffice SQRT(-1) is #VALUE!; Excel is #NUM!",
    expected: "#NUM!",
  },
  // Reference to a nonexistent sheet: Excel #REF!, LibreOffice #NAME?.
  "multisheet:Sheet1!A5": {
    classification: "oracle: LibreOffice missing-sheet error is #NAME?; Excel is #REF!",
    expected: "#REF!",
  },
  // An array constant spills in Excel dynamic arrays; B10 below holds a
  // formula, so the spill is blocked. LibreOffice applies legacy
  // implicit intersection and shows the top-left element.
  "nested:Sheet1!B9": {
    classification:
      "oracle: LibreOffice does not spill array constants; Excel spills and B10 obstructs",
    expected: "#SPILL!",
  },
};

function valuesMatch(actual: CellValue, expected: CellValue): boolean {
  if (actual.kind !== expected.kind) {
    // LibreOffice stores formula results that are empty strings as
    // empty cells in some cases.
    if (actual.kind === "string" && actual.value === "" && expected.kind === "empty") return true;
    if (expected.kind === "string" && expected.value === "" && actual.kind === "empty") return true;
    return false;
  }
  switch (actual.kind) {
    case "number": {
      const e = (expected as { value: number }).value;
      const diff = Math.abs(actual.value - e);
      return diff <= 1e-9 || diff <= Math.abs(e) * 1e-9;
    }
    case "string":
      return actual.value === (expected as { value: string }).value;
    case "boolean":
      return actual.value === (expected as { value: boolean }).value;
    case "error":
      return actual.code === (expected as { code: string }).code;
    case "empty":
      return true;
  }
}

function describeValue(v: CellValue): string {
  switch (v.kind) {
    case "number":
      return String(v.value);
    case "string":
      return JSON.stringify(v.value);
    case "boolean":
      return v.value ? "TRUE" : "FALSE";
    case "error":
      return v.code;
    case "empty":
      return "(empty)";
  }
}

const files = readdirSync(CORPUS_DIR).filter((f) => f.endsWith(".xlsx"));

describe("differential corpus (LibreOffice oracle)", () => {
  it("corpus is present", () => {
    expect(files.length).toBeGreaterThanOrEqual(10);
  });

  for (const file of files) {
    it(`${file}: all formula cells match cached values`, () => {
      const data = new Uint8Array(readFileSync(join(CORPUS_DIR, file)));
      const parsed = readXlsx(data);
      const wb = new Workbook();
      for (const name of parsed.sheets) wb.addSheet(name);
      for (const cell of parsed.cells) {
        if (cell.formula !== undefined && cell.formula !== "") {
          wb.setFormula(cell.sheet, cell.address, cell.formula);
        } else if (cell.cached.kind !== "empty") {
          wb.setCell(cell.sheet, cell.address, cell.cached);
        }
      }
      wb.recalculate();
      const failures: string[] = [];
      let checked = 0;
      for (const cell of parsed.cells) {
        if (cell.formula === undefined || cell.formula === "") continue;
        checked += 1;
        const actual = wb.getValue(cell.sheet, cell.address);
        if (!valuesMatch(actual, cell.cached)) {
          const key = `${file.replace(/\.xlsx$/, "")}:${cell.sheet}!${cell.address}`;
          const known = KNOWN_DIVERGENCES[key];
          if (known?.expected === describeValue(actual)) continue;
          failures.push(
            `${key} =${cell.formula} -> calcforge ${describeValue(actual)} vs LibreOffice ${describeValue(cell.cached)}`,
          );
        }
      }
      expect(checked).toBeGreaterThan(0);
      expect(failures).toEqual([]);
    });
  }
});
