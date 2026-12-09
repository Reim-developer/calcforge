/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 002: COUNTIF with a numeric relational criteria (">25")
 * counted text cells, because Excel's number < text ordering made
 * "text" > 25 true. Excel criteria matching does not apply the type
 * ordering across types: numeric criteria match numbers and numeric
 * text only. Caught by the differential gate (COUNTIF returned 4
 * instead of 3 over a range containing a text cell).
 * Fix: numeric/boolean/text criteria restricted to matching value types
 * in src/functions/criteria.ts.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "../../src/index.js";

describe("regression 002: numeric criteria do not match text", () => {
  it("COUNTIF >25 ignores text cells", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 10);
    s.setCell("A2", 30);
    s.setCell("A3", "text");
    s.setCell("A4", 50);
    expect(wb.evaluateFormula('COUNTIF(A1:A4,">25")')).toEqual({ kind: "number", value: 2 });
  });
  it("numeric text still matches numeric criteria", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "30");
    s.setCell("A2", "abc");
    expect(wb.evaluateFormula('COUNTIF(A1:A2,">25")')).toEqual({ kind: "number", value: 1 });
  });
  it("text criteria still match text relationally", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "apple");
    s.setCell("A2", "banana");
    expect(wb.evaluateFormula('COUNTIF(A1:A2,">b")')).toEqual({ kind: "number", value: 1 });
  });
});
