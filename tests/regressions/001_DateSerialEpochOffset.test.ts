/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 001: date serials were one too high for every date on/after
 * 1900-03-01 (epoch offset 25569 instead of 25568, double-counting the
 * fictitious 1900-02-29 shift). Caught by the LibreOffice differential
 * gate: DATE(2024,1,15) produced 45307 instead of 45306.
 * Fix: EPOCH_OFFSET = 25568 in src/dates.ts.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "../../src/index.js";

describe("regression 001: date serial epoch offset", () => {
  it("DATE(2024,1,15) is serial 45306", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula("DATE(2024,1,15)")).toEqual({ kind: "number", value: 45306 });
  });
  it("DATE(1970,1,1) is serial 25569", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula("DATE(1970,1,1)")).toEqual({ kind: "number", value: 25569 });
  });
  it("serial round-trips through YEAR/MONTH/DAY", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula("YEAR(DATE(2024,1,15))")).toEqual({ kind: "number", value: 2024 });
    expect(wb.evaluateFormula("MONTH(DATE(2024,1,15))")).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula("DAY(DATE(2024,1,15))")).toEqual({ kind: "number", value: 15 });
  });
});
