/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 033: deep dependency chains.
 *
 * Evaluation recursed through getCellValue once per dependency
 * edge, so a chain of 2,000 formulas (A1=A2+1, A2=A3+1, ...)
 * overflowed the host stack and getValue threw a raw RangeError
 * across the public API. The recalculator now orders static
 * precedents topologically with an explicit stack and evaluates
 * iteratively; a RangeError from a dynamic precedent chain
 * degrades the cell to #CALC! instead of crashing the host.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 033: deep dependency chains", () => {
  // Deep chains take seconds to build and evaluate; allow slow CI.
  it("a 20,000-cell dependency chain evaluates without throwing", { timeout: 60_000 }, () => {
    const wb = new Workbook();
    const n = 20_000;
    for (let i = 1; i < n; i += 1) {
      wb.setFormula("Sheet1", `A${i}`, `A${i + 1}+1`);
    }
    wb.setCell("Sheet1", `A${n}`, 1);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: n });
    // Editing the tail re-evaluates the whole chain incrementally.
    wb.setCell("Sheet1", `A${n}`, 2);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: n + 1 });
  });

  it("a deep chain through range precedents evaluates", { timeout: 60_000 }, () => {
    const wb = new Workbook();
    const n = 5_000;
    for (let i = 1; i < n; i += 1) {
      wb.setFormula("Sheet1", `A${i}`, `SUM(A${i + 1}:A${i + 1})+1`);
    }
    wb.setCell("Sheet1", `A${n}`, 1);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: n });
  });

  it("a cycle inside a long chain still resolves to #CYCLE!", { timeout: 60_000 }, () => {
    const wb = new Workbook();
    const n = 3_000;
    for (let i = 1; i < n; i += 1) {
      wb.setFormula("Sheet1", `A${i}`, `A${i + 1}+1`);
    }
    wb.setFormula("Sheet1", `A${n}`, "A1+1");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(wb.getValue("Sheet1", `A${n}`)).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
