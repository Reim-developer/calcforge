/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
// Same-ecosystem comparisons on shared operations.
import { describe, test } from "vitest";
import FormulaParser from "fast-formula-parser";
import * as formulajs from "@formulajs/formulajs";
import { Workbook } from "calcforge";

describe("comparison: SUM+AVERAGE evaluation", () => {
  test("compare", async ({ bench }) => {
    const wb = new Workbook();
    const sheet = wb.sheet("Sheet1");
    for (let r = 1; r <= 10; r += 1) sheet.setCell(`A${r}`, r * 10);

    const parser = new FormulaParser({
      onVariable: (name: string) => Number(name.slice(1)) * 10,
      onRange: () => [10, 20, 30, 40, 50, 60, 70, 80, 90, 100],
    });

    await bench("calcforge evaluateFormula", () => {
      wb.evaluateFormula("SUM(A1:A10)+AVERAGE(A1:A10)");
    }).run();
    await bench("fast-formula-parser parse", () => {
      parser.parse("SUM(A1:A10)+AVERAGE(A1:A10)");
    }).run();
    await bench("formulajs direct SUM (no parsing, lower bound)", () => {
      formulajs.SUM([10, 20, 30, 40, 50, 60, 70, 80, 90, 100]);
    }).run();
  });
});
