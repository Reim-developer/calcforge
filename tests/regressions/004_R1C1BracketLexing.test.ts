/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 004: R1C1 relative references with bracketed offsets
 * (R[-1]C[-1]) failed to lex: the identifier scanner stopped at "[",
 * producing a parse error surfaced as #NAME?. Absolute R1C1 (R1C1)
 * worked, masking the gap until the unit test exercised relative form.
 * Fix: identifier lexing consumes bracketed R1C1 offset groups in
 * src/parser.ts.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "../../src/index.js";

describe("regression 004: R1C1 bracket offsets lex", () => {
  it("R[-1]C[-1] resolves relative to the origin cell", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("B2", 7);
    s.setFormula("C3", "R[-1]C[-1]*2");
    expect(s.getValue("C3")).toEqual({ kind: "number", value: 14 });
  });
  it("RC resolves to the origin cell's row and column", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 3);
    s.setFormula("A2", "R[-1]C+1");
    expect(s.getValue("A2")).toEqual({ kind: "number", value: 4 });
  });
});
