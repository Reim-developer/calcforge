/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 005: identifiers were ASCII-only, so an unquoted sheet
 * name containing Vietnamese letters (for example DuLieu with
 * diacritics) failed to lex and the formula evaluated to #NAME?.
 * Excel permits Unicode letters in sheet names and defined names.
 * Fix: the lexer classifies non-ASCII characters with Unicode
 * property escapes on the slow path (src/parser/parser.ts).
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 005: Unicode identifiers", () => {
  it("unquoted Vietnamese sheet name resolves", () => {
    const wb = new Workbook();
    wb.sheet("DữLiệu").setCell("A1", 41);
    expect(wb.evaluateFormula("DữLiệu!A1+1")).toEqual({ kind: "number", value: 42 });
  });
  it("sheet names match case-insensitively", () => {
    const wb = new Workbook();
    wb.sheet("Data").setCell("A1", 3);
    expect(wb.evaluateFormula("data!A1*2")).toEqual({ kind: "number", value: 6 });
  });
  it("defined name with accented letters resolves", () => {
    const wb = new Workbook();
    wb.defineName("TỉLệ", 0.5);
    expect(wb.evaluateFormula("100*TỉLệ")).toEqual({ kind: "number", value: 50 });
  });
});
