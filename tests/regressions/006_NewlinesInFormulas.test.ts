/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 006: multiline formulas pasted through the API. Excel
 * skips whitespace (space, tab, CR, LF) between tokens and preserves
 * newlines inside string literals verbatim. The pull-based lexer
 * rewrite had to keep both behaviors; this test locks them in.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 006: newlines in formulas", () => {
  it("CRLF and tabs between tokens are skipped", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 2);
    s.setCell("A2", 3);
    expect(wb.evaluateFormula("SUM(\r\n\tA1:A2\r\n)")).toEqual({ kind: "number", value: 5 });
  });
  it("newline inside a string literal is preserved verbatim", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula('"line1\nline2"')).toEqual({
      kind: "string",
      value: "line1\nline2",
    });
    expect(wb.evaluateFormula('LEN("a\nb")')).toEqual({ kind: "number", value: 3 });
  });
});
