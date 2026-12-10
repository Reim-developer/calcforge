/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 022: criteria-family semantics.
 *
 * The criteria engine diverged from Excel in several observable
 * ways: text criteria that parse as numbers did not match numeric
 * text cells, relational criteria excluded empty cells instead of
 * comparing them as 0, dimension checks compared sizes instead of
 * shapes, SUMIFS accepted mismatched sum ranges, SUMIF did not
 * resize its sum range, date text criteria never matched, and
 * array criteria did not spill. Each case below pins the Excel
 * behavior.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 022: criteria semantics", () => {
  function base(): Workbook {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 5);
    s.setCell("A2", "5");
    // A3 empty.
    s.setCell("A4", 0);
    s.setCell("A5", "apple");
    s.setCell("A6", "Apple pie");
    s.setCell("A7", true);
    s.setCell("A8", "TRUE");
    s.setCell("A9", "*");
    s.setCell("A10", 123);
    for (let r = 1; r <= 10; r += 1) s.setCell(`B${r}`, r * 10);
    return wb;
  }

  it("numeric text criteria match numeric text cells; numeric criteria do not", () => {
    const wb = base();
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"5")')).toEqual({ kind: "number", value: 2 });
    expect(wb.evaluateFormula("COUNTIF(A1:A10,5)")).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"<>5")')).toEqual({ kind: "number", value: 8 });
  });

  it("relational criteria compare empty cells as 0", () => {
    const wb = base();
    expect(wb.evaluateFormula('COUNTIF(A1:A10,">=0")')).toEqual({ kind: "number", value: 5 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"<5")')).toEqual({ kind: "number", value: 2 });
    expect(wb.evaluateFormula('SUMIFS(B1:B10,A1:A10,"<5")')).toEqual({
      kind: "number",
      value: 70,
    });
  });

  it("equality criteria exclude empty cells; blank criteria cell acts as 0", () => {
    const wb = base();
    expect(wb.evaluateFormula("COUNTIF(A1:A10,0)")).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula("COUNTIF(A1:A10,Z9)")).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"=")')).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"<>")')).toEqual({ kind: "number", value: 9 });
  });

  it("text criteria are case-insensitive; TRUE text matches booleans and text", () => {
    const wb = base();
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"APPLE")')).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"a*")')).toEqual({ kind: "number", value: 2 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"TRUE")')).toEqual({ kind: "number", value: 2 });
    expect(wb.evaluateFormula("COUNTIF(A1:A10,TRUE)")).toEqual({ kind: "number", value: 1 });
  });

  it("wildcard escapes match literally; pure wildcards match text only", () => {
    const wb = base();
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"~*")')).toEqual({ kind: "number", value: 1 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"*")')).toEqual({ kind: "number", value: 5 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"?")')).toEqual({ kind: "number", value: 2 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"1*")')).toEqual({ kind: "number", value: 1 });
  });

  it("dimension checks compare shapes, not sizes", () => {
    const wb = base();
    expect(wb.evaluateFormula('COUNTIFS(A1:B2,">0",A1:D1,">0")')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
    expect(wb.evaluateFormula('SUMIFS(B1:B9,A1:A10,">=0")')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
    expect(wb.evaluateFormula('COUNTIFS(A1:A10,">0",B1:B10)')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
  });

  it("SUMIF resizes its sum range from the top-left cell", () => {
    const wb = base();
    // Matches at rows 3 and 4 (empty-as-0 and 0); a 1x1 sum range at
    // B1 resizes to B1:B10, so the sum is 30 + 40.
    expect(wb.evaluateFormula('SUMIF(A1:A10,"<5",B1)')).toEqual({ kind: "number", value: 70 });
    expect(wb.evaluateFormula('AVERAGEIF(A1:A10,"<5",B1)')).toEqual({
      kind: "number",
      value: 35,
    });
  });

  it("no-match extremes: MAXIFS/MINIFS 0, AVERAGEIFS #DIV/0!", () => {
    const wb = base();
    expect(wb.evaluateFormula('MAXIFS(B1:B10,A1:A10,">999")')).toEqual({
      kind: "number",
      value: 0,
    });
    expect(wb.evaluateFormula('MINIFS(B1:B10,A1:A10,">999")')).toEqual({
      kind: "number",
      value: 0,
    });
    expect(wb.evaluateFormula('AVERAGEIFS(B1:B10,A1:A10,">999")')).toEqual({
      kind: "error",
      code: "#DIV/0!",
    });
    expect(wb.evaluateFormula('MINIFS(B1:B10,A1:A10,"a*")')).toEqual({
      kind: "number",
      value: 50,
    });
  });

  it("date text criteria compare against date serials", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("C1", "DATE(2024,1,10)");
    s.setFormula("C2", "DATE(2023,5,1)");
    s.setFormula("C3", "DATE(2025,3,3)");
    expect(wb.evaluateFormula('COUNTIF(C1:C3,">2024-01-01")')).toEqual({
      kind: "number",
      value: 2,
    });
    expect(wb.evaluateFormula('SUMIFS(B1:B3,C1:C3,">=2024-01-01")')).toEqual({
      kind: "number",
      value: 40,
    });
  });

  it("array criteria spill one result per criterion", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("D1", 'COUNTIF(A1:A10,{">0","a*"})');
    expect(s.getNumber("D1")).toBe(3);
    expect(s.getNumber("E1")).toBe(2);
    s.setFormula("D3", 'SUMIFS(B1:B10,A1:A10,{">0";"a*"})');
    expect(s.getNumber("D3")).toBe(130);
    expect(s.getNumber("D4")).toBe(110);
  });

  it("criteria from cells and concatenations work", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setCell("F1", ">4");
    expect(wb.evaluateFormula("COUNTIF(A1:A10,F1)")).toEqual({ kind: "number", value: 3 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,"<>"&0)')).toEqual({ kind: "number", value: 9 });
    expect(wb.evaluateFormula('COUNTIF(A1:A10,">"&DATE(2020,1,1))')).toEqual({
      kind: "number",
      value: 0,
    });
  });
});
