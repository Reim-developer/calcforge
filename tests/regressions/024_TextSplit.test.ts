/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 024: TEXTSPLIT, TEXTBEFORE, and TEXTAFTER.
 *
 * None of the three existed. The cases pin documented Excel
 * behavior: #N/A padding for ragged rows, ignore_empty dropping
 * empty pieces, multiple delimiters, character splitting on an
 * empty delimiter, negative instance numbers counting from the
 * end, delimiter arrays resolving in text order, match_end, and
 * case-insensitive matching.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 024: TEXTSPLIT, TEXTBEFORE, TEXTAFTER", () => {
  it("TEXTSPLIT spills columns and pads ragged rows with #N/A", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", 'TEXTSPLIT("a,b;c",",",";")');
    expect(s.getValue("A1")).toEqual({ kind: "string", value: "a" });
    expect(s.getValue("B1")).toEqual({ kind: "string", value: "b" });
    expect(s.getValue("A2")).toEqual({ kind: "string", value: "c" });
    expect(s.getValue("B2")).toEqual({ kind: "error", code: "#N/A" });
    s.setFormula("D1", 'TEXTSPLIT("a,b;c",",",";",,,"pad")');
    expect(s.getValue("E2")).toEqual({ kind: "string", value: "pad" });
  });

  it("TEXTSPLIT ignore_empty, multiple delimiters, char split", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", 'TEXTSPLIT("a,,b",",",,TRUE)');
    expect(s.getValue("A1")).toEqual({ kind: "string", value: "a" });
    expect(s.getValue("B1")).toEqual({ kind: "string", value: "b" });
    s.setFormula("A3", 'TEXTSPLIT("a,b;c",{",",";"})');
    expect(s.getValue("C3")).toEqual({ kind: "string", value: "c" });
    s.setFormula("A5", 'TEXTSPLIT("abc","")');
    expect(s.getValue("A5")).toEqual({ kind: "string", value: "a" });
    expect(s.getValue("C5")).toEqual({ kind: "string", value: "c" });
    expect(wb.evaluateFormula('TEXTSPLIT("",",")')).toEqual({ kind: "string", value: "" });
    expect(wb.evaluateFormula('TEXTSPLIT("a,b")')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
  });

  it("TEXTSPLIT case-insensitive mode and array text stacking", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", 'TEXTSPLIT("aXbXc","x",,,1)');
    expect(s.getValue("B1")).toEqual({ kind: "string", value: "b" });
    s.setFormula("A3", 'TEXTSPLIT({"a,b";"c"},",")');
    expect(s.getValue("A3")).toEqual({ kind: "string", value: "a" });
    expect(s.getValue("B3")).toEqual({ kind: "string", value: "b" });
    expect(s.getValue("A4")).toEqual({ kind: "string", value: "c" });
    expect(s.getValue("B4")).toEqual({ kind: "error", code: "#N/A" });
  });

  it("TEXTBEFORE and TEXTAFTER instance counting", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula('TEXTBEFORE("a-b-c","-",2)')).toEqual({
      kind: "string",
      value: "a-b",
    });
    expect(wb.evaluateFormula('TEXTAFTER("a-b-c","-",-1)')).toEqual({
      kind: "string",
      value: "c",
    });
    expect(wb.evaluateFormula('TEXTBEFORE("a-b-c","-",-2)')).toEqual({
      kind: "string",
      value: "a",
    });
    expect(wb.evaluateFormula('TEXTBEFORE("a-b","-",0)')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
    expect(wb.evaluateFormula('TEXTAFTER("a-b","-",5)')).toEqual({
      kind: "error",
      code: "#N/A",
    });
  });

  it("delimiter arrays resolve occurrences in text order", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula('TEXTBEFORE("a/b-c",{"-","/"},2)')).toEqual({
      kind: "string",
      value: "a/b",
    });
    expect(wb.evaluateFormula('TEXTAFTER("a/b-c",{"-","/"},1)')).toEqual({
      kind: "string",
      value: "b-c",
    });
    // At one position the first delimiter in array order wins, so
    // the two-character delimiter consumes both dashes.
    expect(wb.evaluateFormula('TEXTAFTER("a--b",{"--","-"})')).toEqual({
      kind: "string",
      value: "b",
    });
    expect(wb.evaluateFormula('TEXTAFTER("a--b",{"-","--"})')).toEqual({
      kind: "string",
      value: "-b",
    });
  });

  it("match_end and if_not_found", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula('TEXTBEFORE("abc","x",,,1)')).toEqual({
      kind: "string",
      value: "abc",
    });
    expect(wb.evaluateFormula('TEXTAFTER("abc","x",,,1)')).toEqual({
      kind: "string",
      value: "",
    });
    expect(wb.evaluateFormula('TEXTBEFORE("abc","x",,,,"none")')).toEqual({
      kind: "string",
      value: "none",
    });
    expect(wb.evaluateFormula('TEXTAFTER("aXb","x",,1)')).toEqual({
      kind: "string",
      value: "b",
    });
  });

  it("empty delimiter matches at every position", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula('TEXTBEFORE("abc","",1)')).toEqual({
      kind: "string",
      value: "",
    });
    expect(wb.evaluateFormula('TEXTAFTER("abc","",1)')).toEqual({
      kind: "string",
      value: "abc",
    });
    expect(wb.evaluateFormula('TEXTAFTER("abc","",-1)')).toEqual({
      kind: "string",
      value: "",
    });
    expect(wb.evaluateFormula('TEXTBEFORE("abc","",2)')).toEqual({
      kind: "string",
      value: "a",
    });
  });
});
