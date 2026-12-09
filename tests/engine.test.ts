/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { describe, expect, it } from "vitest";
import { Workbook, type CellValue } from "../src/index.js";

function evalFormula(formula: string, setup?: (wb: Workbook) => void): CellValue {
  const wb = new Workbook();
  setup?.(wb);
  return wb.evaluateFormula(formula);
}

function numValue(v: CellValue): number {
  if (v.kind !== "number") throw new Error(`expected number, got ${JSON.stringify(v)}`);
  return v.value;
}

describe("parser and precedence", () => {
  it("unary minus binds tighter than ^ (Excel: -2^2 = 4)", () => {
    expect(numValue(evalFormula("-2^2"))).toBe(4);
  });
  it("^ is left-associative (2^3^2 = 64)", () => {
    expect(numValue(evalFormula("2^3^2"))).toBe(64);
  });
  it("percent postfix", () => {
    expect(numValue(evalFormula("50%"))).toBe(0.5);
    expect(numValue(evalFormula("200*10%"))).toBe(20);
  });
  it("concatenation binds looser than addition", () => {
    expect(evalFormula('1+2&"x"')).toEqual({ kind: "string", value: "3x" });
  });
  it("comparison is loosest", () => {
    expect(evalFormula("1+1=2")).toEqual({ kind: "boolean", value: true });
  });
  it("string escapes", () => {
    expect(evalFormula('"a""b"')).toEqual({ kind: "string", value: 'a"b' });
  });
  it("array constants", () => {
    expect(numValue(evalFormula("SUM({1,2;3,4})"))).toBe(10);
  });
  it("array broadcasting in SUMPRODUCT", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 10);
    s.setCell("A2", 60);
    s.setCell("A3", 70);
    expect(numValue(wb.evaluateFormula("SUMPRODUCT((A1:A3>50)*A1:A3)"))).toBe(130);
  });
  it("unknown function fails closed with #NAME?", () => {
    expect(evalFormula("NOSUCHFN(1)")).toEqual({ kind: "error", code: "#NAME?" });
  });
  it("parse errors produce #NAME?", () => {
    expect(evalFormula("SUM(")).toEqual({ kind: "error", code: "#NAME?" });
  });
  it("R1C1 references resolve against the origin cell", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 42);
    s.setCell("B2", 7);
    s.setFormula("C3", "R1C1+R[-1]C[-1]");
    expect(numValue(s.getValue("C3"))).toBe(49);
  });
  it("whole-column ranges", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setCell("A5", 2);
    expect(numValue(wb.evaluateFormula("SUM(A:A)"))).toBe(3);
  });
});

describe("workbook recalculation", () => {
  it("incremental recalculation propagates through dependents", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setFormula("B1", "A1*2");
    s.setFormula("C1", "B1+1");
    expect(numValue(s.getValue("C1"))).toBe(3);
    s.setCell("A1", 10);
    expect(numValue(s.getValue("C1"))).toBe(21);
  });
  it("range dependents recalculate when a cell inside changes", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 1);
    s.setCell("A2", 2);
    s.setFormula("B1", "SUM(A1:A2)");
    expect(numValue(s.getValue("B1"))).toBe(3);
    s.setCell("A2", 20);
    expect(numValue(s.getValue("B1"))).toBe(21);
  });
  it("cycles produce #CYCLE! and never hang", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "A2+1");
    s.setFormula("A2", "A1+1");
    s.setFormula("B1", "B1");
    expect(s.getValue("A1")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(s.getValue("A2")).toEqual({ kind: "error", code: "#CYCLE!" });
    expect(s.getValue("B1")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
  it("breaking a cycle restores values", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "A2+1");
    s.setFormula("A2", "A1+1");
    expect(s.getValue("A1").kind).toBe("error");
    s.setCell("A2", 5);
    expect(numValue(s.getValue("A1"))).toBe(6);
  });
  it("multi-sheet references", () => {
    const wb = new Workbook();
    wb.sheet("Data").setCell("A1", 3);
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "Data!A1*2");
    expect(numValue(s.getValue("A1"))).toBe(6);
    wb.sheet("Data").setCell("A1", 4);
    expect(numValue(s.getValue("A1"))).toBe(8);
  });
  it("quoted sheet names", () => {
    const wb = new Workbook();
    wb.sheet("My Sheet").setCell("A1", 9);
    expect(numValue(wb.evaluateFormula("'My Sheet'!A1+1"))).toBe(10);
  });
  it("missing sheet is #REF!", () => {
    expect(evalFormula("Nope!A1")).toEqual({ kind: "error", code: "#REF!" });
  });
  it("defined names resolve", () => {
    const wb = new Workbook();
    wb.defineName("Rate", 0.1);
    expect(numValue(wb.evaluateFormula("100*Rate"))).toBe(10);
  });
  it("volatile functions re-evaluate on recalculate", () => {
    let t = new Date(2024, 0, 1, 12, 0, 0);
    const wb = new Workbook({ now: () => t });
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "TODAY()");
    const first = numValue(s.getValue("A1"));
    t = new Date(2024, 0, 2, 12, 0, 0);
    wb.recalculate();
    expect(numValue(s.getValue("A1"))).toBe(first + 1);
  });
  it("typed getters", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "text");
    s.setCell("A2", true);
    expect(s.getString("A1")).toBe("text");
    expect(s.getBoolean("A2")).toBe(true);
    expect(s.getNumber("A1")).toBeUndefined();
  });
});

describe("Excel semantics", () => {
  it("ROUND is half away from zero", () => {
    expect(numValue(evalFormula("ROUND(2.5,0)"))).toBe(3);
    expect(numValue(evalFormula("ROUND(-2.5,0)"))).toBe(-3);
    expect(numValue(evalFormula("ROUND(2.675,2)"))).toBe(2.68);
  });
  it("comparison ordering number < text < boolean", () => {
    expect(evalFormula('1<"a"')).toEqual({ kind: "boolean", value: true });
    expect(evalFormula('"a"<TRUE')).toEqual({ kind: "boolean", value: true });
    expect(evalFormula("FALSE<TRUE")).toEqual({ kind: "boolean", value: true });
  });
  it("text equality is case-insensitive, numbers never equal text", () => {
    expect(evalFormula('"ABC"="abc"')).toEqual({ kind: "boolean", value: true });
    expect(evalFormula('1="1"')).toEqual({ kind: "boolean", value: false });
  });
  it("empty cell is zero in arithmetic, ignored by SUM", () => {
    expect(numValue(evalFormula("Z9+1"))).toBe(1);
    expect(numValue(evalFormula("SUM(Z9)"))).toBe(0);
  });
  it("text numbers coerce in arithmetic", () => {
    expect(numValue(evalFormula('"5"*2'))).toBe(10);
  });
  it("error propagation", () => {
    expect(evalFormula("1/0+1")).toEqual({ kind: "error", code: "#DIV/0!" });
  });
  it("IF is lazy", () => {
    expect(numValue(evalFormula("IF(TRUE,1,1/0)"))).toBe(1);
    expect(numValue(evalFormula("IF(FALSE,1/0,2)"))).toBe(2);
  });
  it("1900 date system including fictitious 1900-02-29", () => {
    expect(numValue(evalFormula("DATE(1900,2,28)"))).toBe(59);
    expect(numValue(evalFormula("DATE(1900,2,29)"))).toBe(60);
    expect(numValue(evalFormula("DATE(1900,3,1)"))).toBe(61);
    expect(numValue(evalFormula("DATE(2024,1,15)"))).toBe(45306);
    expect(numValue(evalFormula("DAY(DATE(1900,2,29))"))).toBe(29);
  });
  it("criteria wildcards", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "apple");
    s.setCell("A2", "apricot");
    s.setCell("A3", "banana");
    expect(numValue(wb.evaluateFormula('COUNTIF(A1:A3,"ap*")'))).toBe(2);
    expect(numValue(wb.evaluateFormula('COUNTIF(A1:A3,"<>apple")'))).toBe(2);
  });
  it("XLOOKUP exact and not-found", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "x");
    s.setCell("B1", 1);
    s.setCell("A2", "y");
    s.setCell("B2", 2);
    expect(numValue(wb.evaluateFormula('XLOOKUP("y",A1:A2,B1:B2)'))).toBe(2);
    expect(numValue(wb.evaluateFormula('XLOOKUP("z",A1:A2,B1:B2,-1)'))).toBe(-1);
  });
  it("custom functions register through the typed registry", async () => {
    const { defineFunction, defaultRegistry, num } = await import("../src/index.js");
    const registry = defaultRegistry().register(
      defineFunction({
        name: "DOUBLE",
        args: ["number"] as const,
        impl: (_ctx, n) => num(n * 2),
      }),
    );
    const wb = new Workbook({ functions: registry });
    expect(numValue(wb.evaluateFormula("DOUBLE(21)"))).toBe(42);
  });
});
