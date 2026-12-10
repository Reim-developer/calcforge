/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 023: XLOOKUP completion and XMATCH.
 *
 * XLOOKUP previously treated match_mode 2 as exact matching with
 * wildcards active in every mode, returned a single cell for
 * multi-column return arrays, accepted invalid modes silently,
 * and had no binary search. XMATCH did not exist. Each case pins
 * the documented Excel behavior.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 023: XLOOKUP and XMATCH", () => {
  function base(): Workbook {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    const nums = [10, 20, 30, 40, 50];
    nums.forEach((n, i) => s.setCell(`A${i + 1}`, n));
    ["a", "b", "c", "d", "e"].forEach((t, i) => s.setCell(`B${i + 1}`, t));
    nums.forEach((n, i) => s.setCell(`C${i + 1}`, n * 10));
    ["apple", "banana", "cherry", "date"].forEach((t, i) => s.setCell(`E${i + 1}`, t));
    [1, 2, 2, 2, 3].forEach((n, i) => s.setCell(`G${i + 1}`, n));
    ["p", "q", "r", "s", "t"].forEach((t, i) => s.setCell(`H${i + 1}`, t));
    return wb;
  }

  it("exact match is type-strict and wildcard-free in mode 0", () => {
    const wb = base();
    expect(wb.evaluateFormula('XLOOKUP("b*",E1:E4,B1:B4,"none",0)')).toEqual({
      kind: "string",
      value: "none",
    });
    expect(wb.evaluateFormula('XLOOKUP("b*",E1:E4,B1:B4,"none",2)')).toEqual({
      kind: "string",
      value: "b",
    });
    expect(wb.evaluateFormula('XLOOKUP("30",A1:A5,B1:B5,"none")')).toEqual({
      kind: "string",
      value: "none",
    });
    expect(wb.evaluateFormula('XLOOKUP("BANANA",E1:E4,B1:B4)')).toEqual({
      kind: "string",
      value: "b",
    });
  });

  it("next-smaller and next-larger work on unsorted exact misses", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setCell("J1", 30);
    s.setCell("J2", 10);
    s.setCell("J3", 50);
    s.setCell("J4", 20);
    expect(wb.evaluateFormula('XLOOKUP(25,J1:J4,B1:B4,"none",-1)')).toEqual({
      kind: "string",
      value: "d",
    });
    expect(wb.evaluateFormula('XLOOKUP(25,J1:J4,B1:B4,"none",1)')).toEqual({
      kind: "string",
      value: "a",
    });
    expect(wb.evaluateFormula('XLOOKUP(5,J1:J4,B1:B4,"none",-1)')).toEqual({
      kind: "string",
      value: "none",
    });
  });

  it("multi-column return arrays spill a row", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("J1", "XLOOKUP(30,A1:A5,B1:C5)");
    expect(s.getValue("J1")).toEqual({ kind: "string", value: "c" });
    expect(s.getNumber("K1")).toBe(300);
    s.setFormula("J3", "XLOOKUP({20,40},A1:A5,B1:C5)");
    expect(s.getValue("J3")).toEqual({ kind: "string", value: "b" });
    expect(s.getNumber("K3")).toBe(200);
    expect(s.getValue("L3")).toEqual({ kind: "string", value: "d" });
    expect(s.getNumber("M3")).toBe(400);
  });

  it("search modes: last-to-first and binary search", () => {
    const wb = base();
    expect(wb.evaluateFormula('XLOOKUP(2,G1:G5,H1:H5,"none",0,-1)')).toEqual({
      kind: "string",
      value: "s",
    });
    expect(wb.evaluateFormula('XLOOKUP(2,G1:G5,H1:H5,"none",0,2)')).toEqual({
      kind: "string",
      value: "q",
    });
    expect(wb.evaluateFormula('XLOOKUP(35,A1:A5,B1:B5,"none",-1,2)')).toEqual({
      kind: "string",
      value: "c",
    });
    expect(wb.evaluateFormula('XLOOKUP(35,A1:A5,B1:B5,"none",1,2)')).toEqual({
      kind: "string",
      value: "d",
    });
  });

  it("descending binary search", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    [50, 40, 30, 20, 10].forEach((n, i) => s.setCell(`J${i + 1}`, n));
    ["v", "w", "x", "y", "z"].forEach((t, i) => s.setCell(`K${i + 1}`, t));
    expect(wb.evaluateFormula('XLOOKUP(25,J1:J5,K1:K5,"none",-1,-2)')).toEqual({
      kind: "string",
      value: "y",
    });
    expect(wb.evaluateFormula('XLOOKUP(25,J1:J5,K1:K5,"none",1,-2)')).toEqual({
      kind: "string",
      value: "x",
    });
    expect(wb.evaluateFormula('XLOOKUP(30,J1:J5,K1:K5,"none",0,-2)')).toEqual({
      kind: "string",
      value: "x",
    });
  });

  it("dimension mismatch and invalid modes are #VALUE!", () => {
    const wb = base();
    expect(wb.evaluateFormula("XLOOKUP(30,A1:A4,B1:B5)")).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
    expect(wb.evaluateFormula('XLOOKUP(30,A1:A5,B1:B5,"none",3)')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
    expect(wb.evaluateFormula('XLOOKUP(30,A1:A5,B1:B5,"none",0,7)')).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
    expect(wb.evaluateFormula("XMATCH(30,A1:B5)")).toEqual({
      kind: "error",
      code: "#VALUE!",
    });
  });

  it("empty lookup cells match numeric 0", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setCell("J1", 1);
    s.setCell("J3", 3);
    s.setCell("K1", "x");
    s.setCell("K2", "y");
    s.setCell("K3", "z");
    expect(wb.evaluateFormula("XLOOKUP(0,J1:J3,K1:K3)")).toEqual({
      kind: "string",
      value: "y",
    });
    expect(wb.evaluateFormula('XLOOKUP("",J1:J3,K1:K3,"none")')).toEqual({
      kind: "string",
      value: "none",
    });
  });

  it("XMATCH positions, modes, and array spill", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    expect(wb.evaluateFormula("XMATCH(30,A1:A5)")).toEqual({ kind: "number", value: 3 });
    expect(wb.evaluateFormula("XMATCH(25,A1:A5,-1)")).toEqual({ kind: "number", value: 2 });
    expect(wb.evaluateFormula("XMATCH(25,A1:A5,1)")).toEqual({ kind: "number", value: 3 });
    expect(wb.evaluateFormula("XMATCH(2,G1:G5,0,-1)")).toEqual({ kind: "number", value: 4 });
    expect(wb.evaluateFormula('XMATCH("c*",E1:E4,2)')).toEqual({ kind: "number", value: 3 });
    expect(wb.evaluateFormula("XMATCH(99,A1:A5)")).toEqual({ kind: "error", code: "#N/A" });
    s.setFormula("J1", "XMATCH({20;40},A1:A5)");
    expect(s.getNumber("J1")).toBe(2);
    expect(s.getNumber("J2")).toBe(4);
  });

  it("horizontal lookup returns a column", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    [1, 2, 3, 4, 5].forEach((n, i) => s.setCell(`${"ABCDE"[i]}7`, n));
    ["a", "b", "c", "d", "e"].forEach((t, i) => s.setCell(`${"ABCDE"[i]}8`, t));
    [10, 20, 30, 40, 50].forEach((n, i) => s.setCell(`${"ABCDE"[i]}9`, n));
    s.setFormula("J1", "XLOOKUP(3,A7:E7,A8:E9)");
    expect(s.getValue("J1")).toEqual({ kind: "string", value: "c" });
    expect(s.getNumber("J2")).toBe(30);
  });
});
