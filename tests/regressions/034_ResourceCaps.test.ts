/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 034: resource caps on materialization and strings.
 *
 * - SUM(A1:XFD1048576) threw a raw RangeError ("Invalid array
 *   length") from dense range materialization across the public
 *   API. Ranges beyond 8,388,608 cells now read as #VALUE!.
 * - Repeated concatenation through LET doubling produced a
 *   335,544,320-character string (30 doublings would exhaust
 *   memory). Strings are capped at Excel's 32,767-character cell
 *   limit; concatenation beyond it returns #VALUE!.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const VALUE = { kind: "error", code: "#VALUE!" } as const;

describe("regression 034: resource caps", () => {
  it("a whole-sheet range reads as #VALUE! instead of throwing", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SUM(B1:XFD1048576)");
    expect(wb.getValue("Sheet1", "A1")).toEqual(VALUE);
    s.setFormula("A2", "COUNT(B1:XFD1048576)");
    expect(wb.getValue("Sheet1", "A2")).toEqual(VALUE);
  });

  it("a range at the cap still evaluates", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    // 512 rows x 16,383 cols (B..XFD) = 8,388,096 cells, at the cap.
    s.setCell("B1", 5);
    s.setFormula("A1", "SUM(B1:XFD512)");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 5 });
    s.setFormula("A2", "SUM(B1:XFD513)");
    expect(wb.getValue("Sheet1", "A2")).toEqual(VALUE);
  });

  it("concatenation doubling stops at the string cap", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    const bindings = ['s_0,"0123456789"'];
    for (let i = 1; i <= 25; i += 1) bindings.push(`s_${i},s_${i - 1}&s_${i - 1}`);
    s.setFormula("A1", `LET(${bindings.join(",")},LEN(s_25))`);
    expect(wb.getValue("Sheet1", "A1")).toEqual(VALUE);
  });

  it("concatenation under the cap still works", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    const bindings = ['s_0,"0123456789"'];
    for (let i = 1; i <= 11; i += 1) bindings.push(`s_${i},s_${i - 1}&s_${i - 1}`);
    s.setFormula("A1", `LET(${bindings.join(",")},LEN(s_11))`);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 20480 });
  });

  it("CONCAT and TEXTJOIN enforce the string cap", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("B1", "x".repeat(20_000));
    s.setFormula("A1", "CONCAT(B1,B1)");
    expect(wb.getValue("Sheet1", "A1")).toEqual(VALUE);
    s.setFormula("A2", 'TEXTJOIN("",TRUE,B1,B1)');
    expect(wb.getValue("Sheet1", "A2")).toEqual(VALUE);
    s.setFormula("A3", "CONCATENATE(B1,B1)");
    expect(wb.getValue("Sheet1", "A3")).toEqual(VALUE);
  });

  it("a formula string literal over the cap stores #VALUE!", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", `"${"y".repeat(40_000)}"`);
    expect(wb.getValue("Sheet1", "A1")).toEqual(VALUE);
  });

  it("huge array constructions return cap errors", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SEQUENCE(1000000000)");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#SPILL!" });
    s.setFormula("A2", "MAKEARRAY(100000,100000,LAMBDA(r,c,1))");
    expect(wb.getValue("Sheet1", "A2")).toEqual(VALUE);
  });
});
