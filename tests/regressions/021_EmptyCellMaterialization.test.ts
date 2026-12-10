/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 021: empty-cell reference materialization.
 *
 * A reference to an empty cell materializes as 0 when it becomes a
 * formula's scalar result (=A1 over a blank cell displays 0), while
 * range reads preserve emptiness for aggregates and blank-counting
 * functions. Before the fix, =A1 stored the empty value, so COUNT
 * over the result cell and downstream references observed a blank
 * where Excel observes 0.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 021: empty-cell materialization", () => {
  function base(): Workbook {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 5);
    // A2 stays empty.
    s.setCell("A3", 7);
    return wb;
  }

  it("scalar reference to a blank cell stores 0", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", "A2");
    expect(s.getValue("B1")).toEqual({ kind: "number", value: 0 });
    // The referenced cell itself is still empty.
    expect(s.getValue("A2")).toEqual({ kind: "empty" });
  });

  it("downstream references observe the materialized 0", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", "A2");
    s.setFormula("B2", "COUNT(B1)");
    s.setFormula("B3", "ISBLANK(B1)");
    s.setFormula("B4", "ISNUMBER(B1)");
    expect(s.getNumber("B2")).toBe(1);
    expect(s.getValue("B3")).toEqual({ kind: "boolean", value: false });
    expect(s.getValue("B4")).toEqual({ kind: "boolean", value: true });
  });

  it("comparisons and concatenation keep their empty semantics", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", "A2=0");
    s.setFormula("B2", 'A2=""');
    s.setFormula("B3", "A2=FALSE");
    s.setFormula("B4", 'A2&"x"');
    s.setFormula("B5", "A2+1");
    expect(s.getValue("B1")).toEqual({ kind: "boolean", value: true });
    expect(s.getValue("B2")).toEqual({ kind: "boolean", value: true });
    expect(s.getValue("B3")).toEqual({ kind: "boolean", value: true });
    expect(s.getValue("B4")).toEqual({ kind: "string", value: "x" });
    expect(s.getNumber("B5")).toBe(1);
  });

  it("range reads preserve emptiness for aggregates", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", "SUM(A1:A3)");
    s.setFormula("B2", "COUNT(A1:A3)");
    s.setFormula("B3", "COUNTBLANK(A1:A3)");
    s.setFormula("B4", "AVERAGE(A2)");
    s.setFormula("B5", "COUNTA(A2)");
    expect(s.getNumber("B1")).toBe(12);
    expect(s.getNumber("B2")).toBe(2);
    expect(s.getNumber("B3")).toBe(1);
    expect(s.getValue("B4")).toEqual({ kind: "error", code: "#DIV/0!" });
    expect(s.getNumber("B5")).toBe(0);
  });

  it("INDEX and INDIRECT to a blank cell materialize 0", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", "INDEX(A1:A3,2)");
    s.setFormula("B2", 'INDIRECT("A2")');
    s.setFormula("B3", 'INDIRECT("A"&ROW()+100)');
    expect(s.getNumber("B1")).toBe(0);
    expect(s.getNumber("B2")).toBe(0);
    expect(s.getNumber("B3")).toBe(0);
  });

  it("spilled blanks materialize 0; spill reads count them", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", "A1:A3");
    expect(s.getNumber("B1")).toBe(5);
    expect(s.getNumber("B2")).toBe(0);
    expect(s.getNumber("B3")).toBe(7);
    s.setFormula("C1", "COUNT(B1#)");
    s.setFormula("C2", "COUNTBLANK(B1#)");
    expect(s.getNumber("C1")).toBe(3);
    expect(s.getNumber("C2")).toBe(0);
  });

  it("empty string results stay text, not 0", () => {
    const wb = base();
    const s = wb.sheet("Sheet1");
    s.setFormula("B1", '""');
    s.setFormula("B2", "B1");
    s.setFormula("B3", "COUNT(B1)");
    s.setFormula("B4", "COUNTA(B1)");
    expect(s.getValue("B1")).toEqual({ kind: "string", value: "" });
    expect(s.getValue("B2")).toEqual({ kind: "string", value: "" });
    expect(s.getNumber("B3")).toBe(0);
    expect(s.getNumber("B4")).toBe(1);
  });

  it("evaluateFormula materializes like a stored result", () => {
    const wb = base();
    expect(wb.evaluateFormula("A2")).toEqual({ kind: "number", value: 0 });
    expect(wb.evaluateFormula('A2&"x"')).toEqual({ kind: "string", value: "x" });
  });
});
