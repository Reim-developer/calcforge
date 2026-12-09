/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 011: broadcasting mismatched array dimensions pads the
 * shorter operand with #N/A (Excel rule), in operators and in lifted
 * scalar functions. A length-1 axis repeats instead of padding.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 011: broadcasting mismatch pads #N/A", () => {
  it("array + shorter array pads with #N/A", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "{1;2;3}+{10;20}");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 11 });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 22 });
    expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "error", code: "#N/A" });
  });

  it("lifted scalar functions pad with #N/A", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "POWER({2;3;4},{2;2})");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 4 });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 9 });
    expect(wb.getValue("Sheet1", "A3")).toEqual({ kind: "error", code: "#N/A" });
  });

  it("a length-1 axis repeats across the other axis", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "{1;2}*{10,100}");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 10 });
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 100 });
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 20 });
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "number", value: 200 });
  });

  it("#N/A padding propagates through SUM as #N/A", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "SUM({1;2;3}+{10;20})");
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#N/A" });
  });
});
