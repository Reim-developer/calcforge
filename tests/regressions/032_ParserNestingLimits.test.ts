/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 032: parser nesting limits.
 *
 * Deeply nested formulas overflowed the host stack with a raw
 * RangeError: 10,000 parentheses, nested calls, and unary minus
 * inside array constants recursed without bound in recursive
 * descent, and long operator chains built left-deep ASTs that
 * later overflowed the evaluator and precedent walkers. The
 * parser now caps syntactic nesting at 256 and AST depth at
 * 1024, failing with FormulaParseError.
 */
import { describe, expect, it } from "vitest";
import { FormulaParseError, parseFormula, Workbook } from "calcforge";

describe("regression 032: parser nesting limits", () => {
  it("10,000 parentheses fail with FormulaParseError, not RangeError", () => {
    const src = `${"(".repeat(10_000)}1${")".repeat(10_000)}`;
    expect(() => parseFormula(src)).toThrow(FormulaParseError);
  });

  it("10,000 nested calls fail with FormulaParseError", () => {
    const src = `${"ABS(".repeat(10_000)}1${")".repeat(10_000)}`;
    expect(() => parseFormula(src)).toThrow(FormulaParseError);
  });

  it("10,000 unary minus signs fail with FormulaParseError", () => {
    expect(() => parseFormula(`${"-".repeat(10_000)}1`)).toThrow(FormulaParseError);
  });

  it("10,000 unary minus signs in an array constant fail typed", () => {
    expect(() => parseFormula(`{${"-".repeat(10_000)}1}`)).toThrow(FormulaParseError);
  });

  it("a 100,000-term operator chain exceeds the AST depth limit", () => {
    expect(() => parseFormula(`1${"+1".repeat(100_000)}`)).toThrow(FormulaParseError);
  });

  it("moderate nesting still parses and evaluates", () => {
    const src = `${"(".repeat(100)}1+2${")".repeat(100)}`;
    expect(parseFormula(src).type).toBe("binary");
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", `${"ABS(".repeat(50)}-3${")".repeat(50)}`);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 3 });
    wb.setFormula("Sheet1", "A2", `1${"+1".repeat(500)}`);
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 501 });
  });

  it("an over-deep formula in a cell reads #NAME?, never throws", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", `${"(".repeat(10_000)}1${")".repeat(10_000)}`);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "error", code: "#NAME?" });
  });
});
