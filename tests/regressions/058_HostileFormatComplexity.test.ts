/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 058: hostile format/pattern complexity.
 *
 * Fraction formats were matched with a regular expression whose two
 * adjacent placeholder groups split a long placeholder run in every
 * possible way (cubic time when no usable "/" followed), and the
 * denominator placeholder count k enumerated 10^k candidate
 * denominators (nine "?" exhausted memory). The same class existed
 * in wildcard matching ("*a*a*...*b" translated to a backtracking
 * RegExp) and in numeric-text parsing (adjacent digit groups).
 * Each case below is sized so the old implementation takes seconds
 * or worse, while the fixed one answers in milliseconds; the time
 * bounds are generous so they only fail on the old complexity.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function evaluate(formula: string): unknown {
  const wb = new Workbook();
  const sheet = wb.sheet("Sheet1");
  sheet.setFormula("A1", formula);
  const v = sheet.getValue("A1");
  return v.kind === "string" || v.kind === "number" ? v.value : v;
}

function timed(formula: string): { value: unknown; elapsedMs: number } {
  const start = performance.now();
  const value = evaluate(formula);
  return { value, elapsedMs: performance.now() - start };
}

describe("regression 058: hostile format complexity", () => {
  it("long placeholder run with no usable slash is linear", () => {
    const attack = timed(`=TEXT(1.5,"/${"?".repeat(2000)}")`);
    expect(attack.elapsedMs).toBeLessThan(1000);
    const control = timed(`=TEXT(1.5,"/${"x".repeat(2000)}")`);
    expect(control.elapsedMs).toBeLessThan(1000);
  });

  it("long denominator placeholders complete with the exact fraction", () => {
    // Nine "?" previously built a 10^9-entry candidate array.
    const nine = timed(`=TEXT(0.123456789,"?/${"?".repeat(9)}")`);
    expect(nine.elapsedMs).toBeLessThan(1000);
    expect(String(nine.value).trim()).toBe("13566680/109890109");
    const thirty = timed(`=TEXT(1.5,"?/${"?".repeat(30)}")`);
    expect(thirty.elapsedMs).toBeLessThan(1000);
    expect(String(thirty.value).replace(/ /g, "")).toBe("3/2");
  });

  it("fraction pattern equivalence cases", () => {
    expect(evaluate('=TEXT(1.5,"# ?/?")')).toBe("1 1/2");
    // A single run before the slash splits: integer pattern is all
    // but the last character.
    expect(evaluate('=TEXT(1.5,"??/??")')).toBe("1  1/ 2");
    // Whitespace before the run starts the match earlier: no integer
    // pattern, the whole run is the numerator, improper fraction.
    expect(evaluate('=TEXT(1.5," ??/??")')).toBe(" 3/ 2");
    expect(evaluate('=TEXT(2.5,"?/?")')).toBe("5/2");
    expect(evaluate('=TEXT(0.4,"?/8")')).toBe("3/8");
    expect(evaluate('=TEXT(0.5,"?/0")')).toBe("0");
    expect(evaluate('=TEXT(0.3333,"?/??")')).toBe(" 1/ 3");
  });

  it("wildcard patterns do not backtrack combinatorially", () => {
    const pattern = `${"*a".repeat(20)}*b`;
    const wb = new Workbook();
    const sheet = wb.sheet("Sheet1");
    sheet.setCell("A1", "a".repeat(60));
    sheet.setCell("A2", `${"a".repeat(60)}b`);
    sheet.setCell("B1", pattern);
    sheet.setFormula("C1", "=COUNTIF(A1,B1)");
    sheet.setFormula("C2", "=COUNTIF(A2,B1)");
    const start = performance.now();
    expect(sheet.getValue("C1")).toEqual({ kind: "number", value: 0 });
    expect(sheet.getValue("C2")).toEqual({ kind: "number", value: 1 });
    expect(performance.now() - start).toBeLessThan(1000);
    const search = timed(`=SEARCH("${pattern}","${"a".repeat(60)}")`);
    expect(search.elapsedMs).toBeLessThan(1000);
    expect(search.value).toEqual({ kind: "error", code: "#VALUE!" });
    expect(evaluate(`=SEARCH("${pattern}","${"a".repeat(60)}b")`)).toBe(1);
  });

  it("long numeric text with a failing suffix is linear", () => {
    const result = timed(`=VALUE("${"1".repeat(30000)}x")`);
    expect(result.elapsedMs).toBeLessThan(1000);
    expect(result.value).toEqual({ kind: "error", code: "#VALUE!" });
  });

  it("decimal places beyond the toFixed limit do not throw", () => {
    const value = evaluate(`=TEXT(1.5,"0.${"0".repeat(200)}")`);
    expect(String(value)).toHaveLength(202);
    expect(String(value).startsWith("1.5000")).toBe(true);
  });
});
