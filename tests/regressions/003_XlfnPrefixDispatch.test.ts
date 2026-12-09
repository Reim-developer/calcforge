/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 003: XLSX files store post-2007 functions with an _xlfn.
 * prefix (for example _xlfn.TEXTJOIN, _xlfn.STDEV.S). The parser kept
 * the prefix in the function name, so such formulas evaluated to
 * #NAME? instead of dispatching. Caught while building the
 * differential corpus, whose generator emits _xlfn.-prefixed names
 * as the XLSX format requires.
 * Fix: strip _xlfn. / _xlfn._xlws. prefixes in src/parser.ts.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "../../src/index.js";

describe("regression 003: _xlfn. function prefixes dispatch", () => {
  it("_xlfn.TEXTJOIN evaluates", () => {
    const wb = new Workbook();
    expect(wb.evaluateFormula('_xlfn.TEXTJOIN("-",TRUE,"a","b")')).toEqual({
      kind: "string",
      value: "a-b",
    });
  });
  it("_xlfn.STDEV.S evaluates", () => {
    const wb = new Workbook();
    const v = wb.evaluateFormula("_xlfn.STDEV.S(1,2,3)");
    expect(v.kind).toBe("number");
  });
});
