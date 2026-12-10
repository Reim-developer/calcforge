/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 044: speculative anchor materialization is not
 * a cycle.
 *
 * Reading a range evaluates dirty array-capable formulas
 * above-left of it, in case their spills cover the range.
 * That materialization is speculative: when the materialized
 * formula reads a cell that is mid-evaluation, the evaluating
 * stack contains a chain that is not a precedent cycle (the
 * range reader does not depend on the materialized formula
 * unless its spill actually covers the range). Cycle
 * membership used to be marked from that stack, so cells in
 * such chains reported #CYCLE! incrementally but their true
 * values from scratch. Membership now comes only from the
 * precedent-graph SCC; a mid-evaluation read yields a
 * provisional #CYCLE! and re-evaluation rounds settle the
 * true values.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(): Workbook {
  const wb = new Workbook();
  wb.addSheet("Sheet2");
  wb.addSheet("My Sheet");
  wb.setFormula("Sheet2", "A1", "Sheet1!A2+1");
  wb.setFormula("Sheet1", "A2", "SUM('My Sheet'!E1:D1)");
  wb.setFormula("My Sheet", "A1", "IFERROR(Sheet2!A1,7)+A2#");
  return wb;
}

describe("regression 044: speculative materialization is not a cycle", () => {
  it("the chain settles on its true values", () => {
    const wb = build();
    wb.recalculate();
    expect(wb.getValue("Sheet1", "A2")).toEqual({ kind: "number", value: 0 });
    expect(wb.getValue("Sheet2", "A1")).toEqual({ kind: "number", value: 1 });
    expect(wb.getValue("My Sheet", "A1")).toEqual({ kind: "error", code: "#REF!" });
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build();
    incremental.recalculate();
    incremental.setCell("Sheet1", "B2", 0);
    incremental.recalculate();
    const rebuilt = build();
    rebuilt.setCell("Sheet1", "B2", 0);
    rebuilt.recalculate();
    for (const [sheet, address] of [
      ["Sheet1", "A2"],
      ["Sheet2", "A1"],
      ["My Sheet", "A1"],
    ] as const) {
      expect(incremental.getValue(sheet, address)).toEqual(rebuilt.getValue(sheet, address));
    }
  });
});
