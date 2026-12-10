/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 038: cycle membership is precedent-based and
 * order-independent.
 *
 * Cycle detection used to be purely dynamic: a cell was a cycle
 * member only when evaluation actually read it while it was
 * evaluating, and the membership flag was consumed by the first
 * evaluation. A member re-dirtied and re-evaluated inside the
 * same batch lost the flag, so a cyclic cell could report
 * #CYCLE! after incremental edits but #NAME? from scratch
 * (its own error winning once the cycle override was gone).
 * Cycle membership is now computed from the precedent graph:
 * every cell of a strongly connected precedent component is
 * #CYCLE!, as in Excel, including cycles through untaken IF
 * branches. Dynamic cycles (INDIRECT, spill feedback) are
 * still caught by the evaluating stack.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

const CYCLE = { kind: "error", code: "#CYCLE!" } as const;

describe("regression 038: precedent-based cycle membership", () => {
  it("a cycle member's own error does not outrank the cycle", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", "B1+LAMBDA(r,r)(1)");
    wb.setFormula("Sheet1", "B1", "SUM(A1:B1)");
    expect(wb.getValue("Sheet1", "A1")).toEqual(CYCLE);
    expect(wb.getValue("Sheet1", "B1")).toEqual(CYCLE);
  });

  it("incremental and from-scratch evaluation agree on cycles", () => {
    const incremental = new Workbook();
    incremental.setFormula("Sheet1", "A1", "B1+LAMBDA(r,r)(1)");
    incremental.getValue("Sheet1", "A1");
    incremental.setFormula("Sheet1", "B1", "SUM(A1:B1)");
    incremental.getValue("Sheet1", "B1");
    incremental.recalculate();

    const rebuilt = new Workbook();
    rebuilt.setFormula("Sheet1", "B1", "SUM(A1:B1)");
    rebuilt.setFormula("Sheet1", "A1", "B1+LAMBDA(r,r)(1)");
    rebuilt.recalculate();

    for (const address of ["A1", "B1"]) {
      expect(incremental.getValue("Sheet1", address)).toEqual(rebuilt.getValue("Sheet1", address));
      expect(rebuilt.getValue("Sheet1", address)).toEqual(CYCLE);
    }
  });

  it("a cycle through an untaken IF branch is still a cycle", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", "IF(FALSE,A1,1)");
    expect(wb.getValue("Sheet1", "A1")).toEqual(CYCLE);
  });

  it("downstream cells read the cycle error as a value", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", "A2+1");
    wb.setFormula("Sheet1", "A2", "A1+1");
    wb.setFormula("Sheet1", "B1", "IFERROR(A1,42)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 42 });
  });

  it("breaking a cycle restores values", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "A1", "A2+1");
    wb.setFormula("Sheet1", "A2", "A1+1");
    expect(wb.getValue("Sheet1", "A1")).toEqual(CYCLE);
    wb.setCell("Sheet1", "A2", 5);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 6 });
  });
});
