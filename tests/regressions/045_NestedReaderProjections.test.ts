/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 045: readers nested inside an anchor's
 * re-evaluation see its previous projections.
 *
 * While a spill-cycle anchor re-evaluated, its claim was
 * torn down first, so a reader materialized during that
 * evaluation read the spill cells as empty. The re-claim
 * then matched the previous claim and dirtied nobody, so
 * the reader kept the stale empty read (#REF! instead of
 * #VALUE!). The claim now stays in place during evaluation:
 * nested readers see the previous projections, the anchor's
 * own reads bypass them (regression 039), and a changed
 * claim re-dirties readers as before.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function build(editAfter: boolean): Workbook {
  const wb = new Workbook();
  wb.addSheet("Sheet2");
  wb.addSheet("My Sheet");
  wb.setFormula("Sheet1", "A2", "(-XLOOKUP(SUM(A1:D2 A1:E2),'My Sheet'!E1:D1,'My Sheet'!E1:D1))");
  wb.setFormula("Sheet2", "A1", "FACT(Sheet1:Sheet2!A1:A2)");
  wb.setCell("Sheet1", "A1", "Item");
  wb.setCell("Sheet1", "B1", "Qty");
  wb.setCell("Sheet1", "C1", "Amount");
  wb.addTable("Sheet1", "Sales", "A1:C5", { headerRow: true, totalsRow: true });
  wb.defineLambda("FACT", "LAMBDA(n,IF(n<=1,1,n*FACT(n-1)))");
  if (!editAfter) {
    wb.setFormula(
      "My Sheet",
      "A1",
      "((IFERROR(Sheet2!A2,Sheet1:Sheet2!A2:A2)+(A2+A2#))+(SUM((A2:A2,A2:A2))+SUM(A1:A1 A2:A2)))",
    );
    wb.setCell("Sheet1", "B2", 0);
    wb.setCell("Sheet1", "A3", 0);
  }
  wb.recalculate();
  if (editAfter) {
    wb.setFormula(
      "My Sheet",
      "A1",
      "((IFERROR(Sheet2!A2,Sheet1:Sheet2!A2:A2)+(A2+A2#))+(SUM((A2:A2,A2:A2))+SUM(A1:A1 A2:A2)))",
    );
    wb.getValue("My Sheet", "A1");
    wb.setCell("Sheet1", "B2", 0);
    wb.getValue("Sheet1", "B2");
    wb.setCell("Sheet1", "A3", 0);
    wb.getValue("Sheet1", "A3");
    wb.recalculate();
  }
  return wb;
}

describe("regression 045: nested readers see previous projections", () => {
  it("the reader settles on #VALUE!, not a stale #REF!", () => {
    const wb = build(true);
    expect(wb.getValue("My Sheet", "A1")).toEqual({ kind: "error", code: "#VALUE!" });
    expect(wb.getValue("Sheet2", "A2")).toEqual({ kind: "error", code: "#CYCLE!" });
  });

  it("incremental and from-scratch evaluation agree", () => {
    const incremental = build(true);
    const rebuilt = build(false);
    for (const [sheet, address] of [
      ["My Sheet", "A1"],
      ["Sheet2", "A1"],
      ["Sheet2", "A2"],
      ["Sheet1", "A2"],
    ] as const) {
      expect(incremental.getValue(sheet, address)).toEqual(rebuilt.getValue(sheet, address));
    }
  });
});
