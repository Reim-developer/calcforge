/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 057: an invalid LET name is #NAME?, not a
 * self-cycle.
 *
 * The parser reads a LET binding name like RC as a
 * reference to the origin cell (R1C1-style). Precedent
 * collection counted the body's RC occurrence as a cell
 * precedent of the LET cell itself, so precedent-based
 * cycle membership overrode the #NAME? that LET
 * evaluation reports for the invalid binding name with
 * #CYCLE!. Body occurrences of an invalid binding name
 * are occurrences of that local, not precedents, and are
 * now suppressed in precedent collection (the same for
 * invalid LAMBDA parameters).
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 057: invalid LET names report #NAME?", () => {
  it("LET(RC,5,RC) is #NAME?", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D5", "LET(RC,5,RC)");
    expect(wb.getValue("Sheet1", "D5")).toEqual({ kind: "error", code: "#NAME?" });
  });

  it("LET(A1,5,A1) is #NAME?", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D5", "LET(A1,5,A1)");
    expect(wb.getValue("Sheet1", "D5")).toEqual({ kind: "error", code: "#NAME?" });
  });

  it("a valid LET binding still evaluates", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D5", "LET(x,5,x+1)");
    expect(wb.getValue("Sheet1", "D5")).toEqual({ kind: "number", value: 6 });
  });

  it("a genuine self-reference through a binding value still cycles", () => {
    const wb = new Workbook();
    wb.setFormula("Sheet1", "D5", "LET(x,D5,x)");
    expect(wb.getValue("Sheet1", "D5")).toEqual({ kind: "error", code: "#CYCLE!" });
  });
});
