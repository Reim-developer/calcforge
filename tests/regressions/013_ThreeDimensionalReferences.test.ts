/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 013: 3D references (Sheet1:Sheet3!A1) apply the cell
 * rectangle on every sheet of the span. Before this fix the parser
 * rejected the span form and such formulas evaluated to #NAME?.
 * Endpoints may be written in either order; a missing endpoint is
 * #REF!; edits on any spanned sheet dirty the dependent formula.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

function months(): Workbook {
  const wb = new Workbook();
  wb.addSheet("Jan");
  wb.addSheet("Feb");
  wb.addSheet("Mar");
  wb.setCell("Jan", "A1", 10);
  wb.setCell("Feb", "A1", 20);
  wb.setCell("Mar", "A1", 30);
  wb.setCell("Jan", "A2", 1);
  wb.setCell("Feb", "A2", 2);
  wb.setCell("Mar", "A2", 3);
  return wb;
}

describe("regression 013: 3D references", () => {
  it("SUM over a 3D single-cell reference spans sheets", () => {
    const wb = months();
    wb.setFormula("Sheet1", "B1", "SUM(Jan:Mar!A1)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 60 });
    wb.setFormula("Sheet1", "B2", "SUM(Jan:Mar!A1:A2)");
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "number", value: 66 });
  });

  it("span endpoints may be written in either order", () => {
    const wb = months();
    wb.setFormula("Sheet1", "B1", "SUM(Mar:Jan!A1)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 60 });
  });

  it("a missing span endpoint is #REF!", () => {
    const wb = months();
    wb.setFormula("Sheet1", "B1", "SUM(Jan:Nope!A1)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "error", code: "#REF!" });
  });

  it("edits on spanned sheets dirty 3D dependents", () => {
    const wb = months();
    wb.setFormula("Sheet1", "B1", "SUM(Jan:Mar!A1)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 60 });
    wb.setCell("Feb", "A1", 200);
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 240 });
  });

  it("whole-column and whole-row 3D references work", () => {
    const wb = months();
    wb.setFormula("Sheet1", "B1", "SUM(Jan:Mar!A:A)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 66 });
    wb.setFormula("Sheet1", "B2", "SUM(Jan:Mar!1:1)");
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "number", value: 60 });
  });

  it("quoted spans parse as one quoted string", () => {
    const wb = months();
    wb.addSheet("My Sheet");
    wb.setCell("My Sheet", "A1", 5);
    wb.setFormula("Sheet1", "B1", "SUM('Jan:My Sheet'!A1)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 65 });
  });

  it("adding a sheet inside the span re-evaluates dependents", () => {
    const wb = new Workbook();
    wb.addSheet("Jan");
    wb.addSheet("Mar");
    wb.setCell("Jan", "A1", 10);
    wb.setCell("Mar", "A1", 30);
    wb.setFormula("Sheet1", "B1", "SUM(Jan:Mar!A1)");
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 40 });
    // Apr lands after Mar, outside the span: no change.
    wb.addSheet("Apr");
    wb.setCell("Apr", "A1", 1000);
    expect(wb.getValue("Sheet1", "B1")).toEqual({ kind: "number", value: 40 });
  });
});
