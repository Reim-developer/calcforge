/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 025: sheet layout model (merges, freeze panes,
 * column widths, row heights).
 *
 * No layout state existed. The cases pin the merge contract:
 * the top-left cell keeps its content, covered cells are
 * cleared and read as empty, writes to covered cells throw,
 * overlapping merges and tables are rejected, merged cells
 * obstruct spills until unmerged, and layout appears in the
 * workbook snapshot for the XLSX writer.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 025: sheet layout", () => {
  it("merge keeps the top-left value and clears covered cells", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "title");
    s.setCell("B1", "lost");
    s.setFormula("A2", "1+1");
    s.merge("A1:B2");
    expect(s.merges()).toEqual(["A1:B2"]);
    expect(s.getString("A1")).toBe("title");
    expect(s.getValue("B1")).toEqual({ kind: "empty" });
    expect(s.getValue("A2")).toEqual({ kind: "empty" });
    expect(s.getFormula("A2")).toBeUndefined();
    // References to covered cells see empty (scalar 0).
    s.setFormula("D1", "B1+5");
    expect(s.getNumber("D1")).toBe(5);
    s.setFormula("D2", "SUM(A1:B2)");
    expect(s.getNumber("D2")).toBe(0);
  });

  it("writes to covered cells throw; anchor writes work", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.merge("A1:C1");
    expect(() => s.setCell("B1", 1)).toThrow(/covered by merged range/);
    expect(() => s.setFormula("C1", "1+1")).toThrow(/covered by merged range/);
    s.setCell("A1", "ok");
    expect(s.getString("A1")).toBe("ok");
  });

  it("invalid and overlapping merges are rejected", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    expect(() => s.merge("A1")).toThrow(/at least two cells/);
    expect(() => s.merge("nonsense")).toThrow(/invalid merge range/);
    s.merge("A1:B2");
    expect(() => s.merge("B2:C3")).toThrow(/overlaps merged range/);
    expect(() => s.unmerge("A1:B3")).toThrow(/no merged range matches/);
    s.unmerge("A1:B2");
    expect(s.merges()).toEqual([]);
    s.setCell("B2", 7);
    expect(s.getNumber("B2")).toBe(7);
  });

  it("merges and tables reject each other", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", "h");
    s.addTable("T", "A1:B3");
    expect(() => s.merge("B2:C4")).toThrow(/overlaps table/);
    s.merge("D1:E2");
    expect(() => s.addTable("U", "E1:F3")).toThrow(/overlaps merged range/);
  });

  it("merged cells obstruct spills until unmerged", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.merge("C1:D1");
    s.setFormula("B1", "{1,2}");
    expect(s.getValue("B1")).toEqual({ kind: "error", code: "#SPILL!" });
    s.unmerge("C1:D1");
    expect(s.getNumber("B1")).toBe(1);
    expect(s.getNumber("C1")).toBe(2);
  });

  it("a formula in a merge anchor cannot spill over covered cells", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.merge("A1:B1");
    s.setFormula("A1", "{1,2}");
    expect(s.getValue("A1")).toEqual({ kind: "error", code: "#SPILL!" });
  });

  it("freeze panes and dimensions round-trip through the snapshot", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.freezePanes("C3");
    expect(s.frozenPanes()).toBe("C3");
    s.freezePanes("A1");
    expect(s.frozenPanes()).toBeUndefined();
    s.freezePanes("B2");
    s.setColumnWidth("B", 24.5);
    s.setColumnWidth(4, 10);
    s.setRowHeight(3, 30);
    expect(s.getColumnWidth("B")).toBe(24.5);
    expect(s.getColumnWidth("D")).toBe(10);
    expect(s.getRowHeight(3)).toBe(30);
    expect(() => s.setColumnWidth("B", 0)).toThrow(/invalid column width/);
    expect(() => s.setRowHeight(0, 10)).toThrow(/invalid row/);
    s.setColumnWidth("D", undefined);
    expect(s.getColumnWidth("D")).toBeUndefined();
    const snap = wb.snapshot().sheets[0];
    expect(snap?.frozenPanes).toBe("B2");
    expect(snap?.columnWidths).toEqual([{ column: 2, width: 24.5 }]);
    expect(snap?.rowHeights).toEqual([{ row: 3, height: 30 }]);
  });
});
