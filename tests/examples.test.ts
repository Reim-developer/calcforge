/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Examples are standalone programs: each builds a workbook, computes,
 * and prints its results. This suite executes every example and
 * asserts its exact stdout, so a broken example fails CI like any
 * test. The expected lines are the values the examples have always
 * computed; the assertions live here, not in the examples.
 */
import { describe, expect, it, vi } from "vitest";

async function runExample(name: string): Promise<string[]> {
  const lines: string[] = [];
  const spy = vi.spyOn(console, "log").mockImplementation((...args: unknown[]) => {
    lines.push(args.map(String).join(" "));
  });
  try {
    vi.resetModules();
    await import(`../examples/${name}.ts`);
  } finally {
    spy.mockRestore();
  }
  return lines;
}

describe("examples", () => {
  it("basic", async () => {
    expect(await runExample("basic")).toEqual([
      "Widget revenue: 1140",
      "Gadget revenue: 1080",
      "Total: 2220",
      "Tax: 222",
      "Grand total: 2442",
      "Verdict: strong quarter",
      "Widget revenue: 1900",
      "Gadget revenue: 1080",
      "Total: 2980",
      "Tax: 298",
      "Grand total: 3278",
      "Verdict: strong quarter",
    ]);
  });

  it("criteria", async () => {
    expect(await runExample("criteria")).toEqual([
      "SUMIF North: 320",
      "COUNTIFS S* over 100: 1",
      "MAXIFS South: 150",
      "AVERAGEIFS North over 150: 200",
      "COUNTIF not North: 3",
      "XLOOKUP tier for 320: pro",
      "XMATCH 250: 3",
      "XLOOKUP pro row: 250, pro",
    ]);
  });

  it("dates", async () => {
    expect(await runExample("dates")).toEqual([
      "2024-01-15 serial: 45306",
      "Year: 2024",
      "Month: 1",
      "Day: 15",
      "1900-02-29 serial: 60",
      "1900-03-01 serial: 61",
      "EDATE +1 month: 45351",
      "EOMONTH Feb 2024: 45351",
      "DATEDIF years: 4",
      "Formatted: 2024-01-15",
    ]);
  });

  it("dynamic-arrays", async () => {
    expect(await runExample("dynamic-arrays")).toEqual([
      "Top product: Widget",
      "Top units: 120",
      "Runner-up: Gizmo",
      "Units in spill: 200",
      "After Gadget sells 200: 400",
      "Top product now: Gadget",
      "Blocked spill: #SPILL!",
      "Recovered: Gadget",
    ]);
  });

  it("errors-and-cycles", async () => {
    expect(await runExample("errors-and-cycles")).toEqual([
      '1/0: {"kind":"error","code":"#DIV/0!"}',
      "IFERROR: caught",
      'SQRT(-1): {"kind":"error","code":"#NUM!"}',
      'NOSUCHFN(1): {"kind":"error","code":"#NAME?"}',
      'Cycle B1: {"kind":"error","code":"#CYCLE!"}',
      'Cycle B2: {"kind":"error","code":"#CYCLE!"}',
      "ISERROR(A1): true",
      "After breaking the cycle, B1: 6",
    ]);
  });

  it("lambda", async () => {
    expect(await runExample("lambda")).toEqual([
      "Total with tax (LET): 66",
      "FACTORIAL(6): 720",
      "Sum of squares (MAP): 1400",
      "Product (REDUCE): 6000",
      "Running totals (SCAN): 10, 30, 60",
      "Row revenues (BYROW): 20, 60, 120",
      "Lambda cell value: #CALC!",
      "Lambda cell H1(21): 42",
      "Optional param omitted: 10",
      "Optional param given: 8",
    ]);
  });

  it("lookup-and-custom-functions", async () => {
    expect(await runExample("lookup-and-custom-functions")).toEqual([
      "banana price: 20",
      "cherry price: 30",
      "items over 15: 2",
      "sum over 15: 50",
      "discounted: 45",
      "fig lookup: not stocked",
    ]);
  });

  it("reference-operators", async () => {
    expect(await runExample("reference-operators")).toEqual([
      "Intersection SUM: 110",
      "Union SUM: 140",
      "INDEX area 2: 60",
      "Empty intersection: #NULL!",
      "Spilled intersection: 20, 50",
    ]);
  });

  it("statistics", async () => {
    expect(await runExample("statistics")).toEqual([
      "AVERAGE: 30",
      "MEDIAN: 30",
      "COUNTIF >25: 3",
      "SUMIFS 15..45: 90",
      "STDEV.P: 14.142135623730951",
      "LARGE 2nd: 40",
    ]);
  });

  it("tables", async () => {
    expect(await runExample("tables")).toEqual([
      "Table ref: A1:C5",
      "Totals Qty (sum): 12",
      "Totals Price (average): 20",
      "SUM(Sales[Qty]): 12",
      "SUM(Sales[[#Data],[Qty]:[Price]]): 72",
      "Pear revenue (this row): 80",
      "Appended at row: 5",
      "Table ref after append: A1:C6",
      "Totals Qty after append: 19",
      "SUM(Sales[Qty]) after append: 19",
    ]);
  });

  it("text", async () => {
    expect(await runExample("text")).toEqual([
      "UPPER: HELLO WORLD",
      "MID: World",
      "TEXTJOIN: a-b",
      "SUBSTITUTE: Hello calcforge",
      "TEXT: 1,234.50",
      "TEXT percent: 50%",
      "LEN: 11",
      "TEXTSPLIT: red, green, blue",
      "TEXTBEFORE: report-2026",
      "TEXTAFTER: final",
    ]);
  });

  it("volatile", async () => {
    expect(await runExample("volatile")).toEqual([
      "Hour at 09:30: 9.5",
      "RAND: 0.42",
      "INDIRECT(B1): 20",
      "SUM(OFFSET(A1,0,0,3)): 60",
      "C4*2: 40",
      "INDIRECT(B1) after re-target: 30",
      "C4*2 after re-target: 60",
      "Hour at 18:00: 18",
    ]);
  });

  it("xlsx", async () => {
    expect(await runExample("xlsx")).toEqual([
      "Sheets: Sheet1",
      "Cells: 45",
      "Formula cells checked: 40, mismatches: 0",
    ]);
  });

  it("xlsx-layout", async () => {
    expect(await runExample("xlsx-layout")).toEqual([
      "Covered cell B1 kind: empty",
      "Total qty: 7",
      "Title after round-trip: Quarterly report",
      "Merges: A1:C1",
      "Frozen panes: A3",
      "Column A width: 24",
      "Row 1 height: 30",
    ]);
  });

  it("xlsx-write", async () => {
    const lines = await runExample("xlsx-write");
    expect(lines.slice(1)).toEqual([
      "SUM(Sales[Qty]) after round-trip: 7",
      "Totals row after round-trip: 7",
      "Number format after round-trip: yyyy-mm-dd",
      "Table ref after round-trip: A1:B4",
      "Byte-identical rewrite: true",
    ]);
    // The byte count is deterministic (fixed ZIP timestamps) but is
    // an artifact size, not a computed value; assert its shape.
    expect(lines[0]).toMatch(/^XLSX size: \d+ bytes$/);
  });
});
