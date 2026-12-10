/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Examples are executable modules. Each example asserts its expected
 * output internally; this suite imports and runs every example so a
 * broken example fails CI like any test.
 */
import { describe, expect, it } from "vitest";
import { run as basic } from "../examples/basic";
import { run as criteria } from "../examples/criteria";
import { run as dates } from "../examples/dates";
import { run as dynamicArrays } from "../examples/dynamic-arrays";
import { run as errorsAndCycles } from "../examples/errors-and-cycles";
import { run as lookup } from "../examples/lookup-and-custom-functions";
import { run as referenceOperators } from "../examples/reference-operators";
import { run as statistics } from "../examples/statistics";
import { run as text } from "../examples/text";
import { run as volatile } from "../examples/volatile";
import { run as xlsx } from "../examples/xlsx";
import { run as xlsxLayout } from "../examples/xlsx-layout";

describe("examples", () => {
  it("basic", () => {
    expect(basic()).toEqual([
      "Widget revenue: 1900",
      "Gadget revenue: 1080",
      "Total: 2980",
      "Tax: 298",
      "Grand total: 3278",
      "Verdict: strong quarter",
    ]);
  });
  it("lookup-and-custom-functions", () => {
    expect(lookup()).toContain("banana price: 20");
  });
  it("criteria", () => {
    expect(criteria()).toContain("XLOOKUP tier for 320: pro");
  });
  it("dates", () => {
    expect(dates()).toContain("2024-01-15 serial: 45306");
  });
  it("text", () => {
    expect(text()).toContain("TEXTJOIN: a-b");
  });
  it("statistics", () => {
    expect(statistics()).toContain("SUMIFS 15..45: 90");
  });
  it("errors-and-cycles", () => {
    expect(errorsAndCycles()).toContain("After breaking the cycle, B1: 6");
  });
  it("xlsx", () => {
    expect(xlsx()).toContain("Formula cells checked: 40, mismatches: 0");
  });
  it("xlsx-layout", () => {
    expect(xlsxLayout()).toContain("Merges: A1:C1");
  });
  it("dynamic-arrays", () => {
    expect(dynamicArrays()).toEqual([
      "Top product: Widget",
      "Runner-up: Gizmo",
      "Units in spill: 200",
      "After Gadget sells 200: 400",
      "Blocked spill: #SPILL!",
      "Recovered: Gadget",
    ]);
  });
  it("volatile", () => {
    expect(volatile()).toContain("INDIRECT(B1) after re-target: 30");
  });
  it("reference-operators", () => {
    expect(referenceOperators()).toContain("Union SUM: 140");
  });
});
