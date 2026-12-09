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
import { run as basic } from "../examples/basic.js";
import { run as dates } from "../examples/dates.js";
import { run as errorsAndCycles } from "../examples/errors-and-cycles.js";
import { run as lookup } from "../examples/lookup-and-custom-functions.js";
import { run as statistics } from "../examples/statistics.js";
import { run as text } from "../examples/text.js";
import { run as xlsx } from "../examples/xlsx.js";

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
});
