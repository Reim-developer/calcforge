/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 017: volatile dirty propagation.
 *
 * A cell containing a volatile function re-evaluates on every
 * recalculation pass, and its dependents must re-evaluate with it.
 * Previously only the volatile cell itself was refreshed, leaving
 * dependents stale. The injectable clock and random source make
 * the behavior deterministic.
 */
import { describe, expect, it } from "vitest";
import { Workbook } from "calcforge";

describe("regression 017: volatile dirty propagation", () => {
  it("dependents of TODAY refresh after the clock advances", () => {
    let now = new Date(2026, 11, 10, 12, 0, 0);
    const wb = new Workbook({ now: () => now });
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "TODAY()");
    s.setFormula("B1", "A1-DATE(2026,12,10)+1");
    expect(s.getNumber("B1")).toBe(1);

    now = new Date(2026, 11, 11, 12, 0, 0);
    wb.recalculate();
    expect(s.getNumber("B1")).toBe(2);
  });

  it("an unrelated edit refreshes volatile dependents on read", () => {
    let now = new Date(2026, 11, 10, 12, 0, 0);
    const wb = new Workbook({ now: () => now });
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "NOW()-TODAY()");
    s.setFormula("B1", "A1*24");
    expect(s.getNumber("B1")).toBe(12);

    now = new Date(2026, 11, 10, 18, 0, 0);
    s.setCell("Z1", 1);
    expect(s.getNumber("B1")).toBe(18);
  });

  it("RAND re-evaluates per recalculation from the injected source", () => {
    const sequence = [0.25, 0.5, 0.75];
    let i = 0;
    const wb = new Workbook({
      random: () => {
        const v = sequence[i % sequence.length] ?? 0;
        i += 1;
        return v;
      },
    });
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "RAND()");
    s.setFormula("B1", "A1*100");
    expect(s.getNumber("B1")).toBe(25);
    wb.recalculate();
    expect(s.getNumber("B1")).toBe(50);
    wb.recalculate();
    expect(s.getNumber("B1")).toBe(75);
  });

  it("volatileRecalc false keeps dependents cached until dirtied", () => {
    let now = new Date(2026, 11, 10, 12, 0, 0);
    const wb = new Workbook({ now: () => now, volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "TODAY()");
    s.setFormula("B1", "A1-DATE(2026,12,10)+1");
    expect(s.getNumber("B1")).toBe(1);
    now = new Date(2026, 11, 12, 12, 0, 0);
    wb.recalculate();
    expect(s.getNumber("B1")).toBe(1);
  });
});
