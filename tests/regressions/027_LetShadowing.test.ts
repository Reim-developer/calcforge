/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 027: LET shadowing.
 *
 * A LET name shadows a defined name and a registry function of
 * the same name inside its scope, and the shadowed name must not
 * become a precedent: editing the defined name's value must not
 * dirty the LET formula.
 */
import { describe, expect, it } from "vitest";
import { defaultRegistry, defineFunction, num, Workbook } from "calcforge";

describe("regression 027: LET shadowing", () => {
  it("LET shadows a defined name within scope only", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineName("RATE", 100);
    s.setFormula("A1", "LET(RATE,2,RATE+1)");
    s.setFormula("A2", "RATE+1");
    expect(s.getNumber("A1")).toBe(3);
    expect(s.getNumber("A2")).toBe(101);
  });

  it("LET shadows a registry function name", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setFormula("A1", "LET(SUM,5,SUM+1)");
    s.setFormula("A2", "SUM(1,2)");
    expect(s.getNumber("A1")).toBe(6);
    expect(s.getNumber("A2")).toBe(3);
  });

  it("a shadowed defined name is not a precedent of the LET formula", () => {
    let ticks = 0;
    const registry = defaultRegistry().register(
      defineFunction({
        name: "TICK",
        args: ["number"] as const,
        impl: (_ctx, x) => {
          ticks += 1;
          return num(x);
        },
      }),
    );
    const wb = new Workbook({ functions: registry, volatileRecalc: false });
    const s = wb.sheet("Sheet1");
    wb.defineName("RATE", 100);
    s.setFormula("A1", "TICK(LET(RATE,2,RATE+1))");
    expect(s.getNumber("A1")).toBe(3);
    expect(ticks).toBe(1);
    // RATE here is the LET binding, not the defined name: changing
    // the defined name must not re-evaluate A1.
    wb.defineName("RATE", 200);
    expect(s.getNumber("A1")).toBe(3);
    expect(ticks).toBe(1);
  });

  it("LAMBDA parameters shadow defined names", () => {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    wb.defineName("RATE", 100);
    s.setFormula("A1", "LAMBDA(RATE,RATE+1)(5)");
    expect(s.getNumber("A1")).toBe(6);
  });
});
