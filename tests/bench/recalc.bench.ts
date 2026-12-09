/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { describe, test } from "vitest";
import { Workbook } from "calcforge";

describe("recalculation", () => {
  test("recalculate", async ({ bench }) => {
    let tick = 0;

    const chain = new Workbook();
    const cs = chain.sheet("Sheet1");
    cs.setCell("A1", 1);
    for (let r = 2; r <= 1000; r += 1) cs.setFormula(`A${r}`, `A${r - 1}+1`);
    chain.recalculate();
    await bench("1000-cell chain, one input change", () => {
      tick += 1;
      cs.setCell("A1", tick);
      chain.recalculate();
    }).run();

    const wide = new Workbook();
    const ws = wide.sheet("Sheet1");
    for (let r = 1; r <= 500; r += 1) ws.setCell(`A${r}`, r);
    ws.setFormula("B1", "SUM(A1:A500)");
    ws.setFormula("B2", "AVERAGE(A1:A500)");
    wide.recalculate();
    await bench("wide range aggregate recalc", () => {
      tick += 1;
      ws.setCell("A250", tick);
      wide.recalculate();
    }).run();

    const spill = new Workbook();
    const ss = spill.sheet("Sheet1");
    for (let r = 1; r <= 500; r += 1) ss.setCell(`A${r}`, (r * 37) % 500);
    ss.setFormula("B1", "SORT(A1:A500)");
    ss.setFormula("C1", "SUM(B1#)");
    spill.recalculate();
    await bench("500-cell spill recalc with spill reference", () => {
      tick += 1;
      ss.setCell("A250", tick);
      spill.recalculate();
    }).run();
  });
});
