/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Package smoke test: imports the BUILT package by name through the
 * package.json exports map (Node self-referencing), catching packaging
 * and exports mistakes that source-level tests cannot see. Requires
 * `npm run build` first; CI builds before testing.
 */
import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";

const root = join(__dirname, "..");

describe("package smoke (built artifact via exports map)", () => {
  it("dist exists (run npm run build first)", () => {
    expect(existsSync(join(root, "dist", "index.js"))).toBe(true);
    expect(existsSync(join(root, "dist", "index.cjs"))).toBe(true);
    expect(existsSync(join(root, "dist", "index.d.ts"))).toBe(true);
    expect(existsSync(join(root, "dist", "index.d.cts"))).toBe(true);
  });

  it("CommonJS require('calcforge') evaluates a formula", () => {
    const script = `
      const { Workbook } = require("calcforge");
      const wb = new Workbook();
      const s = wb.sheet("Sheet1");
      s.setCell("A1", 21);
      s.setFormula("A2", "A1*2");
      const v = s.getNumber("A2");
      if (v !== 42) { console.error("got", v); process.exit(1); }
      console.log("cjs ok");
    `;
    const out = execFileSync("node", ["-e", script], { cwd: root, encoding: "utf8" });
    expect(out).toContain("cjs ok");
  });

  it("ESM import 'calcforge' evaluates a formula", () => {
    const script = `
      import { Workbook } from "calcforge";
      const wb = new Workbook();
      const s = wb.sheet("Sheet1");
      s.setCell("A1", 21);
      s.setFormula("A2", "A1*2");
      const v = s.getNumber("A2");
      if (v !== 42) { console.error("got", v); process.exit(1); }
      console.log("esm ok");
    `;
    const out = execFileSync("node", ["--input-type=module", "-e", script], {
      cwd: root,
      encoding: "utf8",
    });
    expect(out).toContain("esm ok");
  });
});
