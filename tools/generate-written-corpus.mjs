/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Generate the written-corpus fixtures: workbooks built with the
 * calcforge API and serialized with workbookToXlsx into
 * tests/corpus-raw/, then recalculated by LibreOffice into
 * tests/corpus/. The differential test then verifies that
 * LibreOffice computes the same values from calcforge-written files.
 *
 * Run: npm run build && node tools/generate-written-corpus.mjs
 */
import { execFileSync } from "node:child_process";
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, workbookToXlsx, dateToSerial } from "../dist/index.js";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const RAW = join(root, "tests", "corpus-raw");
const CORPUS = join(root, "tests", "corpus");
mkdirSync(RAW, { recursive: true });
mkdirSync(CORPUS, { recursive: true });

function writtenBasic() {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");
  s.setCell("A1", 3);
  s.setCell("A2", 4);
  s.setCell("A3", 5);
  s.setFormula("B1", "=SUM(A1:A3)");
  s.setFormula("B2", "=AVERAGE(A1:A3)");
  s.setFormula("B3", '=IF(A1>A2,"big","small")');
  s.setFormula("B4", "=SUM(A1:A3)*2+1");
  s.setCell("A5", dateToSerial(new Date(Date.UTC(2026, 0, 15))));
  s.setNumberFormat("A5", "yyyy-mm-dd");
  s.setFormula("B5", "=A5+30");
  s.setNumberFormat("B5", "yyyy-mm-dd");
  s.setFormula("B6", "=YEAR(A5)");
  s.setCell("A7", "text <with> & symbols");
  s.setFormula("B7", "=LEN(A7)");
  s.setFormula("B8", "=1/0");
  s.setFormula("B9", "=IFERROR(1/0,-1)");
  wb.defineName("TaxRate", 0.21);
  s.setFormula("B10", "=100*(1+TaxRate)");
  s.setFormula("B11", "=SORT(A1:A3)");
  const jan = wb.sheet("Jan");
  jan.setCell("A1", 10);
  const feb = wb.sheet("Feb");
  feb.setCell("A1", 20);
  s.setFormula("B14", "=SUM(Jan:Feb!A1)");
  return wb;
}

function writtenTables() {
  const wb = new Workbook();
  const s = wb.sheet("Sheet1");
  s.setCell("A1", "Item");
  s.setCell("B1", "Qty");
  s.setCell("C1", "Price");
  s.setCell("A2", "apple");
  s.setCell("B2", 3);
  s.setCell("C2", 10);
  s.setCell("A3", "pear");
  s.setCell("B3", 4);
  s.setCell("C3", 20);
  s.setCell("A4", "fig");
  s.setCell("B4", 5);
  s.setCell("C4", 30);
  wb.addTable("Sheet1", "Sales", "A1:C5", {
    totalsRow: true,
    columns: [
      { name: "Item" },
      { name: "Qty", totalsFunction: "sum" },
      { name: "Price", totalsFunction: "average" },
    ],
    styleName: "TableStyleMedium9",
  });
  s.setFormula("E1", "=SUM(Sales[Qty])");
  s.setFormula("E2", "=SUM(Sales[[#Data],[Qty]:[Price]])");
  s.setFormula("E3", "=AVERAGE(Sales[Price])");
  s.setFormula("E4", "=SUM(Sales[#Totals])");
  s.setFormula("E5", "=COUNTA(Sales[Item])");
  s.setFormula("D3", "=Sales[@Qty]*Sales[@Price]");
  return wb;
}

for (const [name, build] of [
  ["written-basic", writtenBasic],
  ["written-tables", writtenTables],
]) {
  const rawPath = join(RAW, `${name}.xlsx`);
  writeFileSync(rawPath, workbookToXlsx(build()));
  execFileSync(
    "soffice",
    [
      "--headless",
      "--norestore",
      "--convert-to",
      "xlsx:Calc MS Excel 2007 XML",
      "--outdir",
      CORPUS,
      rawPath,
    ],
    { stdio: "inherit", timeout: 120000 },
  );
  console.log(`${name}: written and recalculated`);
}
