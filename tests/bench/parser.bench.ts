/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { bench, describe } from "vitest";
import { parseFormula } from "../../src/parser/parser.js";
import { Workbook } from "calcforge";

const longFormula =
  'SUM(A1:A100)+AVERAGE(B1:B100)*IF(MAX(C1:C100)>50,SUMPRODUCT(D1:D100,E1:E100),COUNTIF(F1:F100,">10"))' +
  '-VLOOKUP("key",G1:H50,2,FALSE)+TEXTJOIN("-",TRUE,I1:I20)&CONCAT(J1:J5)';

const callHeavy =
  'IF(AND(A1>0,OR(B1<10,C1="x")),SUM(D1:D50)+ROUND(AVERAGE(E1:E50),2),IFERROR(VLOOKUP(F1,G1:H20,2,FALSE),0))';

describe("parser", () => {
  bench("parse long formula", () => {
    parseFormula(longFormula);
  });
  bench("parse function-call-heavy formula", () => {
    parseFormula(callHeavy);
  });
  bench("parse 100 small formulas", () => {
    for (let i = 0; i < 100; i += 1) {
      parseFormula(`A${i + 1}+B${i + 1}*2`);
    }
  });
});

describe("evaluation", () => {
  const wb = new Workbook();
  const sheet = wb.sheet("Sheet1");
  for (let r = 1; r <= 100; r += 1) {
    sheet.setCell(`A${r}`, r);
    sheet.setCell(`B${r}`, r * 2);
    sheet.setCell(`C${r}`, r % 7);
    sheet.setCell(`D${r}`, r);
    sheet.setCell(`E${r}`, 2);
    sheet.setCell(`F${r}`, r);
  }
  bench("evaluate SUM+AVERAGE over 100 cells", () => {
    wb.evaluateFormula("SUM(A1:A100)+AVERAGE(B1:B100)");
  });
  bench("evaluate call-heavy formula", () => {
    wb.evaluateFormula(callHeavy);
  });
});
