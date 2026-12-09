// Benchmark: shared operations against same-ecosystem libraries.
// - fast-formula-parser: single-formula evaluation with variables.
// - @formulajs/formulajs: direct function calls (no cell engine).
// - calcforge: evaluateFormula and full workbook recalculation.
import { Workbook } from "../dist/esm/index.js";
import FormulaParser from "fast-formula-parser";
import * as formulajs from "@formulajs/formulajs";

function timeit(label, iterations, fn) {
  fn();
  const start = process.hrtime.bigint();
  for (let i = 0; i < iterations; i += 1) fn();
  const elapsedMs = Number(process.hrtime.bigint() - start) / 1e6;
  const perOpUs = (elapsedMs * 1000) / iterations;
  console.log(`${label}: ${perOpUs.toFixed(2)} us/op (${iterations} iterations)`);
  return perOpUs;
}

// 1. Single formula: SUM(A1:A10)+AVERAGE(A1:A10) style evaluation.
const wb = new Workbook();
const sheet = wb.sheet("Sheet1");
for (let r = 1; r <= 10; r += 1) sheet.setCell(`A${r}`, r * 10);
timeit("calcforge evaluateFormula SUM+AVERAGE", 20000, () =>
  wb.evaluateFormula("SUM(A1:A10)+AVERAGE(A1:A10)"),
);

const parser = new FormulaParser({
  onVariable: (name) => {
    const row = Number(name.slice(1));
    return row * 10;
  },
  onRange: () => [10, 20, 30, 40, 50, 60, 70, 80, 90, 100],
});
timeit("fast-formula-parser SUM+AVERAGE", 20000, () => parser.parse("SUM(A1:A10)+AVERAGE(A1:A10)"));

// 2. Direct function call: SUM of 10 numbers.
timeit("formulajs SUM direct", 100000, () =>
  formulajs.SUM([10, 20, 30, 40, 50, 60, 70, 80, 90, 100]),
);
timeit("calcforge evaluateFormula SUM range", 20000, () => wb.evaluateFormula("SUM(A1:A10)"));

// 3. Workbook recalculation: 1000-cell dependency chain.
const chain = new Workbook();
const cs = chain.sheet("Sheet1");
cs.setCell("A1", 1);
for (let r = 2; r <= 1000; r += 1) cs.setFormula(`A${r}`, `A${r - 1}+1`);
chain.recalculate();
timeit("calcforge chain recalc (1000 cells, 1 input change)", 200, () => {
  cs.setCell("A1", Math.random());
  chain.recalculate();
});

// 4. Parse cost: parse a nested formula repeatedly via evaluateFormula on fresh workbooks.
timeit("calcforge parse+evaluate nested IF/VLOOKUP", 20000, () =>
  wb.evaluateFormula('IF(SUM(A1:A10)>100,"big","small")'),
);
