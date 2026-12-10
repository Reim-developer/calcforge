/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Shared fast-check arbitraries for the fuzz suite.
 *
 * The formula grammar generates formula text covering literals,
 * references, ranges, 3D references, structured references, spill
 * references, function calls (including LET/LAMBDA and the
 * higher-order family), array constants, and the intersect/union
 * operators. Generated references stay inside a small grid
 * (columns A-F, rows 1-8 on Sheet1/Sheet2/"My Sheet") so the
 * evaluator properties can build matching workbooks.
 *
 * Run counts scale with the CALCFORGE_FUZZ_SCALE environment
 * variable (for example CALCFORGE_FUZZ_SCALE=20 for a longer
 * local run); seeds are fixed per property in the test files.
 */
import fc from "fast-check";

/** Scale a base numRuns by CALCFORGE_FUZZ_SCALE (default 1). */
export function fuzzRuns(base: number): number {
  const scale = Number(process.env["CALCFORGE_FUZZ_SCALE"] ?? "1");
  return Math.max(1, Math.round(base * (Number.isFinite(scale) && scale > 0 ? scale : 1)));
}

export const SHEETS = ["Sheet1", "Sheet2", "My Sheet"] as const;
export const GRID_COLS = ["A", "B", "C", "D", "E", "F"] as const;
export const GRID_ROWS = 8;

const colArb = fc.constantFrom(...GRID_COLS);
const rowArb = fc.integer({ min: 1, max: GRID_ROWS });

export const addressArb: fc.Arbitrary<string> = fc
  .tuple(colArb, rowArb)
  .map(([c, r]) => `${c}${r}`);

const sheetPrefixArb = fc.constantFrom("", "", "", "Sheet1!", "Sheet2!", "'My Sheet'!");
const absArb = fc.constantFrom("", "$");

const refArb: fc.Arbitrary<string> = fc
  .tuple(sheetPrefixArb, absArb, colArb, absArb, rowArb)
  .map(([sheet, ca, c, ra, r]) => `${sheet}${ca}${c}${ra}${r}`);

const rangeArb: fc.Arbitrary<string> = fc
  .tuple(sheetPrefixArb, colArb, rowArb, colArb, rowArb)
  .map(([sheet, c1, r1, c2, r2]) => `${sheet}${c1}${r1}:${c2}${r2}`);

const range3dArb: fc.Arbitrary<string> = fc
  .tuple(colArb, rowArb, colArb, rowArb)
  .map(([c1, r1, c2, r2]) => `Sheet1:Sheet2!${c1}${r1}:${c2}${r2}`);

const spillRefArb: fc.Arbitrary<string> = fc
  .tuple(sheetPrefixArb, colArb, rowArb)
  .map(([sheet, c, r]) => `${sheet}${c}${r}#`);

const structuredRefArb: fc.Arbitrary<string> = fc.constantFrom(
  "Sales[Qty]",
  "Sales[Amount]",
  "Sales[@Qty]",
  "Sales[[#Data],[Qty]]",
  "Sales[#All]",
  "Sales[#Totals]",
);

const numberArb: fc.Arbitrary<string> = fc.oneof(
  fc.integer({ min: -1000, max: 1000 }).map(String),
  fc
    .tuple(fc.integer({ min: 0, max: 999 }), fc.integer({ min: 0, max: 99 }))
    .map(([a, b]) => `${a}.${b}`),
  fc.constantFrom("0", "1", "2.5", "1E3", "1.5E-2", "0.1", "100"),
);

const stringArb: fc.Arbitrary<string> = fc
  .string({ maxLength: 12 })
  .map((s) => `"${s.replace(/"/g, '""')}"`);

const literalArb: fc.Arbitrary<string> = fc.oneof(
  numberArb,
  stringArb,
  fc.constantFrom("TRUE", "FALSE", "#DIV/0!", "#VALUE!", "#N/A"),
);

const nameArb: fc.Arbitrary<string> = fc.constantFrom("Rate", "Tax");

const leafArb: fc.Arbitrary<string> = fc.oneof(
  { arbitrary: literalArb, weight: 3 },
  { arbitrary: refArb, weight: 4 },
  { arbitrary: rangeArb, weight: 2 },
  { arbitrary: spillRefArb, weight: 1 },
  { arbitrary: range3dArb, weight: 1 },
  { arbitrary: structuredRefArb, weight: 1 },
  { arbitrary: nameArb, weight: 1 },
);

const arrayArb: fc.Arbitrary<string> = fc
  .array(fc.array(literalArb, { minLength: 1, maxLength: 3 }), { minLength: 1, maxLength: 3 })
  .map((rows) => `{${rows.map((r) => r.join(",")).join(";")}}`);

const SCALAR_CALLS = [
  "SUM",
  "AVERAGE",
  "COUNT",
  "COUNTA",
  "MAX",
  "MIN",
  "ABS",
  "ROUND",
  "LEN",
  "UPPER",
  "LOWER",
  "CONCAT",
  "AND",
  "OR",
  "NOT",
  "ISERROR",
  "ISNUMBER",
  "IFERROR",
  "PRODUCT",
  "SQRT",
  "INT",
  "MOD",
  "POWER",
  "LEFT",
  "RIGHT",
  "TEXTJOIN",
] as const;

function callArb(sub: fc.Arbitrary<string>): fc.Arbitrary<string> {
  const args = (min: number, max: number): fc.Arbitrary<string> =>
    fc.array(sub, { minLength: min, maxLength: max }).map((a) => a.join(","));
  return fc.oneof(
    fc.tuple(fc.constantFrom(...SCALAR_CALLS), args(0, 3)).map(([name, a]) => `${name}(${a})`),
    fc.tuple(sub, sub, sub).map(([c, t, e]) => `IF(${c},${t},${e})`),
    fc.tuple(sub, sub).map(([v, f]) => `IFERROR(${v},${f})`),
    fc
      .tuple(fc.integer({ min: 0, max: 5 }), fc.integer({ min: 1, max: 4 }))
      .map(([r, c]) => `SEQUENCE(${r},${c})`),
    fc
      .tuple(rangeArb, fc.integer({ min: 1, max: 3 }), fc.integer({ min: 1, max: 3 }))
      .map(([range, r, c]) => `INDEX(${range},${r},${c})`),
    fc.tuple(sub, sub).map(([x, y]) => `LET(a_1,${x},b_2,${y},a_1+b_2)`),
    fc.tuple(sub).map(([x]) => `LET(a_1,${x},a_1*a_1)`),
    fc
      .tuple(rangeArb, fc.constantFrom("x+1", "x*2", "ABS(x)", 'x&"!"'))
      .map(([range, body]) => `MAP(${range},LAMBDA(x,${body}))`),
    fc.tuple(rangeArb).map(([range]) => `REDUCE(0,${range},LAMBDA(acc,x,acc+x))`),
    fc.tuple(rangeArb).map(([range]) => `SCAN(0,${range},LAMBDA(acc,x,acc+x))`),
    fc.tuple(rangeArb).map(([range]) => `BYROW(${range},LAMBDA(r,SUM(r)))`),
    fc.tuple(rangeArb).map(([range]) => `BYCOL(${range},LAMBDA(c,SUM(c)))`),
    fc
      .tuple(fc.integer({ min: 1, max: 3 }), fc.integer({ min: 1, max: 3 }))
      .map(([r, c]) => `MAKEARRAY(${r},${c},LAMBDA(r,c,r*10+c))`),
    fc.tuple(sub).map(([x]) => `LAMBDA(v,v+1)(${x})`),
    fc.tuple(fc.integer({ min: 0, max: 6 })).map(([n]) => `FACT(${n})`),
    fc.tuple(sub).map(([x]) => `FACT(${x})`),
    fc.constantFrom("NOW()", "TODAY()"),
    fc.tuple(sub).map(() => `INDIRECT("A1")`),
    fc
      .tuple(refArb, fc.integer({ min: 0, max: 2 }), fc.integer({ min: 0, max: 2 }))
      .map(([ref, r, c]) => `OFFSET(${ref},${r},${c})`),
    fc.tuple(sub, rangeArb).map(([x, range]) => `XLOOKUP(${x},${range},${range})`),
  );
}

const BINARY_OPS = ["+", "-", "*", "/", "^", "&", "=", "<>", "<", "<=", ">", ">="] as const;

/**
 * Generate formula text at the given recursion depth. Depth 4
 * (the default) produces the full grammar; smaller depths bias
 * toward evaluable shapes for the evaluator properties.
 */
export function formulaArb(depth = 4): fc.Arbitrary<string> {
  if (depth <= 0) return leafArb;
  const sub = formulaArb(depth - 1);
  return fc.oneof(
    { arbitrary: leafArb, weight: 4 },
    {
      arbitrary: fc
        .tuple(sub, fc.constantFrom(...BINARY_OPS), sub)
        .map(([l, op, r]) => `(${l}${op}${r})`),
      weight: 3,
    },
    {
      arbitrary: fc.oneof(
        sub.map((x) => `(-${x})`),
        sub.map((x) => `(${x}%)`),
        sub.map((x) => `(+${x})`),
      ),
      weight: 1,
    },
    { arbitrary: callArb(sub), weight: 3 },
    { arbitrary: arrayArb, weight: 1 },
    {
      arbitrary: fc.tuple(rangeArb, rangeArb).map(([a, b]) => `SUM(${a} ${b})`),
      weight: 1,
    },
    {
      arbitrary: fc.tuple(rangeArb, rangeArb).map(([a, b]) => `SUM((${a},${b}))`),
      weight: 1,
    },
    { arbitrary: sub.map((x) => `(${x})`), weight: 1 },
  );
}

/** A cell's content in a generated workbook. */
export type CellSpec =
  | { readonly kind: "literal"; readonly value: number | string | boolean }
  | { readonly kind: "formula"; readonly text: string };

export const cellSpecArb: fc.Arbitrary<CellSpec> = fc.oneof(
  {
    arbitrary: fc
      .oneof(fc.integer({ min: -100, max: 100 }), fc.string({ maxLength: 8 }), fc.boolean())
      .map((value): CellSpec => ({ kind: "literal", value })),
    weight: 3,
  },
  {
    arbitrary: formulaArb(3).map((text): CellSpec => ({ kind: "formula", text })),
    weight: 4,
  },
);

/** A generated workbook: sheet name -> address -> cell spec. */
export type WorkbookSpec = ReadonlyMap<string, ReadonlyMap<string, CellSpec>>;

export const workbookSpecArb: fc.Arbitrary<WorkbookSpec> = fc
  .array(fc.tuple(fc.constantFrom(...SHEETS), addressArb, cellSpecArb), {
    minLength: 0,
    maxLength: 24,
  })
  .map((entries) => {
    const spec = new Map<string, Map<string, CellSpec>>();
    for (const sheet of SHEETS) spec.set(sheet, new Map());
    for (const [sheet, address, cell] of entries) {
      spec.get(sheet)?.set(address, cell);
    }
    return spec;
  });
