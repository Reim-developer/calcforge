/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Parser properties (fast-check, fixed seeds; scale run counts
 * with CALCFORGE_FUZZ_SCALE, see arbitraries.ts):
 *
 * - Arbitrary text either parses or throws FormulaParseError,
 *   never another exception and never hangs (input sizes are
 *   bounded so a quadratic blowup fails the test timeout).
 * - Grammar-generated formulas parse, and printing the AST and
 *   re-parsing yields a structurally equivalent AST.
 * - Deep nesting (parentheses, unary minus, calls, operator
 *   chains) fails with FormulaParseError instead of overflowing
 *   the host stack (regression 032).
 */
import fc from "fast-check";
import { describe, it } from "vitest";
import { FormulaParseError, parseFormula } from "@/parser/parser";
import { formulaArb, fuzzRuns } from "./arbitraries";
import { astEqual, printFormula } from "./printer";

function expectAstOrParseError(text: string): void {
  try {
    parseFormula(text);
  } catch (error) {
    if (!(error instanceof FormulaParseError)) throw error;
  }
}

describe("fuzz: parser", () => {
  it("arbitrary text yields an AST or FormulaParseError only", () => {
    fc.assert(
      fc.property(
        fc.string({
          unit: fc.oneof(
            fc.integer({ min: 0, max: 0x2ffff }).map((cp) => String.fromCodePoint(cp)),
            fc.constantFrom(
              "(",
              ")",
              ",",
              ";",
              "{",
              "}",
              '"',
              "'",
              "!",
              "#",
              "$",
              ":",
              "&",
              "%",
              "=",
              "<",
              ">",
              "+",
              "-",
              "*",
              "/",
              "^",
              " ",
              "\t",
              "\n",
              "\0",
              "é",
              "漢",
              "\u{1F600}",
            ),
          ),
          maxLength: 200,
        }),
        (text) => {
          expectAstOrParseError(text);
        },
      ),
      { seed: 20261210, numRuns: fuzzRuns(500) },
    );
  });

  it("very long inputs yield an AST or FormulaParseError only", () => {
    fc.assert(
      fc.property(
        fc.oneof(
          fc.string({ maxLength: 100_000 }),
          fc
            .array(fc.constantFrom("1+", "A1+", "(", ")", "SUM(", '"x"', "&", " "), {
              minLength: 1_000,
              maxLength: 20_000,
            })
            .map((parts) => parts.join("")),
        ),
        (text) => {
          expectAstOrParseError(text);
        },
      ),
      { seed: 20261211, numRuns: fuzzRuns(60) },
    );
  });

  it("grammar formulas parse and round-trip through the printer", () => {
    fc.assert(
      fc.property(formulaArb(4), (text) => {
        const ast = parseFormula(text);
        const printed = printFormula(ast);
        const reparsed = parseFormula(printed);
        if (!astEqual(ast, reparsed)) {
          throw new Error(`round-trip mismatch\n  input:   ${text}\n  printed: ${printed}`);
        }
      }),
      {
        seed: 20261212,
        numRuns: fuzzRuns(400),
        examples: [
          ["LET(a_1,1,b_2,2,a_1+b_2)"],
          ["MAP(A1:B2,LAMBDA(x,x*2))"],
          ["SUM(Sheet1:Sheet2!A1:B2)"],
          ["SUM(Sales[Qty])"],
          ["{1,2;3,4}"],
          ["LAMBDA(v,v+1)(A1)"],
          ["SUM((A1:A2,B1:B2))"],
          ["SUM(A1:B2 B2:C3)"],
        ],
      },
    );
  });

  it("deep nesting fails with FormulaParseError, never RangeError", () => {
    fc.assert(
      fc.property(
        fc.oneof(
          fc.integer({ min: 1_000, max: 20_000 }).map((n) => `${"(".repeat(n)}1${")".repeat(n)}`),
          fc.integer({ min: 1_000, max: 20_000 }).map((n) => `${"-".repeat(n)}1`),
          fc.integer({ min: 1_000, max: 5_000 }).map((n) => `${"SUM(".repeat(n)}1${")".repeat(n)}`),
          fc.integer({ min: 1_000, max: 20_000 }).map((n) => `1${"+1".repeat(n)}`),
          fc.integer({ min: 1_000, max: 5_000 }).map((n) => `{${"1,".repeat(n)}1}`),
        ),
        (text) => {
          expectAstOrParseError(text);
        },
      ),
      { seed: 20261213, numRuns: fuzzRuns(40) },
    );
  });
});
