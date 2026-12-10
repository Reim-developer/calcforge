/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Differential gate: every formula cell in tests/corpus/*.xlsx carries a
 * cached value computed by LibreOffice. calcforge must reproduce it.
 * Numbers compare with a relative tolerance of 1e-9 (absolute 1e-9 near
 * zero); text, booleans, and errors compare exactly.
 *
 * Divergences that are known LibreOffice-vs-Excel semantic differences
 * are listed in KNOWN_DIVERGENCES with a classification; anything else
 * fails the gate.
 */
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { readXlsx, workbookFromXlsx, Workbook, type CellValue } from "calcforge";

const CORPUS_DIR = join(__dirname, "corpus");

interface Divergence {
  readonly classification: string;
  readonly expected: string;
}

/**
 * Key: "<workbook>:<sheet>!<address>". `expected` is the value calcforge
 * produces (Excel semantics); LibreOffice's cached value differs for the
 * stated reason.
 */
const KNOWN_DIVERGENCES: Record<string, Divergence> = {
  // LibreOffice counts logical values inside SUM ranges; Excel ignores them.
  "coercion:Sheet1!B5": {
    classification: "oracle: LibreOffice SUM includes booleans in ranges; Excel ignores them",
    expected: "0",
  },
  // LibreOffice does not apply Excel's number < text < boolean ordering
  // when comparing against boolean operands.
  "coercion:Sheet1!B9": {
    classification: "oracle: LibreOffice text<boolean comparison differs from Excel ordering",
    expected: "TRUE",
  },
  "coercion:Sheet1!B10": {
    classification: "oracle: LibreOffice number<boolean comparison differs from Excel ordering",
    expected: "TRUE",
  },
  // LibreOffice's 1900 date system has no fictitious 1900-02-29 in DATE:
  // DATE(1900,2,29) rolls to 1900-03-01 and January/February 1900 serials
  // sit one above Excel's. Excel serials: 1900-02-28=59, 1900-02-29=60.
  "datetime:Sheet1!B5": {
    classification: "oracle: LibreOffice DATE(1900,2,29) rolls to Mar 1; Excel serial 60",
    expected: "60",
  },
  "datetime:Sheet1!B7": {
    classification: "oracle: LibreOffice 1900-02-28 serial is 60; Excel serial 59",
    expected: "59",
  },
  "datetime:Sheet1!B25": {
    classification:
      "oracle: LibreOffice WEEKDAY(1900-01-01)=2 (real Monday); Excel reports 1 in its fictitious calendar",
    expected: "1",
  },
  // LibreOffice TYPE(TRUE()) returns 1; Excel returns 4 for logicals.
  "errors:Sheet1!B11": {
    classification: "oracle: LibreOffice TYPE of TRUE() is 1; Excel is 4",
    expected: "4",
  },
  // LibreOffice MODE with no repeated value returns #VALUE!; Excel #N/A.
  "statistical:Sheet1!B22": {
    classification: "oracle: LibreOffice MODE no-repeat error is #VALUE!; Excel is #N/A",
    expected: "#N/A",
  },
  // LibreOffice exports circular references to XLSX as #VALUE! (its
  // Err:522 has no XLSX error code). calcforge reports #CYCLE!.
  "cycles:Sheet1!A1": {
    classification: "oracle: LibreOffice XLSX export maps circular reference to #VALUE!",
    expected: "#CYCLE!",
  },
  "cycles:Sheet1!A2": {
    classification: "oracle: LibreOffice XLSX export maps circular reference to #VALUE!",
    expected: "#CYCLE!",
  },
  "cycles:Sheet1!B1": {
    classification: "oracle: LibreOffice XLSX export maps circular reference to #VALUE!",
    expected: "#CYCLE!",
  },
  // LibreOffice 24.2 does not implement XLOOKUP; values follow Excel
  // semantics and are covered by unit tests.
  "lookup:Sheet1!A12": { classification: "oracle: LibreOffice 24.2 lacks XLOOKUP", expected: "10" },
  "lookup:Sheet1!A13": { classification: "oracle: LibreOffice 24.2 lacks XLOOKUP", expected: "-1" },
  // LibreOffice SQRT of a negative returns #VALUE!; Excel returns #NUM!.
  "math:Sheet1!B13": {
    classification: "oracle: LibreOffice SQRT(-1) is #VALUE!; Excel is #NUM!",
    expected: "#NUM!",
  },
  // Reference to a nonexistent sheet: Excel #REF!, LibreOffice #NAME?.
  "multisheet:Sheet1!A5": {
    classification: "oracle: LibreOffice missing-sheet error is #NAME?; Excel is #REF!",
    expected: "#REF!",
  },
  // An array constant spills in Excel dynamic arrays; B10 below holds a
  // formula, so the spill is blocked. LibreOffice applies legacy
  // implicit intersection and shows the top-left element.
  "nested:Sheet1!B9": {
    classification:
      "oracle: LibreOffice does not spill array constants; Excel spills and B10 obstructs",
    expected: "#SPILL!",
  },
  // LibreOffice exports boolean array-formula results as 1/0 numbers;
  // Excel keeps them boolean.
  "dynamic:Sheet1!H9": {
    classification: "oracle: LibreOffice exports boolean array results as 1/0",
    expected: "TRUE",
  },
  "dynamic:Sheet1!H10": {
    classification: "oracle: LibreOffice exports boolean array results as 1/0",
    expected: "FALSE",
  },
  "dynamic:Sheet1!H11": {
    classification: "oracle: LibreOffice exports boolean array results as 1/0",
    expected: "TRUE",
  },
  "dynamic:Sheet1!H12": {
    classification: "oracle: LibreOffice exports boolean array results as 1/0",
    expected: "FALSE",
  },
  // LibreOffice evaluates array expressions only in array-entered
  // formulas; Excel dynamic arrays evaluate them anywhere.
  "dynamic:Sheet1!D14": {
    classification: "oracle: LibreOffice needs CSE for SUM(A1:A4*2); Excel evaluates the array",
    expected: "14",
  },
  "dynamic:Sheet1!F14": {
    classification: "oracle: LibreOffice needs CSE for A1:A4*10; Excel spills the array",
    expected: "30",
  },
  "dynamic:Sheet1!J14": {
    classification: "oracle: LibreOffice needs CSE for INDEX(...,0,2); Excel spills the column",
    expected: '"x"',
  },
  // LibreOffice does not parse whole-column or whole-row 3D references
  // (it stores #NAME?); Excel evaluates them across the span.
  "refs3d:Sheet1!A6": {
    classification: "oracle: LibreOffice cannot parse Jan:Mar!A:A; Excel sums the span",
    expected: "66",
  },
  "refs3d:Sheet1!A8": {
    classification: "oracle: LibreOffice cannot parse Jan:Mar!1:1; Excel sums the span",
    expected: "660",
  },
  // LibreOffice does not evaluate the this-row @ form (stores
  // #NAME?); Excel resolves it against the formula row.
  "tables:Sheet1!D3": {
    classification: "oracle: LibreOffice cannot evaluate Sales[@Qty]; Excel gives the row value",
    expected: "80",
  },
  // LibreOffice 24.2 has no SORT function; the calcforge-written
  // array formula evaluates in Excel and calcforge.
  "written-basic:Sheet1!B11": {
    classification: "oracle: LibreOffice lacks SORT; Excel spills the sorted array",
    expected: "3",
  },
  "written-basic:Sheet1!B12": {
    classification: "oracle: LibreOffice lacks SORT; spill output cell",
    expected: "4",
  },
  "written-basic:Sheet1!B13": {
    classification: "oracle: LibreOffice lacks SORT; spill output cell",
    expected: "5",
  },
  // LibreOffice reports an out-of-bounds OFFSET as #VALUE! (Err:502);
  // Excel reports #REF!.
  "volatile:Sheet1!D9": {
    classification: "oracle: LibreOffice OFFSET out of bounds is #VALUE!; Excel is #REF!",
    expected: "#REF!",
  },
  "volatile:Sheet1!D10": {
    classification: "oracle: LibreOffice OFFSET height 0 is #VALUE!; Excel is #REF!",
    expected: "#REF!",
  },
  // LibreOffice does not distribute intersection over a union
  // operand; Excel intersects each area and unions the overlaps.
  "refops:Sheet1!D11": {
    classification: "oracle: LibreOffice union-intersection is #VALUE!; Excel distributes",
    expected: "7",
  },
  // LibreOffice keeps a formula result that references an empty cell
  // typed as empty (ISNUMBER is FALSE, COUNT still counts it); Excel
  // materializes the result to the number 0.
  "emptyref:Sheet1!B13": {
    classification:
      "oracle: LibreOffice ISNUMBER over an empty-reference result is FALSE; Excel materializes 0",
    expected: "TRUE",
  },
  // Criteria relational comparisons: Excel compares empty cells as
  // 0 and excludes booleans and non-numeric text from numeric
  // criteria. LibreOffice excludes empty cells, counts booleans as
  // 1/0, and applies its text-over-number ordering to some text
  // cells, so the matched rows differ.
  "criteria:Sheet1!D3": {
    classification:
      "oracle: LibreOffice numeric criteria exclude empty cells; Excel compares them as 0",
    expected: "5",
  },
  "criteria:Sheet1!D5": {
    classification:
      "oracle: LibreOffice numeric criteria exclude empty cells and count TRUE as 1; Excel compares empty as 0 and excludes booleans",
    expected: "70",
  },
  "criteria:Sheet1!D17": {
    classification:
      "oracle: LibreOffice numeric criteria exclude empty cells and count TRUE as 1; Excel compares empty as 0 and excludes booleans",
    expected: "70",
  },
  "criteria:Sheet1!D28": {
    classification:
      "oracle: LibreOffice numeric criteria exclude empty cells and apply text ordering to some text cells; Excel compares empty as 0 and excludes text",
    expected: "200",
  },
  "criteria:Sheet1!D29": {
    classification:
      "oracle: LibreOffice >0 criteria exclude numeric text; Excel coerces numeric text",
    expected: "2",
  },
  "criteria:Sheet1!D30": {
    classification:
      "oracle: LibreOffice numeric criteria exclude empty cells and count TRUE as 1; Excel compares empty as 0 and excludes booleans",
    expected: "35",
  },
  "criteria:Sheet1!E3": {
    classification:
      "oracle: LibreOffice >0 criteria apply text ordering to some text cells; Excel excludes text from numeric criteria",
    expected: "130",
  },
  // Wildcard-only patterns: Excel matches text cells only.
  // LibreOffice also matches numbers and booleans by their text.
  "criteria:Sheet1!D9": {
    classification:
      "oracle: LibreOffice * criteria match numbers and booleans; Excel matches text only",
    expected: "5",
  },
  "criteria:Sheet1!D10": {
    classification:
      "oracle: LibreOffice ? criteria match single-digit numbers; Excel matches text only",
    expected: "2",
  },
  // Boolean relational criteria compare boolean cells only in
  // Excel; LibreOffice also compares numbers against booleans.
  "criteria:Sheet1!D26": {
    classification:
      "oracle: LibreOffice >FALSE criteria count numbers; Excel compares boolean cells only",
    expected: "1",
  },
  // LibreOffice 24.2 implements neither XLOOKUP nor XMATCH; the
  // modern workbook pins documented Excel semantics cell by cell.
  "modern:Sheet1!A1": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"c"',
  },
  "modern:Sheet1!A2": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"b"',
  },
  "modern:Sheet1!A3": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"c"',
  },
  "modern:Sheet1!A4": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "#N/A",
  },
  "modern:Sheet1!A5": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "2",
  },
  "modern:Sheet1!A6": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"none"',
  },
  "modern:Sheet1!A7": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"s"',
  },
  "modern:Sheet1!A8": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"q"',
  },
  "modern:Sheet1!A9": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"c"',
  },
  "modern:Sheet1!A10": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"d"',
  },
  "modern:Sheet1!A11": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"y"',
  },
  "modern:Sheet1!A12": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"x"',
  },
  "modern:Sheet1!A13": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "3",
  },
  "modern:Sheet1!A14": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "2",
  },
  "modern:Sheet1!A15": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "3",
  },
  "modern:Sheet1!A16": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "4",
  },
  "modern:Sheet1!A17": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "3",
  },
  "modern:Sheet1!A18": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"c"',
  },
  "modern:Sheet1!B18": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "300",
  },
  "modern:Sheet1!A19": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "#VALUE!",
  },
  "modern:Sheet1!A20": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "#VALUE!",
  },
  "modern:Sheet1!A21": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"none"',
  },
  "modern:Sheet1!A22": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"y"',
  },
  "modern:Sheet1!A23": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "#N/A",
  },
  "modern:Sheet1!A24": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"b"',
  },
  "modern:Sheet1!B24": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"d"',
  },
  "modern:Sheet1!A25": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "2",
  },
  "modern:Sheet1!A26": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "4",
  },
  "modern:Sheet1!A27": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: '"c"',
  },
  "modern:Sheet1!A28": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "7",
  },
  "modern:Sheet1!B28": {
    classification: "oracle: LibreOffice 24.2 lacks XLOOKUP/XMATCH",
    expected: "8",
  },
  // LibreOffice 24.2 implements none of TEXTSPLIT, TEXTBEFORE, or
  // TEXTAFTER; the same workbook pins their documented semantics.
  "modern:Sheet1!A30": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a"',
  },
  "modern:Sheet1!B30": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b"',
  },
  "modern:Sheet1!C30": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"c"',
  },
  "modern:Sheet1!A31": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a"',
  },
  "modern:Sheet1!B31": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b"',
  },
  "modern:Sheet1!A32": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a"',
  },
  "modern:Sheet1!B32": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b"',
  },
  "modern:Sheet1!A33": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"c"',
  },
  "modern:Sheet1!B33": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: "#N/A",
  },
  "modern:Sheet1!A34": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a-b"',
  },
  "modern:Sheet1!A35": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"c"',
  },
  "modern:Sheet1!A36": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"abc"',
  },
  "modern:Sheet1!A37": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '""',
  },
  "modern:Sheet1!A38": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a"',
  },
  "modern:Sheet1!B38": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b"',
  },
  "modern:Sheet1!C38": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"c"',
  },
  "modern:Sheet1!A39": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a/b"',
  },
  "modern:Sheet1!A40": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b-c"',
  },
  "modern:Sheet1!A41": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a"',
  },
  "modern:Sheet1!B41": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b"',
  },
  "modern:Sheet1!C41": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"c"',
  },
  "modern:Sheet1!A42": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"a"',
  },
  "modern:Sheet1!B42": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"b"',
  },
  "modern:Sheet1!A43": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"c"',
  },
  "modern:Sheet1!B43": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '"pad"',
  },
  "modern:Sheet1!A44": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '""',
  },
  "modern:Sheet1!A45": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '""',
  },
  "modern:Sheet1!A46": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: '""',
  },
  "modern:Sheet1!A47": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: "#VALUE!",
  },
  "modern:Sheet1!A48": {
    classification: "oracle: LibreOffice 24.2 lacks TEXTSPLIT/TEXTBEFORE/TEXTAFTER",
    expected: "#VALUE!",
  },
  // LibreOffice 24.2 does not implement LET, MAP, REDUCE, SCAN, BYROW,
  // BYCOL, MAKEARRAY, ISOMITTED, immediate LAMBDA invocation, or
  // calling a LAMBDA defined name (#NAME?/#VALUE!/#N/A cached). The
  // expected values below are Excel semantics (Microsoft LET/LAMBDA
  // documentation), hand-derived and asserted by the spec block.
  "lambda:Sheet1!B1": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "1",
  },
  "lambda:Sheet1!B2": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "120",
  },
  "lambda:Sheet1!B3": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "3628800",
  },
  "lambda:Sheet1!B4": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "42",
  },
  "lambda:Sheet1!B5": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "6",
  },
  "lambda:Sheet1!B6": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "5",
  },
  "lambda:Sheet1!B7": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "30",
  },
  "lambda:Sheet1!B8": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "13",
  },
  "lambda:Sheet1!B9": {
    classification: "oracle: LibreOffice 24.2 cannot call LAMBDA defined names",
    expected: "720",
  },
  "lambda:Sheet1!C1": { classification: "oracle: LibreOffice 24.2 lacks LET", expected: "10" },
  "lambda:Sheet1!C2": { classification: "oracle: LibreOffice 24.2 lacks LET", expected: "21" },
  "lambda:Sheet1!C3": { classification: "oracle: LibreOffice 24.2 lacks LET", expected: "#DIV/0!" },
  "lambda:Sheet1!C4": {
    classification: "oracle: LibreOffice 24.2 lacks immediate LAMBDA invocation",
    expected: "6",
  },
  "lambda:Sheet1!C5": {
    classification: "oracle: LibreOffice 24.2 lacks ISOMITTED and immediate invocation",
    expected: "5",
  },
  "lambda:Sheet1!C6": {
    classification: "oracle: LibreOffice 24.2 lacks ISOMITTED and immediate invocation",
    expected: "8",
  },
  "lambda:Sheet1!C7": { classification: "oracle: LibreOffice 24.2 lacks LET", expected: "15" },
  "lambda:Sheet1!C8": { classification: "oracle: LibreOffice 24.2 lacks LET", expected: "12" },
  "lambda:Sheet1!C9": { classification: "oracle: LibreOffice 24.2 lacks MAP", expected: "30" },
  "lambda:Sheet1!C10": { classification: "oracle: LibreOffice 24.2 lacks MAP", expected: "20" },
  "lambda:Sheet1!C11": { classification: "oracle: LibreOffice 24.2 lacks REDUCE", expected: "10" },
  "lambda:Sheet1!C12": { classification: "oracle: LibreOffice 24.2 lacks SCAN", expected: "23" },
  "lambda:Sheet1!C13": { classification: "oracle: LibreOffice 24.2 lacks BYROW", expected: "10" },
  "lambda:Sheet1!C14": { classification: "oracle: LibreOffice 24.2 lacks BYCOL", expected: "4" },
  "lambda:Sheet1!C15": {
    classification: "oracle: LibreOffice 24.2 lacks MAKEARRAY",
    expected: "18",
  },
  "lambda:Sheet1!C16": {
    classification: "oracle: LibreOffice 24.2 lacks LAMBDA cell values; Excel shows #CALC!",
    expected: "#CALC!",
  },
  "lambda:Sheet1!C17": {
    classification: "oracle: LibreOffice 24.2 lacks MAP",
    expected: "#DIV/0!",
  },
  "lambda:Sheet1!C18": {
    classification: "oracle: LibreOffice 24.2 lacks REDUCE",
    expected: "#DIV/0!",
  },
  "lambda:Sheet1!C19": { classification: "oracle: LibreOffice 24.2 lacks MAP", expected: "30" },
  "lambda:Sheet1!C20": { classification: "oracle: LibreOffice 24.2 lacks MAP", expected: "10" },
  "lambda:Sheet1!C21": {
    classification: "oracle: LibreOffice 24.2 lacks MAP",
    expected: "#DIV/0!",
  },
  "lambda:Sheet1!C22": { classification: "oracle: LibreOffice 24.2 lacks MAP", expected: "40" },
  "lambda:Sheet1!C23": { classification: "oracle: LibreOffice 24.2 lacks SCAN", expected: "3" },
  "lambda:Sheet1!C24": { classification: "oracle: LibreOffice 24.2 lacks SCAN", expected: "4" },
  "lambda:Sheet1!C25": { classification: "oracle: LibreOffice 24.2 lacks SCAN", expected: "6" },
  "lambda:Sheet1!C26": { classification: "oracle: LibreOffice 24.2 lacks SCAN", expected: "10" },
};

function valuesMatch(actual: CellValue, expected: CellValue): boolean {
  if (actual.kind !== expected.kind) {
    // LibreOffice stores formula results that are empty strings as
    // empty cells in some cases.
    if (actual.kind === "string" && actual.value === "" && expected.kind === "empty") return true;
    if (expected.kind === "string" && expected.value === "" && actual.kind === "empty") return true;
    return false;
  }
  switch (actual.kind) {
    case "number": {
      const e = (expected as { value: number }).value;
      const diff = Math.abs(actual.value - e);
      return diff <= 1e-9 || diff <= Math.abs(e) * 1e-9;
    }
    case "string":
      return actual.value === (expected as { value: string }).value;
    case "boolean":
      return actual.value === (expected as { value: boolean }).value;
    case "error":
      return actual.code === (expected as { code: string }).code;
    case "empty":
      return true;
  }
}

function describeValue(v: CellValue): string {
  switch (v.kind) {
    case "number":
      return String(v.value);
    case "string":
      return JSON.stringify(v.value);
    case "boolean":
      return v.value ? "TRUE" : "FALSE";
    case "error":
      return v.code;
    case "empty":
      return "(empty)";
  }
}

const files = readdirSync(CORPUS_DIR).filter((f) => f.endsWith(".xlsx"));

describe("differential corpus (LibreOffice oracle)", () => {
  it("corpus is present", () => {
    expect(files.length).toBeGreaterThanOrEqual(10);
  });

  for (const file of files) {
    it(`${file}: all formula cells match cached values`, () => {
      const data = new Uint8Array(readFileSync(join(CORPUS_DIR, file)));
      const parsed = readXlsx(data);
      const wb = workbookFromXlsx(data);
      wb.recalculate();
      const covered = coveredCells(parsed.cells);
      const failures: string[] = [];
      let checked = 0;
      const check = (sheet: string, address: string, cached: CellValue, label: string): void => {
        checked += 1;
        const actual = wb.getValue(sheet, address);
        if (!valuesMatch(actual, cached)) {
          const key = `${file.replace(/\.xlsx$/, "")}:${sheet}!${address}`;
          const known = KNOWN_DIVERGENCES[key];
          if (known?.expected === describeValue(actual)) return;
          failures.push(
            `${key} ${label} -> calcforge ${describeValue(actual)} vs LibreOffice ${describeValue(cached)}`,
          );
        }
      };
      for (const cell of parsed.cells) {
        if (cell.formula !== undefined && cell.formula !== "") {
          check(cell.sheet, cell.address, cell.cached, `=${cell.formula}`);
        } else if (covered.has(`${cell.sheet}!${cell.address}`)) {
          // Spill output of an array formula: the anchor's spill must
          // reproduce the cached value at this address.
          check(cell.sheet, cell.address, cell.cached, "(spill output)");
        }
      }
      expect(checked).toBeGreaterThan(0);
      expect(failures).toEqual([]);
    });
  }
});

/** Addresses covered by array-formula ranges, excluding anchors. */
function coveredCells(
  cells: readonly { sheet: string; address: string; arrayRef: string | undefined }[],
): Set<string> {
  const covered = new Set<string>();
  for (const cell of cells) {
    if (!cell.arrayRef) continue;
    const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(cell.arrayRef);
    if (!m) continue;
    const col = (letters: string): number => {
      let n = 0;
      for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
      return n;
    };
    const c1 = col(m[1] ?? "A");
    const r1 = Number.parseInt(m[2] ?? "1", 10);
    const c2 = m[3] ? col(m[3]) : c1;
    const r2 = m[4] ? Number.parseInt(m[4], 10) : r1;
    for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r += 1) {
      for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c += 1) {
        let name = "";
        let n = c;
        while (n > 0) {
          name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
          n = Math.floor((n - 1) / 26);
        }
        const address = `${name}${r}`;
        if (address !== cell.address) covered.add(`${cell.sheet}!${address}`);
      }
    }
  }
  return covered;
}

/**
 * Spec-derived dynamic-array cases. LibreOffice 24.2 does not implement
 * the Excel dynamic-array functions (FILTER, SORT, SORTBY, UNIQUE,
 * SEQUENCE, RANDARRAY, TAKE, DROP, HSTACK, VSTACK), the spill-range
 * operator, spill obstruction (#SPILL!), or dynamic spill resizing, so
 * these cases assert documented Excel behavior directly (Microsoft
 * Excel dynamic-array documentation; ECMA-376 array semantics).
 */
describe("spec-derived dynamic-array cases (Excel semantics)", () => {
  function base(): Workbook {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 3);
    s.setCell("A2", 1);
    s.setCell("A3", 2);
    s.setCell("A4", 1);
    s.setCell("B1", "x");
    s.setCell("B2", "y");
    s.setCell("B3", "z");
    s.setCell("B4", "w");
    return wb;
  }

  function grid(wb: Workbook, anchor: string, rows: number, cols: number): string[][] {
    const m = /^([A-Z]+)(\d+)$/.exec(anchor);
    if (!m) throw new Error(`bad anchor ${anchor}`);
    let c0 = 0;
    for (const ch of m[1] ?? "A") c0 = c0 * 26 + (ch.charCodeAt(0) - 64);
    const r0 = Number.parseInt(m[2] ?? "1", 10);
    const out: string[][] = [];
    for (let r = 0; r < rows; r += 1) {
      const row: string[] = [];
      for (let c = 0; c < cols; c += 1) {
        let name = "";
        let n = c0 + c;
        while (n > 0) {
          name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
          n = Math.floor((n - 1) / 26);
        }
        row.push(describeValue(wb.getValue("Sheet1", `${name}${r0 + r}`)));
      }
      out.push(row);
    }
    return out;
  }

  it("direct text arguments coerce as numbers in aggregates", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", 'AVERAGE("50%")');
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("0.5");
    wb.setFormula("Sheet1", "D2", 'SUM("50%",1)');
    expect(describeValue(wb.getValue("Sheet1", "D2"))).toBe("1.5");
  });

  it("FILTER keeps rows whose include element is TRUE", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "FILTER(B1:B4,A1:A4>1)");
    expect(grid(wb, "D1", 2, 1)).toEqual([['"x"'], ['"z"']]);
    expect(describeValue(wb.getValue("Sheet1", "D3"))).toBe("(empty)");
  });

  it("FILTER with no match is #CALC! unless if_empty is given", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "FILTER(B1:B4,A1:A4>99)");
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("#CALC!");
    wb.setFormula("Sheet1", "D3", 'FILTER(B1:B4,A1:A4>99,"none")');
    expect(describeValue(wb.getValue("Sheet1", "D3"))).toBe('"none"');
  });

  it("FILTER filters columns with a horizontal include", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "FILTER(A1:B2,A1:B1>2)");
    expect(grid(wb, "D1", 2, 1)).toEqual([["3"], ["1"]]);
  });

  it("FILTER dimension mismatch is #VALUE!", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "FILTER(B1:B4,A1:A3>1)");
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("#VALUE!");
  });

  it("SORT orders ascending and descending, blanks last", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SORT(A1:A4)");
    expect(grid(wb, "D1", 4, 1)).toEqual([["1"], ["1"], ["2"], ["3"]]);
    wb.setFormula("Sheet1", "F1", "SORT(A1:A4,1,-1)");
    expect(grid(wb, "F1", 4, 1)).toEqual([["3"], ["2"], ["1"], ["1"]]);
    wb.setCell("Sheet1", "A2", null);
    expect(grid(wb, "D1", 4, 1)).toEqual([["1"], ["2"], ["3"], ["0"]]);
    expect(grid(wb, "F1", 4, 1)).toEqual([["3"], ["2"], ["1"], ["0"]]);
  });

  it("SORT orders text case-insensitively after numbers", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SORT(B1:B4)");
    expect(grid(wb, "D1", 4, 1)).toEqual([['"w"'], ['"x"'], ['"y"'], ['"z"']]);
  });

  it("SORT supports multiple keys", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SORT(A1:B4,{2,1},{1,-1})");
    expect(grid(wb, "D1", 4, 2)).toEqual([
      ["1", '"w"'],
      ["3", '"x"'],
      ["1", '"y"'],
      ["2", '"z"'],
    ]);
  });

  it("SORTBY sorts by a key array", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SORTBY(B1:B4,A1:A4)");
    expect(grid(wb, "D1", 4, 1)).toEqual([['"y"'], ['"w"'], ['"z"'], ['"x"']]);
    wb.setFormula("Sheet1", "F1", "SORTBY(B1:B4,A1:A4,-1)");
    expect(grid(wb, "F1", 4, 1)).toEqual([['"x"'], ['"z"'], ['"y"'], ['"w"']]);
  });

  it("UNIQUE keeps first occurrences; exactly_once keeps singletons", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "UNIQUE(A1:A4)");
    expect(grid(wb, "D1", 3, 1)).toEqual([["3"], ["1"], ["2"]]);
    wb.setFormula("Sheet1", "F1", "UNIQUE(A1:A4,FALSE,TRUE)");
    expect(grid(wb, "F1", 2, 1)).toEqual([["3"], ["2"]]);
    wb.setFormula("Sheet1", "H1", "UNIQUE({5;5},FALSE,TRUE)");
    expect(describeValue(wb.getValue("Sheet1", "H1"))).toBe("#CALC!");
  });

  it("SEQUENCE generates arithmetic progressions", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SEQUENCE(3)");
    expect(grid(wb, "D1", 3, 1)).toEqual([["1"], ["2"], ["3"]]);
    wb.setFormula("Sheet1", "F1", "SEQUENCE(2,2,10,5)");
    expect(grid(wb, "F1", 2, 2)).toEqual([
      ["10", "15"],
      ["20", "25"],
    ]);
    wb.setFormula("Sheet1", "D5", "SEQUENCE(0)");
    expect(describeValue(wb.getValue("Sheet1", "D5"))).toBe("#VALUE!");
  });

  it("RANDARRAY respects bounds and integer mode", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "RANDARRAY(3,2,5,9,TRUE)");
    for (let r = 1; r <= 3; r += 1) {
      for (const col of ["D", "E"]) {
        const v = wb.getValue("Sheet1", `${col}${r}`);
        expect(v.kind).toBe("number");
        if (v.kind === "number") {
          expect(Number.isInteger(v.value)).toBe(true);
          expect(v.value).toBeGreaterThanOrEqual(5);
          expect(v.value).toBeLessThanOrEqual(9);
        }
      }
    }
    wb.setFormula("Sheet1", "D5", "RANDARRAY(1,1,9,5)");
    expect(describeValue(wb.getValue("Sheet1", "D5"))).toBe("#VALUE!");
  });

  it("TAKE and DROP slice from either end", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "TAKE(A1:A4,2)");
    expect(grid(wb, "D1", 2, 1)).toEqual([["3"], ["1"]]);
    wb.setFormula("Sheet1", "F1", "TAKE(A1:A4,-2)");
    expect(grid(wb, "F1", 2, 1)).toEqual([["2"], ["1"]]);
    wb.setFormula("Sheet1", "H1", "TAKE(A1:A4,99)");
    expect(grid(wb, "H1", 4, 1)).toEqual([["3"], ["1"], ["2"], ["1"]]);
    wb.setFormula("Sheet1", "D6", "TAKE(A1:A4,0)");
    expect(describeValue(wb.getValue("Sheet1", "D6"))).toBe("#CALC!");
    wb.setFormula("Sheet1", "F6", "DROP(A1:A4,1)");
    expect(grid(wb, "F6", 3, 1)).toEqual([["1"], ["2"], ["1"]]);
    wb.setFormula("Sheet1", "H6", "DROP(A1:A4,-1)");
    expect(grid(wb, "H6", 3, 1)).toEqual([["3"], ["1"], ["2"]]);
    wb.setFormula("Sheet1", "D11", "DROP(A1:A4,4)");
    expect(describeValue(wb.getValue("Sheet1", "D11"))).toBe("#CALC!");
  });

  it("HSTACK and VSTACK pad with #N/A", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "HSTACK(A1:A2,B1:B4)");
    expect(grid(wb, "D1", 4, 2)).toEqual([
      ["3", '"x"'],
      ["1", '"y"'],
      ["#N/A", '"z"'],
      ["#N/A", '"w"'],
    ]);
    wb.setFormula("Sheet1", "G1", "VSTACK(A1:B1,A2)");
    expect(grid(wb, "G1", 2, 2)).toEqual([
      ["3", '"x"'],
      ["1", "#N/A"],
    ]);
  });

  it("spill reference reads the whole spill range and tracks resizes", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "FILTER(A1:A4,A1:A4>1)");
    wb.setFormula("Sheet1", "F1", "SUM(D1#)");
    expect(describeValue(wb.getValue("Sheet1", "F1"))).toBe("5");
    wb.setFormula("Sheet1", "F2", "INDEX(D1#,2)");
    expect(describeValue(wb.getValue("Sheet1", "F2"))).toBe("2");
    wb.setCell("Sheet1", "A2", 10);
    expect(describeValue(wb.getValue("Sheet1", "F1"))).toBe("15");
    expect(grid(wb, "D1", 3, 1)).toEqual([["3"], ["10"], ["2"]]);
  });

  it("spill reference on a non-spilling cell is #REF!", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SUM(A1#)");
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("#REF!");
  });

  it("obstruction yields #SPILL! and clearing recovers", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SORT(A1:A4)");
    wb.setFormula("Sheet1", "F1", "SUM(D1#)");
    wb.setCell("Sheet1", "D3", 99);
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("#SPILL!");
    expect(describeValue(wb.getValue("Sheet1", "F1"))).toBe("#SPILL!");
    wb.setCell("Sheet1", "D3", null);
    expect(grid(wb, "D1", 4, 1)).toEqual([["1"], ["1"], ["2"], ["3"]]);
    expect(describeValue(wb.getValue("Sheet1", "F1"))).toBe("7");
  });

  it("broadcasting pads mismatched dimensions with #N/A", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "A1:A3+A1:A4");
    expect(grid(wb, "D1", 4, 1)).toEqual([["6"], ["2"], ["4"], ["#N/A"]]);
    wb.setFormula("Sheet1", "F1", "A1:A2*{10,100}");
    expect(grid(wb, "F1", 2, 2)).toEqual([
      ["30", "300"],
      ["10", "100"],
    ]);
  });

  it("IF evaluates element-wise with text branches", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", 'IF(A1:A4>1,"big","small")');
    expect(grid(wb, "D1", 4, 1)).toEqual([['"big"'], ['"small"'], ['"big"'], ['"small"']]);
  });

  it("INDEX accepts array indices", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "INDEX(B1:B4,{1;3})");
    expect(grid(wb, "D1", 2, 1)).toEqual([['"x"'], ['"z"']]);
  });

  it("a spill that depends on its own range is a cycle", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SEQUENCE(2)+F1");
    wb.setFormula("Sheet1", "F1", "D2");
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("#CYCLE!");
    expect(describeValue(wb.getValue("Sheet1", "D2"))).toBe("#CYCLE!");
  });

  it("array formulas spill from the anchor; aggregators consume arrays", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D2", "A1:A4*10");
    expect(grid(wb, "D2", 4, 1)).toEqual([["30"], ["10"], ["20"], ["10"]]);
    wb.setFormula("Sheet1", "D7", "SUM(A1:A4*2)");
    expect(describeValue(wb.getValue("Sheet1", "D7"))).toBe("14");
  });
});

describe("spec-derived XLOOKUP and XMATCH cases (Excel semantics)", () => {
  // LibreOffice 24.2 implements neither function; these cases pin
  // the spill behavior documented by Microsoft.
  it("XLOOKUP spills a multi-column return row and obstructs", () => {
    const wb = new Workbook();
    const sheet = wb.sheet("Sheet1");
    sheet.setCell("A1", 10);
    sheet.setCell("A2", 20);
    sheet.setCell("B1", "a");
    sheet.setCell("B2", "b");
    sheet.setCell("C1", 100);
    sheet.setCell("C2", 200);
    sheet.setFormula("E1", "XLOOKUP(20,A1:A2,B1:C2)");
    expect(sheet.getValue("E1")).toEqual({ kind: "string", value: "b" });
    expect(sheet.getNumber("F1")).toBe(200);
    sheet.setCell("F1", 9);
    expect(sheet.getValue("E1")).toEqual({ kind: "error", code: "#SPILL!" });
  });

  it("XMATCH spills positions for an array lookup value", () => {
    const wb = new Workbook();
    const sheet = wb.sheet("Sheet1");
    sheet.setCell("A1", 10);
    sheet.setCell("A2", 20);
    sheet.setCell("A3", 30);
    sheet.setFormula("C1", "XMATCH({30;10},A1:A3)");
    expect(sheet.getNumber("C1")).toBe(3);
    expect(sheet.getNumber("C2")).toBe(1);
  });

  it("XLOOKUP array lookup composes with a multi-column return", () => {
    const wb = new Workbook();
    const sheet = wb.sheet("Sheet1");
    sheet.setCell("A1", 10);
    sheet.setCell("A2", 20);
    sheet.setCell("B1", "a");
    sheet.setCell("B2", "b");
    sheet.setCell("C1", 100);
    sheet.setCell("C2", 200);
    sheet.setFormula("E1", "XLOOKUP({20;10},A1:A2,B1:C2)");
    expect(sheet.getValue("E1")).toEqual({ kind: "string", value: "b" });
    expect(sheet.getNumber("F1")).toBe(200);
    expect(sheet.getValue("E2")).toEqual({ kind: "string", value: "a" });
    expect(sheet.getNumber("F2")).toBe(100);
  });
});

describe("spec-derived volatile and reference-operator cases (Excel semantics)", () => {
  function base(): Workbook {
    const wb = new Workbook();
    const s = wb.sheet("Sheet1");
    s.setCell("A1", 3);
    s.setCell("A2", 1);
    s.setCell("A3", 2);
    s.setCell("A4", 1);
    s.setCell("B1", "x");
    s.setCell("B2", "y");
    s.setCell("B3", "z");
    s.setCell("B4", "w");
    return wb;
  }

  function column(wb: Workbook, anchor: string, rows: number): string[] {
    const m = /^([A-Z]+)(\d+)$/.exec(anchor);
    if (!m) throw new Error(`bad anchor ${anchor}`);
    const r0 = Number.parseInt(m[2] ?? "1", 10);
    const out: string[] = [];
    for (let r = 0; r < rows; r += 1) {
      out.push(describeValue(wb.getValue("Sheet1", `${m[1]}${r0 + r}`)));
    }
    return out;
  }

  it("NOW and TODAY read the injected clock", () => {
    const wb = new Workbook({ now: () => new Date(2026, 11, 10, 12, 0, 0) });
    wb.setFormula("Sheet1", "A1", "TODAY()=DATE(2026,12,10)");
    wb.setFormula("Sheet1", "A2", "NOW()-TODAY()");
    expect(describeValue(wb.getValue("Sheet1", "A1"))).toBe("TRUE");
    expect(describeValue(wb.getValue("Sheet1", "A2"))).toBe("0.5");
  });

  it("clock advance plus recalculate updates volatile dependents", () => {
    let now = new Date(2026, 11, 10, 12, 0, 0);
    const wb = new Workbook({ now: () => now });
    wb.setFormula("Sheet1", "A1", "TODAY()");
    wb.setFormula("Sheet1", "B1", "A1+1-DATE(2026,12,10)");
    expect(describeValue(wb.getValue("Sheet1", "B1"))).toBe("1");
    now = new Date(2026, 11, 13, 12, 0, 0);
    wb.recalculate();
    expect(describeValue(wb.getValue("Sheet1", "B1"))).toBe("4");
  });

  it("RAND and RANDBETWEEN stay in bounds and re-evaluate", () => {
    const sequence = [0.1, 0.9, 0.5];
    let i = 0;
    const wb = new Workbook({
      random: () => {
        const v = sequence[i % sequence.length] ?? 0;
        i += 1;
        return v;
      },
    });
    wb.setFormula("Sheet1", "A1", "RAND()");
    wb.setFormula("Sheet1", "A2", "RANDBETWEEN(1,6)");
    const first = wb.getValue("Sheet1", "A1");
    expect(first.kind === "number" && first.value >= 0 && first.value < 1).toBe(true);
    const die = wb.getValue("Sheet1", "A2");
    expect(die.kind === "number" && die.value >= 1 && die.value <= 6).toBe(true);
    wb.recalculate();
    const second = wb.getValue("Sheet1", "A1");
    expect(
      second.kind === "number" && second.value !== (first.kind === "number" ? first.value : -1),
    ).toBe(true);
  });

  it("OFFSET spills and INDIRECT follows re-targeting", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "OFFSET(A1,0,0,3,1)");
    expect(column(wb, "D1", 3)).toEqual(["3", "1", "2"]);
    wb.setCell("Sheet1", "F1", "A2");
    wb.setFormula("Sheet1", "G1", "INDIRECT(F1)");
    expect(describeValue(wb.getValue("Sheet1", "G1"))).toBe("1");
    wb.setCell("Sheet1", "F1", "A3");
    expect(describeValue(wb.getValue("Sheet1", "G1"))).toBe("2");
  });

  it("INDIRECT resolves defined names and table names", () => {
    const wb = base();
    wb.defineName("MyCell", 99);
    wb.setFormula("Sheet1", "D1", 'INDIRECT("MyCell")');
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("99");
  });

  it("union scalar contexts are #VALUE!; INDEX area selection works", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "(A1:A2,B1:B2)+1");
    expect(describeValue(wb.getValue("Sheet1", "D1"))).toBe("#VALUE!");
    wb.setFormula("Sheet1", "D2", "INDEX((A1:A2,B1:B2),2,1,2)");
    expect(describeValue(wb.getValue("Sheet1", "D2"))).toBe('"y"');
    wb.setFormula("Sheet1", "D3", "INDEX((A1:A2,B1:B2),1,1)");
    expect(describeValue(wb.getValue("Sheet1", "D3"))).toBe("#VALUE!");
  });
});

/**
 * Spec-derived LET/LAMBDA cases. LibreOffice 24.2 implements none of
 * LET, LAMBDA invocation, ISOMITTED, MAP, REDUCE, SCAN, BYROW, BYCOL,
 * or MAKEARRAY (probed 2026-12-10: #NAME?/#VALUE! cached), so these
 * cases assert documented Excel behavior directly (Microsoft LET,
 * LAMBDA, and higher-order function documentation).
 */
describe("spec-derived LET/LAMBDA cases (Excel semantics)", () => {
  function base(): Workbook {
    const wb = new Workbook();
    const sheet = wb.sheet("Sheet1");
    sheet.setCell("A1", 3);
    sheet.setCell("A2", 1);
    sheet.setCell("A3", 2);
    sheet.setCell("A4", 4);
    sheet.setCell("B1", 10);
    sheet.setCell("B2", 20);
    sheet.setCell("B3", 30);
    sheet.setCell("B4", 40);
    return wb;
  }

  function val(wb: Workbook, address: string): string {
    return describeValue(wb.getValue("Sheet1", address));
  }

  function column(wb: Workbook, anchor: string, rows: number): string[] {
    const m = /^([A-Z]+)(\d+)$/.exec(anchor);
    if (!m) throw new Error(`bad anchor ${anchor}`);
    const r0 = Number.parseInt(m[2] ?? "1", 10);
    const out: string[] = [];
    for (let r = 0; r < rows; r += 1) {
      out.push(describeValue(wb.getValue("Sheet1", `${m[1]}${r0 + r}`)));
    }
    return out;
  }

  it("LET binds sequentially; later bindings see earlier ones", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LET(x,A1*2,y,x+1,y*3)");
    expect(val(wb, "D1")).toBe("21");
    wb.setFormula("Sheet1", "D2", "LET(x,5,x,x+1,x)");
    expect(val(wb, "D2")).toBe("6");
  });

  it("LET evaluates bindings eagerly: an unused error binding propagates", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LET(x,1/0,5)");
    expect(val(wb, "D1")).toBe("#DIV/0!");
    wb.setFormula("Sheet1", "D2", "LET(x,{1,2},5)");
    expect(val(wb, "D2")).toBe("5");
  });

  it("LET rejects invalid names and wrong arity", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LET(A1,5,A1)");
    expect(val(wb, "D1")).toBe("#NAME?");
    wb.setFormula("Sheet1", "D2", "LET(x,5)");
    expect(val(wb, "D2")).toBe("#VALUE!");
    wb.setFormula("Sheet1", "D3", "LET(1x,5,1x)");
    expect(val(wb, "D3")).toBe("#NAME?");
    wb.setFormula("Sheet1", "D4", "LET(C,5,C)");
    expect(val(wb, "D4")).toBe("#NAME?");
    wb.setFormula("Sheet1", "D5", "LET(RC,5,RC)");
    expect(val(wb, "D5")).toBe("#NAME?");
    wb.setFormula("Sheet1", "D6", "LAMBDA(R,R+1)(5)");
    expect(val(wb, "D6")).toBe("#NAME?");
  });

  it("LET names shadow defined names and functions", () => {
    const wb = base();
    wb.defineName("RATE", 100);
    wb.setFormula("Sheet1", "D1", "LET(RATE,2,RATE+1)");
    expect(val(wb, "D1")).toBe("3");
    wb.setFormula("Sheet1", "D2", "RATE+1");
    expect(val(wb, "D2")).toBe("101");
    wb.setFormula("Sheet1", "D3", "LET(SUM,5,SUM+1)");
    expect(val(wb, "D3")).toBe("6");
  });

  it("LAMBDA invokes immediately, through LET, and through cells", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LAMBDA(x,x+1)(5)");
    expect(val(wb, "D1")).toBe("6");
    wb.setFormula("Sheet1", "D2", "LET(f,LAMBDA(x,x*3),f(4))");
    expect(val(wb, "D2")).toBe("12");
    wb.setFormula("Sheet1", "D3", "LAMBDA(x,x+10)");
    expect(val(wb, "D3")).toBe("#CALC!");
    wb.setFormula("Sheet1", "D4", "D3(5)");
    expect(val(wb, "D4")).toBe("15");
    wb.setFormula("Sheet1", "D5", "D3+1");
    expect(val(wb, "D5")).toBe("#VALUE!");
  });

  it("optional parameters and ISOMITTED", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5)");
    expect(val(wb, "D1")).toBe("5");
    wb.setFormula("Sheet1", "D2", "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5,3)");
    expect(val(wb, "D2")).toBe("8");
    wb.setFormula("Sheet1", "D3", "LAMBDA(x,[y],y+1)(5)");
    expect(val(wb, "D3")).toBe("1");
    wb.setFormula("Sheet1", "D4", "ISOMITTED(5)");
    expect(val(wb, "D4")).toBe("#VALUE!");
    wb.setFormula("Sheet1", "D5", "LET(y,3,ISOMITTED(y))");
    expect(val(wb, "D5")).toBe("#VALUE!");
  });

  it("wrong argument counts are #VALUE!; unknown calls are #NAME?", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LAMBDA(x,y,x+y)(5)");
    expect(val(wb, "D1")).toBe("#VALUE!");
    wb.setFormula("Sheet1", "D2", "LAMBDA(x,x+1)(5,6)");
    expect(val(wb, "D2")).toBe("#VALUE!");
    wb.setFormula("Sheet1", "D3", "NOSUCHFN(5)");
    expect(val(wb, "D3")).toBe("#NAME?");
    wb.setFormula("Sheet1", "D4", "A1(5)");
    expect(val(wb, "D4")).toBe("#VALUE!");
  });

  it("closures capture their defining environment", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LET(a,10,LAMBDA(x,x+a))(5)");
    expect(val(wb, "D1")).toBe("15");
    wb.setFormula("Sheet1", "D2", "LET(mk,LAMBDA(n,LAMBDA(x,x+n)),LET(f,mk(100),f(1)))");
    expect(val(wb, "D2")).toBe("101");
    wb.setFormula(
      "Sheet1",
      "D3",
      "LET(mk,LAMBDA(n,LAMBDA(x,x+n)),LET(f,mk(1),LET(g,mk(2),f(10)+g(10))))",
    );
    expect(val(wb, "D3")).toBe("23");
  });

  it("named lambdas recurse; the depth limit errors instead of crashing", () => {
    const wb = base();
    wb.defineLambda("FACTORIAL", "LAMBDA(n,IF(n<=1,1,n*FACTORIAL(n-1)))");
    wb.setFormula("Sheet1", "D1", "FACTORIAL(6)");
    expect(val(wb, "D1")).toBe("720");
    wb.defineLambda("CD", "LAMBDA(n,IF(n<=0,0,CD(n-1)+1))");
    wb.setFormula("Sheet1", "D2", "CD(200)");
    expect(val(wb, "D2")).toBe("200");
    wb.setFormula("Sheet1", "D3", "CD(100000)");
    expect(val(wb, "D3")).toBe("#CALC!");
  });

  it("MAP broadcasts, mismatched arity is #VALUE!, errors stay per-element", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "MAP(A1:A4,LAMBDA(x,x*x))");
    expect(column(wb, "D1", 4)).toEqual(["9", "1", "4", "16"]);
    wb.setFormula("Sheet1", "F1", "SUM(MAP(A1:A4,B1:B4,LAMBDA(x,y,x+y)))");
    expect(val(wb, "F1")).toBe("110");
    wb.setFormula("Sheet1", "F2", "MAP(A1:A4,LAMBDA(x,y,x+y))");
    expect(val(wb, "F2")).toBe("#VALUE!");
    wb.setFormula("Sheet1", "H1", "MAP(A1:A4,LAMBDA(x,IF(x=2,1/0,x*10)))");
    expect(column(wb, "H1", 4)).toEqual(["30", "10", "#DIV/0!", "40"]);
    wb.setFormula("Sheet1", "J1", "MAP(A1:A4,LAMBDA(x,LAMBDA(y,x+y)))");
    expect(column(wb, "J1", 4)).toEqual(["#CALC!", "#CALC!", "#CALC!", "#CALC!"]);
  });

  it("REDUCE folds; array accumulators spill; errors can be recovered", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "REDUCE(0,A1:A4,LAMBDA(a,v,a+v))");
    expect(val(wb, "D1")).toBe("10");
    wb.setFormula("Sheet1", "D2", "REDUCE(0,A1:A4,LAMBDA(a,v,IF(v=2,1/0,a+v)))");
    expect(val(wb, "D2")).toBe("#DIV/0!");
    wb.setFormula("Sheet1", "D3", "REDUCE(0,A1:A4,LAMBDA(a,v,IFERROR(IF(v=2,1/0,a+v),a)))");
    expect(val(wb, "D3")).toBe("8");
    wb.setFormula("Sheet1", "F1", "REDUCE(0,A1:A2,LAMBDA(a,v,HSTACK(a,v)))");
    expect(val(wb, "F1")).toBe("0");
    expect(val(wb, "G1")).toBe("3");
    expect(val(wb, "H1")).toBe("1");
  });

  it("SCAN spills running folds and stacks array accumulators", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "SCAN(0,A1:A4,LAMBDA(a,v,a+v))");
    expect(column(wb, "D1", 4)).toEqual(["3", "4", "6", "10"]);
    wb.setFormula("Sheet1", "F1", "SCAN(0,A1:A2,LAMBDA(a,v,HSTACK(a,v)))");
    expect(val(wb, "F1")).toBe("0");
    expect(val(wb, "G1")).toBe("3");
    expect(val(wb, "F2")).toBe("0");
    expect(val(wb, "G2")).toBe("3");
    expect(val(wb, "H2")).toBe("1");
  });

  it("BYROW and BYCOL pass rows/columns; array results are #VALUE!", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "BYROW(A1:B4,LAMBDA(row,SUM(row)))");
    expect(column(wb, "D1", 4)).toEqual(["13", "21", "32", "44"]);
    wb.setFormula("Sheet1", "F1", "BYCOL(A1:B4,LAMBDA(col,MAX(col)))");
    expect(val(wb, "F1")).toBe("4");
    expect(val(wb, "G1")).toBe("40");
    wb.setFormula("Sheet1", "F2", "BYROW(A1:A4,LAMBDA(row,row))");
    expect(column(wb, "F2", 4)).toEqual(["3", "1", "2", "4"]);
    wb.setFormula("Sheet1", "H1", "BYROW(A1:B4,LAMBDA(row,row))");
    expect(column(wb, "H1", 4)).toEqual(["#VALUE!", "#VALUE!", "#VALUE!", "#VALUE!"]);
  });

  it("MAKEARRAY uses 1-based indices and the shared cell cap", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "MAKEARRAY(2,3,LAMBDA(rr,cc,rr*cc))");
    expect(val(wb, "D1")).toBe("1");
    expect(val(wb, "E1")).toBe("2");
    expect(val(wb, "F1")).toBe("3");
    expect(val(wb, "D2")).toBe("2");
    expect(val(wb, "F2")).toBe("6");
    wb.setFormula("Sheet1", "D4", "MAKEARRAY(0,3,LAMBDA(rr,cc,rr*cc))");
    expect(val(wb, "D4")).toBe("#VALUE!");
    wb.setFormula("Sheet1", "D5", "MAKEARRAY(4000,3000,LAMBDA(rr,cc,rr*cc))");
    expect(val(wb, "D5")).toBe("#VALUE!");
  });

  it("precedents flow through LET bindings and named-lambda bodies", () => {
    const wb = base();
    wb.setFormula("Sheet1", "D1", "LET(v,A1*2,v+1)");
    expect(val(wb, "D1")).toBe("7");
    wb.setCell("Sheet1", "A1", 10);
    expect(val(wb, "D1")).toBe("21");
    wb.defineLambda("ADDB", "LAMBDA(x,x+B1)");
    wb.setFormula("Sheet1", "D2", "ADDB(1)");
    expect(val(wb, "D2")).toBe("11");
    wb.setCell("Sheet1", "B1", 20);
    expect(val(wb, "D2")).toBe("21");
  });

  it("volatile lambda bodies make callers volatile-affected", () => {
    let calls = 0;
    const wb = new Workbook({
      random: () => {
        calls += 1;
        return 0.5;
      },
    });
    wb.defineLambda("R", "LAMBDA(x,x+RAND())");
    wb.setFormula("Sheet1", "A1", "R(1)");
    expect(val(wb, "A1")).toBe("1.5");
    expect(calls).toBe(1);
    wb.setCell("Sheet1", "Z9", 1);
    expect(val(wb, "A1")).toBe("1.5");
    expect(calls).toBe(2);
  });
});
