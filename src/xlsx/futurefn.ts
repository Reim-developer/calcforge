/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Future-function prefixes for OOXML: functions introduced after
 * Excel 2007 are stored with an "_xlfn." prefix (dynamic-array
 * functions use "_xlfn._xlws."). The writer adds prefixes; the
 * reader strips them so formulas evaluate under plain names.
 */

/** Dynamic-array functions stored as _xlfn._xlws.NAME. */
const XLWS_FUNCTIONS = new Set([
  "DROP",
  "FILTER",
  "HSTACK",
  "RANDARRAY",
  "SEQUENCE",
  "SORT",
  "SORTBY",
  "TAKE",
  "UNIQUE",
  "VSTACK",
]);

/** Other post-2007 functions stored as _xlfn.NAME. */
const XLFN_FUNCTIONS = new Set([
  "BYCOL",
  "BYROW",
  "CONCAT",
  "DAYS",
  "IFNA",
  "IFS",
  "ISOMITTED",
  "LAMBDA",
  "LET",
  "MAKEARRAY",
  "MAP",
  "MAXIFS",
  "MINIFS",
  "PERCENTILE.INC",
  "REDUCE",
  "SCAN",
  "SWITCH",
  "TEXTAFTER",
  "TEXTBEFORE",
  "TEXTJOIN",
  "TEXTSPLIT",
  "XLOOKUP",
  "XMATCH",
]);

/**
 * Add future-function prefixes to function calls in a formula.
 * String literals are left untouched.
 */
export function prefixFutureFunctions(formula: string): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i] ?? "";
    if (ch === '"') {
      const end = formula.indexOf('"', i + 1);
      const stop = end < 0 ? formula.length : end + 1;
      out += formula.slice(i, stop);
      i = stop;
      continue;
    }
    if (/[A-Za-z_]/.test(ch)) {
      let j = i;
      while (j < formula.length && /[A-Za-z0-9_.]/.test(formula[j] ?? "")) j += 1;
      const name = formula.slice(i, j);
      const upper = name.toUpperCase();
      if (formula[j] === "(" && XLWS_FUNCTIONS.has(upper)) {
        out += `_xlfn._xlws.${name}`;
      } else if (formula[j] === "(" && XLFN_FUNCTIONS.has(upper)) {
        out += `_xlfn.${name}`;
      } else {
        out += name;
      }
      i = j;
      continue;
    }
    out += ch;
    i += 1;
  }
  return out;
}

/** Remove _xlfn. / _xlfn._xlws. prefixes from a stored formula. */
export function stripFuturePrefixes(formula: string): string {
  return formula.replace(/_xlfn\._xlws\./gi, "").replace(/_xlfn\./gi, "");
}
