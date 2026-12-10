/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel criteria matching for the COUNTIF/SUMIF family.
 *
 * Semantics (Excel criteria engine, not cell comparison):
 * - Equality criteria are type-aware. A numeric criteria value
 *   matches number cells; a text criteria that parses as a number
 *   or a date also matches numeric text cells. A "TRUE"/"FALSE"
 *   text criteria matches boolean cells and matching text cells.
 *   A blank criteria cell acts as the numeric criteria 0.
 * - Empty cells match only the empty criteria ("=" or ""). The
 *   "<>" criteria matches every non-empty cell, error cells
 *   included; "<>x" matches every cell not equal to x, error
 *   cells included.
 * - Relational criteria (<, <=, >, >=) with a numeric operand
 *   compare number cells and numeric text cells; an empty cell
 *   compares as 0. Boolean and non-numeric text cells never match
 *   a numeric relational criteria. A boolean operand compares
 *   boolean cells only; a text operand compares text cells (empty
 *   as "").
 * - Wildcards (* and ?, ~ escapes) apply to equality criteria.
 *   A pattern with a literal character also matches number cells
 *   by their general-format text ("1*" matches 123); a pattern of
 *   wildcards only matches text cells ("*" counts text).
 */
import { numberToText, parseNumberText } from "@/engine/coercion";
import { parseDateTimeText } from "@/engine/dates";
import type { CellValue } from "@/engine/types";

export type CriteriaPredicate = (value: CellValue) => boolean;

function wildcardToRegExp(pattern: string): RegExp {
  let out = "^";
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i] ?? "";
    if (ch === "~" && i + 1 < pattern.length && "*?~".includes(pattern[i + 1] ?? "")) {
      const next = pattern[i + 1] ?? "";
      out += next.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      i += 1;
    } else if (ch === "*") {
      out += ".*";
    } else if (ch === "?") {
      out += ".";
    } else {
      out += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }
  }
  out += "$";
  return new RegExp(out, "i");
}

function hasWildcard(s: string): boolean {
  // Escaped wildcards (~*, ~?) still need the pattern path.
  return /[*?]/.test(s);
}

/** True when the pattern contains a character matched literally. */
function hasLiteralChar(s: string): boolean {
  return s.replace(/~[*?~]/g, "").replace(/[*?]/g, "") !== "" || /~[*?~]/.test(s);
}

/**
 * Wildcard equality used by criteria and by exact-match lookups
 * (MATCH/VLOOKUP type 0, XLOOKUP match_mode 2).
 */
export function wildcardEqual(pattern: string, value: CellValue): boolean {
  const re = wildcardToRegExp(pattern);
  if (value.kind === "string") return re.test(value.value);
  if (value.kind === "number") {
    return hasLiteralChar(pattern) && re.test(numberToText(value.value));
  }
  return false;
}

const OP_RE = /^(<=|>=|<>|<|>|=)([\s\S]*)$/;

type Operand =
  | { readonly kind: "number"; readonly value: number; readonly fromDate: boolean }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "text"; readonly value: string };

function parseOperand(text: string): Operand {
  const n = parseNumberText(text);
  if (n !== undefined) return { kind: "number", value: n, fromDate: false };
  const d = parseDateTimeText(text);
  if (d !== undefined) return { kind: "number", value: d, fromDate: true };
  const upper = text.toUpperCase();
  if (upper === "TRUE") return { kind: "boolean", value: true };
  if (upper === "FALSE") return { kind: "boolean", value: false };
  return { kind: "text", value: text };
}

/** Numeric view of a cell for numeric criteria; undefined = no match. */
function numericView(v: CellValue, fromDate: boolean): number | undefined {
  switch (v.kind) {
    case "number":
      return v.value;
    case "string": {
      const n = parseNumberText(v.value);
      if (n !== undefined) return n;
      return fromDate ? parseDateTimeText(v.value) : undefined;
    }
    case "empty":
      return 0;
    case "boolean":
    case "error":
      return undefined;
  }
}

function equalityPredicate(operand: Operand): CriteriaPredicate {
  switch (operand.kind) {
    case "number":
      return (v) => {
        if (v.kind === "number") return v.value === operand.value;
        if (v.kind === "string") return numericView(v, operand.fromDate) === operand.value;
        return false;
      };
    case "boolean":
      return (v) =>
        (v.kind === "boolean" && v.value === operand.value) ||
        (v.kind === "string" && v.value.toUpperCase() === (operand.value ? "TRUE" : "FALSE"));
    case "text": {
      if (hasWildcard(operand.value)) {
        return (v) => wildcardEqual(operand.value, v);
      }
      const target = operand.value.toUpperCase();
      return (v) => v.kind === "string" && v.value.toUpperCase() === target;
    }
  }
}

function comparisonPredicate(op: string, operand: Operand): CriteriaPredicate {
  const test = (c: number): boolean => {
    switch (op) {
      case "<":
        return c < 0;
      case "<=":
        return c <= 0;
      case ">":
        return c > 0;
      case ">=":
        return c >= 0;
      default:
        return false;
    }
  };
  switch (operand.kind) {
    case "number":
      return (v) => {
        const n = numericView(v, operand.fromDate);
        return n !== undefined && test(n < operand.value ? -1 : n > operand.value ? 1 : 0);
      };
    case "boolean":
      return (v) => {
        if (v.kind !== "boolean") return false;
        return test(v.value === operand.value ? 0 : v.value ? 1 : -1);
      };
    case "text": {
      const target = operand.value.toUpperCase();
      return (v) => {
        if (v.kind !== "string" && v.kind !== "empty") return false;
        const text = v.kind === "string" ? v.value.toUpperCase() : "";
        return test(text < target ? -1 : text > target ? 1 : 0);
      };
    }
  }
}

export function compileCriteria(criteria: CellValue): CriteriaPredicate {
  switch (criteria.kind) {
    case "error":
      return () => false;
    case "number": {
      const target = criteria.value;
      return (v) => v.kind === "number" && v.value === target;
    }
    case "boolean": {
      const target = criteria.value;
      return (v) => v.kind === "boolean" && v.value === target;
    }
    case "empty":
      // A blank criteria cell dereferences to 0.
      return (v) => v.kind === "number" && v.value === 0;
    case "string": {
      const text = criteria.value;
      const m = OP_RE.exec(text);
      const op = m ? (m[1] ?? "=") : "=";
      const operandText = m ? (m[2] ?? "") : text;
      if (operandText === "" && op === "=") {
        return (v) => v.kind === "empty" || (v.kind === "string" && v.value === "");
      }
      if (operandText === "" && op === "<>") {
        return (v) => !(v.kind === "empty" || (v.kind === "string" && v.value === ""));
      }
      const operand: Operand =
        operandText === ""
          ? { kind: "number", value: 0, fromDate: false }
          : parseOperand(operandText);
      if (op === "=") return equalityPredicate(operand);
      if (op === "<>") {
        const eq = equalityPredicate(operand);
        return (v) => v.kind === "error" || !eq(v);
      }
      return comparisonPredicate(op, operand);
    }
  }
}
