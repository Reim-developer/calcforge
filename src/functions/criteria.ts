/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel criteria matching for COUNTIF/SUMIF family: comparison prefixes,
 * wildcards (* ? with ~ escapes), case-insensitive text, empty handling.
 */
import { compareValues, parseNumberText } from "../engine/coercion.js";
import { num, str, type CellValue } from "../engine/types.js";

export type CriteriaPredicate = (value: CellValue) => boolean;

function wildcardToRegExp(pattern: string): RegExp {
  let out = "^";
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i] ?? "";
    if (ch === "~" && i + 1 < pattern.length) {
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
  return /[*?]/.test(s.replace(/~[*?~]/g, ""));
}

const OP_RE = /^(<=|>=|<>|<|>|=)([\s\S]*)$/;

export function compileCriteria(criteria: CellValue): CriteriaPredicate {
  if (criteria.kind === "error") return () => false;
  if (criteria.kind === "number") {
    const target = criteria.value;
    return (v) => v.kind === "number" && v.value === target;
  }
  if (criteria.kind === "boolean") {
    const target = criteria.value;
    return (v) => v.kind === "boolean" && v.value === target;
  }
  if (criteria.kind === "empty") {
    return (v) => v.kind === "empty" || (v.kind === "number" && v.value === 0);
  }
  const text = criteria.value;
  const m = OP_RE.exec(text);
  const op = m ? (m[1] ?? "=") : "=";
  const operandText = m ? (m[2] ?? "") : text;

  // "=" alone matches empty cells; "<>" alone matches non-empty.
  if (operandText === "" && op === "=") {
    return (v) => v.kind === "empty" || (v.kind === "string" && v.value === "");
  }
  if (operandText === "" && op === "<>") {
    return (v) => !(v.kind === "empty" || (v.kind === "string" && v.value === ""));
  }

  const operandNumber = parseNumberText(operandText);
  const operand: CellValue =
    operandNumber !== undefined
      ? num(operandNumber)
      : operandText.toUpperCase() === "TRUE"
        ? { kind: "boolean", value: true }
        : operandText.toUpperCase() === "FALSE"
          ? { kind: "boolean", value: false }
          : str(operandText);

  if (op === "=" || op === "<>") {
    if (operand.kind === "string" && hasWildcard(operand.value)) {
      const re = wildcardToRegExp(operand.value);
      const matches = (v: CellValue): boolean => {
        if (v.kind === "string") return re.test(v.value);
        if (v.kind === "empty") return re.test("");
        return false;
      };
      return op === "=" ? matches : (v) => !matches(v);
    }
    const eq = (v: CellValue): boolean => {
      if (v.kind === "error") return false;
      if (operand.kind === "number") return v.kind === "number" && v.value === operand.value;
      if (operand.kind === "boolean") return v.kind === "boolean" && v.value === operand.value;
      if (v.kind === "string")
        return v.value.toUpperCase() === (operand as { value: string }).value.toUpperCase();
      if (v.kind === "empty") return (operand as { value: string }).value === "";
      return false;
    };
    return op === "=" ? eq : (v) => v.kind !== "error" && !eq(v);
  }

  if (operand.kind === "number") {
    // Numeric criteria match numbers (and numeric text) only; text and
    // booleans do not participate in numeric comparisons.
    return (v) => {
      let n: number | undefined;
      if (v.kind === "number") n = v.value;
      else if (v.kind === "string") n = parseNumberText(v.value);
      if (n === undefined) return false;
      switch (op) {
        case "<":
          return n < operand.value;
        case "<=":
          return n <= operand.value;
        case ">":
          return n > operand.value;
        case ">=":
          return n >= operand.value;
        default:
          return false;
      }
    };
  }
  if (operand.kind === "boolean") {
    return (v) => {
      if (v.kind !== "boolean") return false;
      const c = compareValues(v, operand);
      if (typeof c !== "number") return false;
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
  }
  return (v) => {
    if (v.kind === "error") return false;
    if (v.kind !== "string" && v.kind !== "empty") return false;
    const c = compareValues(v, operand);
    if (typeof c !== "number") return false;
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
}
