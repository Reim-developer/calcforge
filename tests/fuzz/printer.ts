/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * AST printer and structural comparison for the parser
 * round-trip property. The printer parenthesizes every compound
 * node, so re-parsing printed text yields an equivalent AST
 * regardless of operator precedence. Comparison ignores
 * interning ids and sheet ids; numbers compare with === so -0
 * and 0 (indistinguishable after printing) match.
 */
import { colToLetters } from "@/parser/address";
import type { Node } from "@/parser/ast";
import type { CellValue } from "@/engine/types";

function sheetPrefix(sheet: string | undefined): string {
  if (sheet === undefined) return "";
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) ? `${sheet}!` : `'${sheet.replace(/'/g, "''")}'!`;
}

function literalText(value: CellValue): string {
  switch (value.kind) {
    case "number":
      if (Number.isNaN(value.value)) return "NA()";
      if (value.value === Number.POSITIVE_INFINITY) return "1E999";
      if (value.value === Number.NEGATIVE_INFINITY) return "-1E999";
      return String(value.value);
    case "string":
      return `"${value.value.replace(/"/g, '""')}"`;
    case "boolean":
      return value.value ? "TRUE" : "FALSE";
    case "error":
      return value.code;
    case "empty":
      return '""';
  }
}

const SPECIFIER_TEXT: Record<string, string> = {
  all: "#All",
  data: "#Data",
  headers: "#Headers",
  totals: "#Totals",
  thisrow: "#This Row",
};

/** Print an AST as formula text. */
export function printFormula(node: Node): string {
  switch (node.type) {
    case "literal":
      return literalText(node.value);
    case "error":
      return literalText(node.value);
    case "missing":
      return "";
    case "reference":
      return `${sheetPrefix(node.sheet)}${colToLetters(node.coord.col)}${node.coord.row}`;
    case "spillref":
      return `${sheetPrefix(node.sheet)}${colToLetters(node.coord.col)}${node.coord.row}#`;
    case "range": {
      const r = node.range;
      return `${sheetPrefix(r.sheet)}${colToLetters(r.startCol)}${r.startRow}:${colToLetters(r.endCol)}${r.endRow}`;
    }
    case "range3d": {
      const r = node.range;
      const from = sheetPrefix(node.sheetFrom).slice(0, -1);
      const to = sheetPrefix(node.sheetTo).slice(0, -1);
      return `${from}:${to}!${colToLetters(r.startCol)}${r.startRow}:${colToLetters(r.endCol)}${r.endRow}`;
    }
    case "name":
      return node.name;
    case "structuredref": {
      const table = node.table ?? "";
      const specs = node.specifiers.map((s) => SPECIFIER_TEXT[s] ?? s);
      const thisRow = node.specifiers.includes("thisrow");
      const column =
        node.columnFrom === undefined
          ? undefined
          : node.columnTo === undefined || node.columnTo === node.columnFrom
            ? node.columnFrom
            : `[${node.columnFrom}]:[${node.columnTo}]`;
      if (thisRow && column !== undefined) return `${table}[@${column}]`;
      const parts = [...specs.filter((s) => s !== "#This Row")];
      if (column !== undefined) parts.push(column);
      if (parts.length === 1) return `${table}[${parts[0]}]`;
      return `${table}[${parts.map((p) => `[${p}]`).join(",")}]`;
    }
    case "unary":
      return node.op === "%"
        ? `(${printFormula(node.operand)}%)`
        : `(${node.op}${printFormula(node.operand)})`;
    case "binary":
      return `(${printFormula(node.left)}${node.op}${printFormula(node.right)})`;
    case "intersect":
      return `(${printFormula(node.left)} ${printFormula(node.right)})`;
    case "union":
      return `(${node.parts.map(printFormula).join(",")})`;
    case "call":
      return `${node.name}(${node.args.map(printFormula).join(",")})`;
    case "invoke":
      return `${printFormula(node.callee)}(${node.args.map(printFormula).join(",")})`;
    case "array":
      return `{${node.rows.map((r) => r.map(printArrayElement).join(",")).join(";")}}`;
  }
}

/** Array-constant elements print without parentheses (the parser accepts literals and unary minus only). */
function printArrayElement(node: Node): string {
  if (node.type === "unary" && node.op === "-") return `-${printArrayElement(node.operand)}`;
  return printFormula(node);
}

function valuesEqual(a: CellValue, b: CellValue): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case "empty":
      return true;
    case "number":
      return b.kind === "number" && a.value === b.value;
    case "string":
      return b.kind === "string" && a.value === b.value;
    case "boolean":
      return b.kind === "boolean" && a.value === b.value;
    case "error":
      return b.kind === "error" && a.code === b.code;
  }
}

/** Structural AST equality, ignoring interning and sheet ids. */
export function astEqual(a: Node, b: Node): boolean {
  if (a.type !== b.type) return false;
  switch (a.type) {
    case "literal":
    case "error":
      return b.type === a.type && valuesEqual(a.value, b.value);
    case "missing":
      return true;
    case "reference":
    case "spillref":
      return (
        b.type === a.type &&
        (a.sheet ?? "").toUpperCase() === (b.sheet ?? "").toUpperCase() &&
        a.coord.row === b.coord.row &&
        a.coord.col === b.coord.col
      );
    case "range":
      return (
        b.type === "range" &&
        (a.range.sheet ?? "").toUpperCase() === (b.range.sheet ?? "").toUpperCase() &&
        a.range.startRow === b.range.startRow &&
        a.range.startCol === b.range.startCol &&
        a.range.endRow === b.range.endRow &&
        a.range.endCol === b.range.endCol
      );
    case "range3d":
      return (
        b.type === "range3d" &&
        a.sheetFrom.toUpperCase() === b.sheetFrom.toUpperCase() &&
        a.sheetTo.toUpperCase() === b.sheetTo.toUpperCase() &&
        a.range.startRow === b.range.startRow &&
        a.range.startCol === b.range.startCol &&
        a.range.endRow === b.range.endRow &&
        a.range.endCol === b.range.endCol
      );
    case "name":
      return b.type === "name" && a.name.toUpperCase() === b.name.toUpperCase();
    case "structuredref":
      return (
        b.type === "structuredref" &&
        (a.table ?? "").toUpperCase() === (b.table ?? "").toUpperCase() &&
        a.specifiers.join(",") === b.specifiers.join(",") &&
        (a.columnFrom ?? "") === (b.columnFrom ?? "") &&
        (a.columnTo ?? "") === (b.columnTo ?? "")
      );
    case "unary":
      return b.type === "unary" && a.op === b.op && astEqual(a.operand, b.operand);
    case "binary":
      return (
        b.type === "binary" &&
        a.op === b.op &&
        astEqual(a.left, b.left) &&
        astEqual(a.right, b.right)
      );
    case "intersect":
      return b.type === "intersect" && astEqual(a.left, b.left) && astEqual(a.right, b.right);
    case "union":
      return (
        b.type === "union" &&
        a.parts.length === b.parts.length &&
        a.parts.every((p, i) => {
          const q = b.parts[i];
          return q !== undefined && astEqual(p, q);
        })
      );
    case "call":
      return (
        b.type === "call" &&
        a.name.toUpperCase() === b.name.toUpperCase() &&
        a.args.length === b.args.length &&
        a.args.every((p, i) => {
          const q = b.args[i];
          return q !== undefined && astEqual(p, q);
        })
      );
    case "invoke":
      return (
        b.type === "invoke" &&
        astEqual(a.callee, b.callee) &&
        a.args.length === b.args.length &&
        a.args.every((p, i) => {
          const q = b.args[i];
          return q !== undefined && astEqual(p, q);
        })
      );
    case "array":
      return (
        b.type === "array" &&
        a.rows.length === b.rows.length &&
        a.rows.every((row, r) => {
          const other = b.rows[r];
          if (other === undefined) return false;
          return (
            row.length === other.length &&
            row.every((p, c) => {
              const q = other[c];
              return q !== undefined && astEqual(p, q);
            })
          );
        })
      );
  }
}
