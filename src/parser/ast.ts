/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import type { CellCoord, RangeCoord } from "@/parser/address";
import { sharedInterner } from "@/parser/interner";
import type { CellValue } from "@/engine/types";

export const BINARY_OPS = ["+", "-", "*", "/", "^", "&", "=", "<>", "<", "<=", ">", ">="] as const;

export type BinaryOp = (typeof BINARY_OPS)[number];

export const UNARY_OPS = ["-", "+", "%"] as const;

export type UnaryOp = (typeof UNARY_OPS)[number];

export const STRUCTURED_SPECIFIERS = ["all", "data", "headers", "totals", "thisrow"] as const;

export type StructuredSpecifier = (typeof STRUCTURED_SPECIFIERS)[number];

export type Node =
  | { readonly type: "literal"; readonly value: CellValue }
  | {
      readonly type: "reference";
      readonly sheet: string | undefined;
      readonly sheetId: number | undefined;
      readonly coord: CellCoord;
    }
  | { readonly type: "range"; readonly range: RangeCoord }
  | {
      readonly type: "range3d";
      /** First sheet of the span (as written; resolved case-insensitively). */
      readonly sheetFrom: string;
      /** Last sheet of the span. The span covers every sheet between. */
      readonly sheetTo: string;
      /** Cell rectangle applied on each sheet of the span (sheet unset). */
      readonly range: RangeCoord;
    }
  | {
      readonly type: "spillref";
      readonly sheet: string | undefined;
      readonly sheetId: number | undefined;
      readonly coord: CellCoord;
    }
  | { readonly type: "name"; readonly name: string }
  | {
      readonly type: "structuredref";
      /** Table name as written; undefined for unqualified refs ([@Col]). */
      readonly table: string | undefined;
      /** Normalized specifiers: all, data, headers, totals, thisrow. */
      readonly specifiers: readonly StructuredSpecifier[];
      readonly columnFrom: string | undefined;
      readonly columnTo: string | undefined;
    }
  | { readonly type: "unary"; readonly op: UnaryOp; readonly operand: Node }
  | { readonly type: "binary"; readonly op: BinaryOp; readonly left: Node; readonly right: Node }
  /** Intersection operator (space): the overlap of two references. */
  | { readonly type: "intersect"; readonly left: Node; readonly right: Node }
  /** Union operator (comma in parentheses): several reference areas. */
  | { readonly type: "union"; readonly parts: readonly Node[] }
  | {
      readonly type: "call";
      /** Canonical (upper-case) function name. */
      readonly name: string;
      /** Interned function-name id for registry dispatch. */
      readonly nameId: number;
      readonly args: readonly Node[];
    }
  | { readonly type: "array"; readonly rows: readonly (readonly Node[])[] }
  | { readonly type: "missing" }
  | { readonly type: "error"; readonly value: CellValue };

export interface Precedents {
  readonly cells: readonly { readonly sheet: string | undefined; readonly coord: CellCoord }[];
  readonly ranges: readonly RangeCoord[];
  /** 3D references: the rectangle applies on every sheet of the span. */
  readonly ranges3d: readonly {
    readonly sheetFrom: string;
    readonly sheetTo: string;
    readonly range: RangeCoord;
  }[];
  readonly names: readonly string[];
  /** Tables named by structured references (undefined = containing table). */
  readonly tables: readonly (string | undefined)[];
  /** Spill-range references (A1#): precedents are the anchor cell plus its spill range. */
  readonly spillRefs: readonly {
    readonly sheet: string | undefined;
    readonly coord: CellCoord;
  }[];
}

export function collectPrecedents(node: Node): Precedents {
  const cells: { sheet: string | undefined; coord: CellCoord }[] = [];
  const ranges: RangeCoord[] = [];
  const ranges3d: { sheetFrom: string; sheetTo: string; range: RangeCoord }[] = [];
  const names: string[] = [];
  const tables: (string | undefined)[] = [];
  const spillRefs: { sheet: string | undefined; coord: CellCoord }[] = [];
  const walk = (n: Node): void => {
    switch (n.type) {
      case "reference":
        cells.push({
          sheet: n.sheetId !== undefined ? sharedInterner.sheetName(n.sheetId) : n.sheet,
          coord: n.coord,
        });
        break;
      case "spillref": {
        const sheet = n.sheetId !== undefined ? sharedInterner.sheetName(n.sheetId) : n.sheet;
        cells.push({ sheet, coord: n.coord });
        spillRefs.push({ sheet, coord: n.coord });
        break;
      }
      case "range":
        ranges.push(n.range);
        break;
      case "range3d":
        ranges3d.push({ sheetFrom: n.sheetFrom, sheetTo: n.sheetTo, range: n.range });
        break;
      case "name":
        names.push(n.name);
        break;
      case "structuredref":
        tables.push(n.table);
        break;
      case "unary":
        walk(n.operand);
        break;
      case "binary":
      case "intersect":
        walk(n.left);
        walk(n.right);
        break;
      case "union":
        for (const p of n.parts) walk(p);
        break;
      case "call":
        for (const a of n.args) walk(a);
        break;
      case "array":
        for (const r of n.rows) for (const c of r) walk(c);
        break;
      case "literal":
      case "missing":
      case "error":
        break;
    }
  };
  walk(node);
  return { cells, ranges, ranges3d, names, tables, spillRefs };
}
