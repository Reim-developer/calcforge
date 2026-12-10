/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { isR1C1, parseA1, parseR1C1, type CellCoord, type RangeCoord } from "@/parser/address";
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
  /** Invocation of a computed callee: LAMBDA(x,x+1)(5), A1(5) via a reference callee. */
  | { readonly type: "invoke"; readonly callee: Node; readonly args: readonly Node[] }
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

/** One LET binding: a local name and its value expression. */
export interface LetBinding {
  readonly name: string;
  readonly value: Node;
}

/** The parsed shape of a LET call: sequential bindings and a body. */
export interface LetShape {
  readonly bindings: readonly LetBinding[];
  readonly body: Node;
}

/**
 * Whether a LET/LAMBDA name follows Excel's naming rules: a name
 * token that is not confusable with a cell reference (A1-style,
 * R1C1-style, or the single letters R and C).
 */
export function isValidLocalName(name: string): boolean {
  if (!/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(name)) return false;
  if (/^[RC]$/i.test(name)) return false;
  if (isR1C1(name)) return false;
  if (parseA1(name)) return false;
  return true;
}

/**
 * Interpret LET arguments. Returns undefined when the argument count
 * is wrong (fewer than three, or even); a binding whose name node is
 * not a plain valid name is kept with an empty name so evaluation
 * can report #NAME? for it.
 */
export function letShape(args: readonly Node[]): LetShape | undefined {
  if (args.length < 3 || args.length % 2 === 0) return undefined;
  const bindings: LetBinding[] = [];
  for (let i = 0; i + 1 < args.length; i += 2) {
    const nameNode = args[i];
    const value = args[i + 1];
    if (!nameNode || !value) return undefined;
    const name =
      nameNode.type === "name" && isValidLocalName(nameNode.name) ? nameNode.name : "";
    bindings.push({ name, value });
  }
  const body = args[args.length - 1];
  if (!body) return undefined;
  return { bindings, body };
}

/** One LAMBDA parameter; optional parameters use the [name] syntax. */
export interface LambdaParam {
  readonly name: string;
  readonly optional: boolean;
}

/** The parsed shape of a LAMBDA call: parameters and a body. */
export interface LambdaShape {
  readonly params: readonly LambdaParam[];
  readonly body: Node;
}

/**
 * Interpret LAMBDA arguments: every argument but the last is a
 * parameter (a plain name, or a bracketed name for an optional
 * parameter, which the parser reads as an unqualified structured
 * reference). Returns undefined when there is no body argument; a
 * parameter node of any other shape is kept with an empty name so
 * evaluation can report #NAME? for it.
 */
export function lambdaShape(args: readonly Node[]): LambdaShape | undefined {
  if (args.length < 1) return undefined;
  const params: LambdaParam[] = [];
  for (let i = 0; i + 1 < args.length; i += 1) {
    const node = args[i];
    if (!node) return undefined;
    if (node.type === "name" && isValidLocalName(node.name)) {
      params.push({ name: node.name, optional: false });
    } else if (
      node.type === "structuredref" &&
      node.table === undefined &&
      node.specifiers.length === 0 &&
      node.columnFrom !== undefined &&
      node.columnTo === undefined &&
      isValidLocalName(node.columnFrom)
    ) {
      params.push({ name: node.columnFrom, optional: true });
    } else {
      params.push({ name: "", optional: false });
    }
  }
  const body = args[args.length - 1];
  if (!body) return undefined;
  return { params, body };
}

export function collectPrecedents(
  node: Node,
  origin?: CellCoord,
  initialLocals?: ReadonlySet<string>,
): Precedents {
  const cells: { sheet: string | undefined; coord: CellCoord }[] = [];
  const ranges: RangeCoord[] = [];
  const ranges3d: { sheetFrom: string; sheetTo: string; range: RangeCoord }[] = [];
  const names: string[] = [];
  const tables: (string | undefined)[] = [];
  const spillRefs: { sheet: string | undefined; coord: CellCoord }[] = [];
  // Names bound by enclosing LET/LAMBDA scopes are locals, not
  // defined-name references, so they never become precedents. The
  // set is copied on scope entry; scopes are shallow in practice.
  const walk = (n: Node, locals: ReadonlySet<string>): void => {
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
        if (!locals.has(n.name.toUpperCase())) names.push(n.name);
        break;
      case "structuredref":
        tables.push(n.table);
        break;
      case "unary":
        walk(n.operand, locals);
        break;
      case "binary":
      case "intersect":
        walk(n.left, locals);
        walk(n.right, locals);
        break;
      case "union":
        for (const p of n.parts) walk(p, locals);
        break;
      case "invoke":
        walk(n.callee, locals);
        for (const a of n.args) walk(a, locals);
        break;
      case "call": {
        if (n.name === "LET") {
          const shape = letShape(n.args);
          if (shape) {
            const scope = new Set(locals);
            for (const binding of shape.bindings) {
              walk(binding.value, scope);
              if (binding.name !== "") scope.add(binding.name.toUpperCase());
            }
            walk(shape.body, scope);
            break;
          }
        }
        if (n.name === "LAMBDA") {
          const shape = lambdaShape(n.args);
          if (shape) {
            const scope = new Set(locals);
            for (const param of shape.params) {
              if (param.name !== "") scope.add(param.name.toUpperCase());
            }
            walk(shape.body, scope);
            break;
          }
        }
        if (!locals.has(n.name.toUpperCase())) {
          names.push(n.name);
          // A call whose name is a cell reference invokes the lambda
          // stored in that cell: the cell is a precedent.
          const refCoord =
            parseA1(n.name)?.coord ?? (origin ? parseR1C1(n.name, origin) : undefined);
          if (refCoord) cells.push({ sheet: undefined, coord: refCoord });
        }
        for (const a of n.args) walk(a, locals);
        break;
      }
      case "array":
        for (const r of n.rows) for (const c of r) walk(c, locals);
        break;
      case "literal":
      case "missing":
      case "error":
        break;
    }
  };
  walk(node, initialLocals ?? new Set<string>());
  return { cells, ranges, ranges3d, names, tables, spillRefs };
}
