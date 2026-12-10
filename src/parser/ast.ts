/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import {
  col,
  isR1C1,
  normalizeRange,
  parseA1,
  parseR1C1,
  row,
  type CellCoord,
  type RangeCoord,
} from "@/parser/address";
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
  /**
   * Structured references with their specifiers and columns, for
   * precise precedent resolution (cycle membership must see the
   * rectangle a structured reference actually reads, not the
   * whole table: a totals-row SUBTOTAL over a data column does
   * not read itself).
   */
  readonly structured: readonly {
    readonly table: string | undefined;
    readonly specifiers: readonly StructuredSpecifier[];
    readonly columnFrom: string | undefined;
    readonly columnTo: string | undefined;
  }[];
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
    const name = nameNode.type === "name" && isValidLocalName(nameNode.name) ? nameNode.name : "";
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

/**
 * Static overlap rectangles of an intersection whose operands
 * are plain references or ranges (possibly nested intersections)
 * on a single sheet, or undefined when an operand is not
 * statically a rectangle. An empty overlap yields an empty
 * list: the intersection is the constant #NULL!.
 */
function intersectPrecedentRects(
  node: Extract<Node, { type: "intersect" }>,
  originSheet: string | undefined,
): RangeCoord[] | undefined {
  const rectsOf = (n: Node): RangeCoord[] | undefined => {
    switch (n.type) {
      case "reference": {
        const sheet = n.sheetId !== undefined ? sharedInterner.sheetName(n.sheetId) : n.sheet;
        return [
          {
            sheet,
            startRow: n.coord.row,
            startCol: n.coord.col,
            endRow: n.coord.row,
            endCol: n.coord.col,
          },
        ];
      }
      case "range":
        return [normalizeRange(n.range)];
      case "intersect": {
        const left = rectsOf(n.left);
        const right = rectsOf(n.right);
        if (!left || !right) return undefined;
        return overlapRects(left, right);
      }
      case "array":
      case "binary":
      case "call":
      case "error":
      case "invoke":
      case "literal":
      case "missing":
      case "name":
      case "range3d":
      case "spillref":
      case "structuredref":
      case "unary":
      case "union":
        return undefined;
    }
  };
  const overlapRects = (left: RangeCoord[], right: RangeCoord[]): RangeCoord[] | undefined => {
    const overlaps: RangeCoord[] = [];
    for (const l of left) {
      for (const r of right) {
        const lSheet = l.sheet ?? originSheet;
        const rSheet = r.sheet ?? originSheet;
        const bothRelative = l.sheet === undefined && r.sheet === undefined;
        if (!bothRelative) {
          if (lSheet === undefined || rSheet === undefined) return undefined;
          // Rectangles on different sheets never overlap: the
          // intersection is the constant #NULL! with no
          // precedents, as in Excel.
          if (lSheet.toUpperCase() !== rSheet.toUpperCase()) return [];
        }
        const startRow = Math.max(l.startRow, r.startRow);
        const startCol = Math.max(l.startCol, r.startCol);
        const endRow = Math.min(l.endRow, r.endRow);
        const endCol = Math.min(l.endCol, r.endCol);
        if (startRow <= endRow && startCol <= endCol) {
          overlaps.push({
            sheet: l.sheet ?? r.sheet,
            startRow: row(startRow),
            startCol: col(startCol),
            endRow: row(endRow),
            endCol: col(endCol),
          });
        }
      }
    }
    return overlaps;
  };
  const left = rectsOf(node.left);
  const right = rectsOf(node.right);
  if (!left || !right) return undefined;
  return overlapRects(left, right);
}

/**
 * Record an invalid LET/LAMBDA binding name in the precedent
 * scope so body occurrences of it are not precedents: a name
 * node suppresses name precedents of that text; a reference
 * node (the parser reads RC and A1-style binding names as
 * references) suppresses references to that coordinate.
 */
function suppressInvalidLocal(
  nameNode: Node | undefined,
  scope: Set<string>,
  suppressed: Set<string>,
): void {
  if (!nameNode) return;
  if (nameNode.type === "name") {
    scope.add(nameNode.name.toUpperCase());
  } else if (nameNode.type === "reference") {
    const sheet =
      nameNode.sheetId !== undefined ? sharedInterner.sheetName(nameNode.sheetId) : nameNode.sheet;
    if (sheet === undefined) {
      suppressed.add(`${nameNode.coord.row},${nameNode.coord.col}`);
    }
  }
}

export function collectPrecedents(
  node: Node,
  origin?: CellCoord,
  initialLocals?: ReadonlySet<string>,
  originSheet?: string,
): Precedents {
  const cells: { sheet: string | undefined; coord: CellCoord }[] = [];
  const ranges: RangeCoord[] = [];
  const ranges3d: { sheetFrom: string; sheetTo: string; range: RangeCoord }[] = [];
  const names: string[] = [];
  const tables: (string | undefined)[] = [];
  const structured: Precedents["structured"][number][] = [];
  const spillRefs: { sheet: string | undefined; coord: CellCoord }[] = [];
  // Names bound by enclosing LET/LAMBDA scopes are locals, not
  // defined-name references, so they never become precedents. The
  // set is copied on scope entry; scopes are shallow in practice.
  // References matching an invalid LET/LAMBDA binding name are
  // occurrences of that (invalid) local, not cell precedents:
  // the parser reads a binding name like RC as a reference to
  // the origin cell, and counting it would make LET(RC,5,RC)
  // a self-cycle instead of the #NAME? it evaluates to.
  const walk = (n: Node, locals: ReadonlySet<string>, suppressed: ReadonlySet<string>): void => {
    switch (n.type) {
      case "reference": {
        const sheet = n.sheetId !== undefined ? sharedInterner.sheetName(n.sheetId) : n.sheet;
        if (sheet === undefined && suppressed.has(`${n.coord.row},${n.coord.col}`)) {
          break;
        }
        cells.push({ sheet, coord: n.coord });
        break;
      }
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
        structured.push({
          table: n.table,
          specifiers: n.specifiers,
          columnFrom: n.columnFrom,
          columnTo: n.columnTo,
        });
        break;
      case "unary":
        walk(n.operand, locals, suppressed);
        break;
      case "binary":
        walk(n.left, locals, suppressed);
        walk(n.right, locals, suppressed);
        break;
      case "intersect": {
        // An intersection's precedents are the overlap only, as
        // in Excel: cells outside the overlap are never read,
        // so they neither dirty the formula nor form cycles
        // with it. Narrow statically when both sides are plain
        // references or ranges on one sheet; otherwise collect
        // both sides.
        const overlaps = intersectPrecedentRects(n, originSheet);
        if (overlaps) {
          for (const rect of overlaps) ranges.push(rect);
        } else {
          walk(n.left, locals, suppressed);
          walk(n.right, locals, suppressed);
        }
        break;
      }
      case "union":
        for (const p of n.parts) walk(p, locals, suppressed);
        break;
      case "invoke":
        walk(n.callee, locals, suppressed);
        for (const a of n.args) walk(a, locals, suppressed);
        break;
      case "call": {
        if (n.name === "LET") {
          const shape = letShape(n.args);
          if (shape) {
            const scope = new Set(locals);
            const suppressedScope = new Set(suppressed);
            shape.bindings.forEach((binding, i) => {
              walk(binding.value, scope, suppressedScope);
              if (binding.name !== "") {
                scope.add(binding.name.toUpperCase());
              } else {
                suppressInvalidLocal(n.args[i * 2], scope, suppressedScope);
              }
            });
            walk(shape.body, scope, suppressedScope);
            break;
          }
        }
        if (n.name === "LAMBDA") {
          const shape = lambdaShape(n.args);
          if (shape) {
            const scope = new Set(locals);
            const suppressedScope = new Set(suppressed);
            shape.params.forEach((param, i) => {
              if (param.name !== "") {
                scope.add(param.name.toUpperCase());
              } else {
                suppressInvalidLocal(n.args[i], scope, suppressedScope);
              }
            });
            walk(shape.body, scope, suppressedScope);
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
        for (const a of n.args) walk(a, locals, suppressed);
        break;
      }
      case "array":
        for (const r of n.rows) for (const c of r) walk(c, locals, suppressed);
        break;
      case "literal":
      case "missing":
      case "error":
        break;
    }
  };
  walk(node, initialLocals ?? new Set<string>(), new Set<string>());
  return { cells, ranges, ranges3d, names, tables, structured, spillRefs };
}
