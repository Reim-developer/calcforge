/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Formula parser. Excel precedence (tightest last in this list is loosest):
 * reference/range, unary minus, percent, exponentiation (left-associative
 * in Excel), multiplication/division, addition/subtraction, concatenation,
 * comparison. Unary minus binds tighter than ^, so -2^2 = 4.
 *
 * Tokens come from the pull lexer in lexer.ts.
 */
import {
  col,
  isR1C1,
  lettersToCol,
  MAX_COL,
  MAX_ROW,
  normalizeRange,
  parseA1,
  parseR1C1,
  row,
  type CellCoord,
  type RangeCoord,
} from "@/parser/address";
import type { BinaryOp, Node, StructuredSpecifier } from "@/parser/ast";
import {
  FormulaParseError,
  Lexer,
  T_COLON,
  T_COMMA,
  T_EOF,
  T_IDENT,
  T_LBRACE,
  T_LPAREN,
  T_NUMBER,
  T_OP,
  T_PERCENT,
  T_RBRACE,
  T_RPAREN,
  T_SEMICOLON,
  T_SHEETREF,
  T_STRING,
  T_TILDE,
  type Token,
  type TokenKind,
} from "@/parser/lexer";
import { sharedInterner } from "@/parser/interner";

export { FormulaParseError } from "@/parser/lexer";
import { bool, err, isErrorCode, num, str, type CellValue } from "@/engine/types";

export interface ParseOptions {
  /** Origin cell for R1C1 relative references. */
  readonly origin?: CellCoord;
}

/**
 * Maximum syntactic nesting (parentheses, calls, unary operators).
 * Deeper input fails with {@link FormulaParseError} instead of
 * overflowing the host stack in recursive descent. Excel caps
 * nesting far below this; 256 leaves generous headroom.
 */
const MAX_NESTING = 256;

/**
 * Maximum AST depth after parsing. Operator chains build left-deep
 * trees iteratively, so depth is checked separately from syntactic
 * nesting; the evaluator and precedent walkers recurse over AST
 * depth and stay well inside the host stack at this bound.
 */
const MAX_AST_DEPTH = 1024;

class Parser {
  private readonly lexer: Lexer;
  private readonly origin: CellCoord;
  private depth = 0;

  constructor(src: string, options: ParseOptions) {
    this.lexer = new Lexer(src);
    this.origin = options.origin ?? { row: row(1), col: col(1) };
    this.lexer.next();
  }

  private get tok(): Token {
    return this.lexer.token;
  }

  private kind(): TokenKind {
    return this.lexer.token.kind;
  }

  private advance(): void {
    this.lexer.next();
  }

  /** Enter one syntactic nesting level; fails past {@link MAX_NESTING}. */
  private enter(): void {
    this.depth += 1;
    if (this.depth > MAX_NESTING) {
      throw new FormulaParseError("formula nested too deeply", this.tok.pos);
    }
  }

  private exit(): void {
    this.depth -= 1;
  }

  private expect(kind: TokenKind): void {
    if (this.tok.kind !== kind) {
      throw new FormulaParseError(
        `expected token ${kind}, got ${this.tok.kind} ${JSON.stringify(this.tok.text)}`,
        this.tok.pos,
      );
    }
    this.advance();
  }

  parse(): Node {
    const node = this.parseComparison();
    if (this.tok.kind !== T_EOF) {
      throw new FormulaParseError(
        `unexpected trailing input ${JSON.stringify(this.tok.text)}`,
        this.tok.pos,
      );
    }
    return node;
  }

  private parseComparison(): Node {
    this.enter();
    try {
      return this.parseComparisonInner();
    } finally {
      this.exit();
    }
  }

  private parseComparisonInner(): Node {
    let left = this.parseConcat();
    while (this.tok.kind === T_OP) {
      const op = this.tok.text;
      if (op !== "=" && op !== "<>" && op !== "<" && op !== "<=" && op !== ">" && op !== ">=")
        break;
      this.advance();
      const right = this.parseConcat();
      left = { type: "binary", op: op as BinaryOp, left, right };
    }
    return left;
  }

  private parseConcat(): Node {
    let left = this.parseAddSub();
    while (this.tok.kind === T_OP && this.tok.text === "&") {
      this.advance();
      const right = this.parseAddSub();
      left = { type: "binary", op: "&", left, right };
    }
    return left;
  }

  private parseAddSub(): Node {
    let left = this.parseMulDiv();
    while (this.tok.kind === T_OP && (this.tok.text === "+" || this.tok.text === "-")) {
      const op = this.tok.text as BinaryOp;
      this.advance();
      const right = this.parseMulDiv();
      left = { type: "binary", op, left, right };
    }
    return left;
  }

  private parseMulDiv(): Node {
    let left = this.parsePower();
    while (this.tok.kind === T_OP && (this.tok.text === "*" || this.tok.text === "/")) {
      const op = this.tok.text as BinaryOp;
      this.advance();
      const right = this.parsePower();
      left = { type: "binary", op, left, right };
    }
    return left;
  }

  private parsePower(): Node {
    // Excel ^ is left-associative and unary minus binds tighter.
    let left = this.parseUnary();
    while (this.tok.kind === T_OP && this.tok.text === "^") {
      this.advance();
      const right = this.parseUnary();
      left = { type: "binary", op: "^", left, right };
    }
    return left;
  }

  private parseUnary(): Node {
    if (this.tok.kind === T_OP && this.tok.text === "-") {
      this.advance();
      this.enter();
      try {
        return { type: "unary", op: "-", operand: this.parseUnary() };
      } finally {
        this.exit();
      }
    }
    if (this.tok.kind === T_OP && this.tok.text === "+") {
      this.advance();
      this.enter();
      try {
        return { type: "unary", op: "+", operand: this.parseUnary() };
      } finally {
        this.exit();
      }
    }
    return this.parsePostfix();
  }

  private parsePostfix(): Node {
    let node = this.parseRefExpr();
    while (this.tok.kind === T_PERCENT) {
      this.advance();
      node = { type: "unary", op: "%", operand: node };
    }
    return node;
  }

  /**
   * Reference operators bind tightest: the spill-range postfix (#)
   * applies to a reference primary, then the intersection operator
   * (whitespace between two reference operands) chains left to right.
   */
  private parseRefExpr(): Node {
    let node = this.applySpillPostfix(this.parsePrimary());
    for (;;) {
      // Invocation of a computed callee binds tightest:
      // LAMBDA(x,x+1)(5), Sheet1!A1(5). Whitespace before the
      // parenthesis keeps the intersection reading instead.
      if (this.tok.kind === T_LPAREN && !this.tok.wsBefore) {
        this.advance();
        node = { type: "invoke", callee: node, args: this.parseCallArgs() };
        continue;
      }
      // LibreOffice writes the union operator as "~" in XLSX formulas.
      if (this.tok.kind === T_TILDE && isRefLikeNode(node)) {
        const pos = this.tok.pos;
        this.advance();
        const right = this.applySpillPostfix(this.parsePrimary());
        if (!isRefLikeNode(right)) {
          throw new FormulaParseError("union operand must be a reference", pos);
        }
        const parts: Node[] = node.type === "union" ? [...node.parts] : [node];
        if (right.type === "union") parts.push(...right.parts);
        else parts.push(right);
        node = { type: "union", parts };
        continue;
      }
      if (!this.tok.wsBefore || !isRefLikeNode(node) || !this.canStartRefOperand()) break;
      const pos = this.tok.pos;
      const right = this.applySpillPostfix(this.parsePrimary());
      if (!isRefLikeNode(right)) {
        throw new FormulaParseError("intersection operand must be a reference", pos);
      }
      node = { type: "intersect", left: node, right };
    }
    return node;
  }

  private applySpillPostfix(node: Node): Node {
    // Spill-range operator: a bare "#" token (lexed as an error-literal
    // ident with no error name) after a cell reference.
    if (this.tok.kind === T_IDENT && this.tok.text === "#" && node.type === "reference") {
      this.advance();
      return {
        type: "spillref",
        sheet: node.sheet,
        sheetId: node.sheetId,
        coord: node.coord,
      };
    }
    return node;
  }

  private canStartRefOperand(): boolean {
    const kind = this.tok.kind;
    return kind === T_IDENT || kind === T_SHEETREF || kind === T_LPAREN || kind === T_NUMBER;
  }

  private parsePrimary(): Node {
    const kind = this.tok.kind;
    const text = this.tok.text;
    const pos = this.tok.pos;
    const sheetId = this.tok.sheetId;
    const sheetToId = this.tok.sheetToId;
    switch (kind) {
      case T_NUMBER:
        this.advance();
        return this.maybeRange({ type: "literal", value: num(Number(text)) }, -1, text);
      case T_STRING:
        this.advance();
        return { type: "literal", value: str(text) };
      case T_LPAREN: {
        this.advance();
        const first = this.parseComparison();
        const afterFirst: TokenKind = this.tok.kind;
        if (afterFirst === T_COMMA) {
          // Union operator: commas inside parentheses join reference
          // areas; argument commas belong to the enclosing call.
          const parts: Node[] = [first];
          while (this.tok.kind === T_COMMA) {
            this.advance();
            parts.push(this.parseComparison());
          }
          this.expect(T_RPAREN);
          const flat: Node[] = [];
          for (const part of parts) {
            if (!isRefLikeNode(part)) {
              throw new FormulaParseError("union operand must be a reference", pos);
            }
            if (part.type === "union") flat.push(...part.parts);
            else flat.push(part);
          }
          return { type: "union", parts: flat };
        }
        this.expect(T_RPAREN);
        return first;
      }
      case T_LBRACE:
        this.advance();
        return this.parseArrayConstant();
      case T_SHEETREF:
        this.advance();
        return sheetToId >= 0
          ? this.parse3DRest(sheetId, sheetToId)
          : this.parseReferenceRest(sheetId);
      case T_IDENT:
        this.advance();
        return this.parseIdent(text);
      case T_OP:
      case T_RPAREN:
      case T_COMMA:
      case T_COLON:
      case T_RBRACE:
      case T_SEMICOLON:
      case T_PERCENT:
      case T_TILDE:
      case T_EOF:
        throw new FormulaParseError(`unexpected token ${JSON.stringify(text)}`, pos);
    }
  }

  private parseArrayConstant(): Node {
    const rows: Node[][] = [];
    let current: Node[] = [];
    for (;;) {
      if (this.tok.kind === T_RBRACE) {
        this.advance();
        rows.push(current);
        break;
      }
      if (this.tok.kind === T_SEMICOLON) {
        this.advance();
        rows.push(current);
        current = [];
        continue;
      }
      if (this.tok.kind === T_COMMA) {
        this.advance();
        continue;
      }
      current.push(this.parseArrayElement());
    }
    return { type: "array", rows };
  }

  private parseArrayElement(): Node {
    if (this.tok.kind === T_OP && this.tok.text === "-") {
      this.advance();
      this.enter();
      try {
        return { type: "unary", op: "-", operand: this.parseArrayElement() };
      } finally {
        this.exit();
      }
    }
    const kind = this.tok.kind;
    const text = this.tok.text;
    const pos = this.tok.pos;
    this.advance();
    if (kind === T_NUMBER) return { type: "literal", value: num(Number(text)) };
    if (kind === T_STRING) return { type: "literal", value: str(text) };
    if (kind === T_IDENT) {
      const up = text.toUpperCase();
      if (up === "TRUE") return { type: "literal", value: bool(true) };
      if (up === "FALSE") return { type: "literal", value: bool(false) };
      const e = errorLiteral(text);
      if (e) return { type: "literal", value: e };
    }
    throw new FormulaParseError("invalid array constant element", pos);
  }

  /** Parse a call argument list; the opening parenthesis is consumed. */
  private parseCallArgs(): Node[] {
    const args: Node[] = [];
    if (this.kind() !== T_RPAREN) {
      for (;;) {
        if (this.kind() === T_COMMA || this.kind() === T_RPAREN) {
          args.push({ type: "missing" });
        } else {
          args.push(this.parseComparison());
        }
        if (this.kind() === T_COMMA) {
          this.advance();
          continue;
        }
        break;
      }
    }
    this.expect(T_RPAREN);
    return args;
  }

  private parseIdent(text: string): Node {
    // Function call?
    if (this.kind() === T_LPAREN) {
      this.advance();
      const args = this.parseCallArgs();
      const canonical = text
        .toUpperCase()
        .replace(/^_XLFN\._XLWS\./, "")
        .replace(/^_XLFN\./, "");
      const nameId = sharedInterner.internFunction(canonical);
      return { type: "call", name: sharedInterner.functionName(nameId), nameId, args };
    }
    const up = text.toUpperCase();
    if (up === "TRUE") return { type: "literal", value: bool(true) };
    if (up === "FALSE") return { type: "literal", value: bool(false) };
    const e = errorLiteral(text);
    if (e) return { type: "literal", value: e };
    const ref = this.tryReference(text, -1);
    if (ref) return ref;
    if (text.includes("[")) return this.parseStructuredRef(text);
    // 3D reference with unquoted endpoints: Sheet1:Sheet3!A1. The colon
    // is ambiguous with ranges, so look ahead for a sheet reference.
    if (this.kind() === T_COLON) {
      const snap = this.lexer.snapshot();
      this.advance();
      if (this.kind() === T_SHEETREF) {
        const sheetToId = this.tok.sheetId;
        this.advance();
        return this.parse3DRest(sharedInterner.internSheet(text), sheetToId);
      }
      this.lexer.restore(snap);
    }
    if (/^\$?[A-Za-z]{1,3}$/.test(text) && this.kind() === T_COLON) {
      return this.parseWholeColumn(text, -1);
    }
    return { type: "name", name: text };
  }

  /**
   * Parse a structured reference token: Table1[Column],
   * Table1[[#All],[Column]], Table1[@Column], or the unqualified
   * forms [@Column] / [[#Data],[A]:[B]] used inside tables.
   */
  private parseStructuredRef(text: string): Node {
    const pos = this.tok.pos;
    const bracketStart = text.indexOf("[");
    const table = bracketStart > 0 ? text.slice(0, bracketStart) : undefined;
    const spec = text.slice(bracketStart);
    const inner = bracketInner(spec);
    if (inner === undefined) {
      throw new FormulaParseError(`malformed structured reference ${JSON.stringify(text)}`, pos);
    }
    const specifiers: StructuredSpecifier[] = [];
    let columnFrom: string | undefined;
    let columnTo: string | undefined;
    const addSpecifier = (raw: string): void => {
      const normalized = raw.toLowerCase().replace(/\s+/g, "");
      const map: Record<string, StructuredSpecifier> = {
        all: "all",
        data: "data",
        headers: "headers",
        totals: "totals",
        thisrow: "thisrow",
      };
      const found = map[normalized];
      if (!found) {
        throw new FormulaParseError(`unknown structured specifier #${raw}`, pos);
      }
      if (!specifiers.includes(found)) specifiers.push(found);
    };
    const addColumn = (raw: string): void => {
      if (columnFrom !== undefined) {
        throw new FormulaParseError("multiple columns in structured reference", pos);
      }
      columnFrom = unescapeColumn(raw);
    };
    const addItem = (raw: string): void => {
      if (raw.startsWith("#")) {
        addSpecifier(raw.slice(1));
      } else if (raw.startsWith("@")) {
        addSpecifier("this row");
        const rest = raw.slice(1);
        if (rest !== "") addColumn(rest);
      } else {
        addColumn(raw);
      }
    };
    if (inner.startsWith("[")) {
      // Multi-item form: [[#All],[Col]], [[#Data],[A]:[B]], [[@],[Col]]
      for (const segment of splitTopLevel(inner, ",")) {
        const rangeParts = splitTopLevel(segment, ":");
        if (rangeParts.length === 2) {
          const a = bracketInner(rangeParts[0] ?? "");
          const b = bracketInner(rangeParts[1] ?? "");
          if (a === undefined || b === undefined) {
            throw new FormulaParseError("malformed column range in structured reference", pos);
          }
          addColumn(a);
          columnTo = unescapeColumn(b);
        } else if (rangeParts.length === 1) {
          const item = bracketInner(segment);
          if (item === undefined) {
            throw new FormulaParseError("malformed item in structured reference", pos);
          }
          addItem(item);
        } else {
          throw new FormulaParseError("malformed column range in structured reference", pos);
        }
      }
    } else {
      addItem(inner);
    }
    return { type: "structuredref", table, specifiers, columnFrom, columnTo };
  }

  private parseReferenceRest(sheetId: number): Node {
    const kind = this.tok.kind;
    const text = this.tok.text;
    const pos = this.tok.pos;
    this.advance();
    if (kind === T_NUMBER) {
      return this.maybeRange({ type: "literal", value: num(Number(text)) }, sheetId, text);
    }
    if (kind !== T_IDENT) {
      throw new FormulaParseError("expected reference after sheet name", pos);
    }
    const ref = this.tryReference(text, sheetId);
    if (ref) return ref;
    if (/^\$?[A-Za-z]{1,3}$/.test(text) && this.tok.kind === T_COLON) {
      return this.parseWholeColumn(text, sheetId);
    }
    const sheet = sharedInterner.sheetName(sheetId);
    return { type: "name", name: `${sheet}!${text}` };
  }

  /** Parse the cell part of a 3D reference after SheetFrom:SheetTo!. */
  private parse3DRest(sheetFromId: number, sheetToId: number): Node {
    const sheetFrom = sharedInterner.sheetName(sheetFromId);
    const sheetTo = sharedInterner.sheetName(sheetToId);
    const kind = this.tok.kind;
    const text = this.tok.text;
    const pos = this.tok.pos;
    this.advance();
    const make = (range: RangeCoord): Node => ({
      type: "range3d",
      sheetFrom,
      sheetTo,
      range: normalizeRange({ ...range, sheet: undefined, sheetId: undefined }),
    });
    if (kind === T_NUMBER) {
      // Whole-row start: Sheet1:Sheet3!1:3
      if (this.tok.kind !== T_COLON) {
        throw new FormulaParseError("expected : in 3D whole-row reference", pos);
      }
      this.advance();
      const end = this.parseRangeEnd(-1);
      return make({
        sheet: undefined,
        startRow: row(Number(text)),
        startCol: col(1),
        endRow: end.coord.row,
        endCol: col(MAX_COL),
      });
    }
    if (kind !== T_IDENT) {
      throw new FormulaParseError("expected reference after 3D sheet span", pos);
    }
    const a1 = parseA1(text);
    const coord = a1?.coord ?? (isR1C1(text) ? parseR1C1(text, this.origin) : undefined);
    if (coord) {
      if (this.tok.kind === T_COLON) {
        this.advance();
        const end = this.parseRangeEnd(-1);
        return make({
          sheet: undefined,
          startRow: coord.row,
          startCol: coord.col,
          endRow: end.coord.row,
          endCol: end.coord.col,
        });
      }
      return make({
        sheet: undefined,
        startRow: coord.row,
        startCol: coord.col,
        endRow: coord.row,
        endCol: coord.col,
      });
    }
    if (/^\$?[A-Za-z]{1,3}$/.test(text) && this.tok.kind === T_COLON) {
      // Whole-column: Sheet1:Sheet3!A:B
      this.advance();
      const end = this.parseRangeEnd(-1);
      return make({
        sheet: undefined,
        startRow: row(1),
        startCol: col(lettersToCol(text.replace("$", ""))),
        endRow: row(MAX_ROW),
        endCol: end.coord.col,
      });
    }
    throw new FormulaParseError(`invalid 3D reference ${JSON.stringify(text)}`, pos);
  }

  private sheetNameOf(sheetId: number): string | undefined {
    return sheetId >= 0 ? sharedInterner.sheetName(sheetId) : undefined;
  }

  private tryReference(text: string, sheetId: number): Node | undefined {
    let coord: CellCoord | undefined;
    const a1 = parseA1(text);
    if (a1) coord = a1.coord;
    else if (isR1C1(text)) coord = parseR1C1(text, this.origin);
    if (!coord) return undefined;
    if (this.tok.kind === T_COLON) {
      this.advance();
      const end = this.parseRangeEnd(sheetId);
      const range = normalizeRange({
        sheet: this.sheetNameOf(end.sheetId >= 0 ? end.sheetId : sheetId),
        sheetId: end.sheetId >= 0 ? end.sheetId : sheetId >= 0 ? sheetId : undefined,
        startRow: coord.row,
        startCol: coord.col,
        endRow: end.coord.row,
        endCol: end.coord.col,
      });
      return { type: "range", range };
    }
    return {
      type: "reference",
      sheet: this.sheetNameOf(sheetId),
      sheetId: sheetId >= 0 ? sheetId : undefined,
      coord,
    };
  }

  private parseRangeEnd(sheetId: number): { coord: CellCoord; sheetId: number } {
    let endSheetId = sheetId;
    if (this.tok.kind === T_SHEETREF) {
      endSheetId = this.tok.sheetId;
      this.advance();
    }
    const kind = this.tok.kind;
    const text = this.tok.text;
    const pos = this.tok.pos;
    this.advance();
    if (kind === T_NUMBER) {
      return { coord: { row: row(Number(text)), col: col(MAX_COL) }, sheetId: endSheetId };
    }
    if (kind !== T_IDENT) throw new FormulaParseError("expected range end", pos);
    const a1 = parseA1(text);
    if (a1) return { coord: a1.coord, sheetId: endSheetId };
    if (isR1C1(text)) {
      const c = parseR1C1(text, this.origin);
      if (c) return { coord: c, sheetId: endSheetId };
    }
    if (/^\$?[A-Za-z]{1,3}$/.test(text)) {
      return {
        coord: { row: row(MAX_ROW), col: col(lettersToCol(text.replace("$", ""))) },
        sheetId: endSheetId,
      };
    }
    throw new FormulaParseError(`invalid range end ${JSON.stringify(text)}`, pos);
  }

  private parseWholeColumn(text: string, sheetId: number): Node {
    const startCol = lettersToCol(text.replace("$", ""));
    this.expect(T_COLON);
    const end = this.parseRangeEnd(sheetId);
    const effectiveSheetId = end.sheetId >= 0 ? end.sheetId : sheetId;
    const range: RangeCoord = normalizeRange({
      sheet: this.sheetNameOf(effectiveSheetId),
      sheetId: effectiveSheetId >= 0 ? effectiveSheetId : undefined,
      startRow: row(1),
      startCol: col(startCol),
      endRow: row(MAX_ROW),
      endCol: end.coord.col,
    });
    return { type: "range", range };
  }

  private maybeRange(node: Node, sheetId: number, text: string): Node {
    if (this.tok.kind === T_COLON) {
      this.advance();
      const end = this.parseRangeEnd(sheetId);
      const effectiveSheetId = end.sheetId >= 0 ? end.sheetId : sheetId;
      const range = normalizeRange({
        sheet: this.sheetNameOf(effectiveSheetId),
        sheetId: effectiveSheetId >= 0 ? effectiveSheetId : undefined,
        startRow: row(Number(text)),
        startCol: col(1),
        endRow: end.coord.row,
        endCol: col(MAX_COL),
      });
      return { type: "range", range };
    }
    return node;
  }
}

/** Inner text of a single balanced [...] group, or undefined. */
function bracketInner(spec: string): string | undefined {
  if (!spec.startsWith("[")) return undefined;
  let depth = 0;
  for (let i = 0; i < spec.length; i += 1) {
    const ch = spec[i] ?? "";
    if (ch === "'") {
      i += 1;
      continue;
    }
    if (ch === "[") depth += 1;
    else if (ch === "]") {
      depth -= 1;
      if (depth === 0) return i === spec.length - 1 ? spec.slice(1, i) : undefined;
    }
  }
  return undefined;
}

/** Split on a separator that appears at bracket depth zero. */
function splitTopLevel(text: string, sep: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i] ?? "";
    if (ch === "'") {
      i += 1;
      continue;
    }
    if (ch === "[") depth += 1;
    else if (ch === "]") depth -= 1;
    else if (ch === sep && depth === 0) {
      parts.push(text.slice(start, i));
      start = i + 1;
    }
  }
  parts.push(text.slice(start));
  return parts;
}

/** Undo structured-reference escaping in a column name ('[ '], '#, '@, ''). */
function unescapeColumn(raw: string): string {
  return raw.replace(/'([[\]#@'])/g, "$1");
}

/** Node types that can appear as reference-operator operands. */
function isRefLikeNode(node: Node): boolean {
  switch (node.type) {
    case "reference":
    case "range":
    case "range3d":
    case "spillref":
    case "structuredref":
    case "name":
    case "call":
    case "invoke":
    case "intersect":
    case "union":
      return true;
    case "literal":
    case "unary":
    case "binary":
    case "array":
    case "missing":
    case "error":
      return false;
  }
}

function errorLiteral(text: string): CellValue | undefined {
  const upper = text.toUpperCase();
  // #CYCLE! is calcforge's own cycle value, not an Excel error
  // literal, so it is not accepted in formula text.
  return isErrorCode(upper) && upper !== "#CYCLE!" ? err(upper) : undefined;
}

/** Child nodes of an AST node, for iterative traversals. */
function astChildren(node: Node): readonly Node[] {
  switch (node.type) {
    case "unary":
      return [node.operand];
    case "binary":
    case "intersect":
      return [node.left, node.right];
    case "union":
      return node.parts;
    case "call":
    case "invoke":
      return node.type === "call" ? node.args : [node.callee, ...node.args];
    case "array":
      return node.rows.flat();
    case "literal":
    case "reference":
    case "range":
    case "range3d":
    case "spillref":
    case "name":
    case "structuredref":
    case "missing":
    case "error":
      return [];
  }
}

/** AST depth computed iteratively; left-deep chains cannot overflow. */
function astDepth(root: Node): number {
  let max = 0;
  const stack: { node: Node; depth: number }[] = [{ node: root, depth: 1 }];
  while (stack.length > 0) {
    const item = stack.pop();
    if (!item) break;
    if (item.depth > max) max = item.depth;
    if (max > MAX_AST_DEPTH) return max;
    for (const child of astChildren(item.node)) {
      stack.push({ node: child, depth: item.depth + 1 });
    }
  }
  return max;
}

/**
 * Parse a formula body (without the leading "="). Error positions are
 * UTF-16 code-unit offsets into the formula string. Syntactic
 * nesting past 256 levels and AST depth past 1024 fail with
 * {@link FormulaParseError} rather than overflowing the host stack.
 *
 * @example
 * ```ts
 * const ast = parseFormula("SUM(A1:A3)+1");
 * ```
 */
export function parseFormula(src: string, options: ParseOptions = {}): Node {
  const node = new Parser(src, options).parse();
  if (astDepth(node) > MAX_AST_DEPTH) {
    throw new FormulaParseError("formula nested too deeply", 0);
  }
  return node;
}
