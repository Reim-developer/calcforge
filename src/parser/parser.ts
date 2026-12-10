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
 * The lexer is pull-based: the parser requests tokens one at a time and
 * no token array is materialized. Character classification uses a
 * Uint8Array table indexed by char code for ASCII; non-ASCII characters
 * take a Unicode property-escape slow path so identifiers may contain
 * Unicode letters (sheet names, defined names). Token text is produced
 * with slice, never char-by-char concatenation. Error positions are
 * UTF-16 code-unit offsets into the formula string.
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
import { sharedInterner } from "@/parser/interner";
import { bool, err, isErrorCode, num, str, type CellValue } from "@/engine/types";

export class FormulaParseError extends Error {
  readonly position: number;
  constructor(message: string, position: number) {
    super(`${message} at position ${position}`);
    this.position = position;
  }
}

// Character classes (bit flags).
const C_DIGIT = 1;
const C_IDENT_START = 2;
const C_IDENT_PART = 4;
const C_WS = 8;

const CHAR_CLASS = new Uint8Array(128);
for (let c = 48; c <= 57; c += 1) CHAR_CLASS[c] = C_DIGIT | C_IDENT_PART;
for (let c = 65; c <= 90; c += 1) CHAR_CLASS[c] = C_IDENT_START | C_IDENT_PART;
for (let c = 97; c <= 122; c += 1) CHAR_CLASS[c] = C_IDENT_START | C_IDENT_PART;
CHAR_CLASS[95] = C_IDENT_START | C_IDENT_PART; // _
CHAR_CLASS[36] = C_IDENT_START | C_IDENT_PART; // $
CHAR_CLASS[92] = C_IDENT_START | C_IDENT_PART; // backslash (defined names)
CHAR_CLASS[46] = C_IDENT_PART; // .
for (const c of [9, 10, 13, 32]) CHAR_CLASS[c] = C_WS;

const UNICODE_IDENT_START = /\p{L}/u;
const UNICODE_IDENT_PART = /[\p{L}\p{Mn}\p{Mc}\p{Nd}\p{Pc}]/u;

function isIdentStart(code: number, ch: string): boolean {
  if (code < 128) return ((CHAR_CLASS[code] ?? 0) & C_IDENT_START) !== 0;
  return UNICODE_IDENT_START.test(ch);
}

function isIdentPart(code: number, ch: string): boolean {
  if (code < 128) return ((CHAR_CLASS[code] ?? 0) & C_IDENT_PART) !== 0;
  return UNICODE_IDENT_PART.test(ch);
}

// Token kinds as small integers for cheap dispatch.
const T_NUMBER = 0;
const T_STRING = 1;
const T_IDENT = 2;
const T_SHEETREF = 3;
const T_OP = 4;
const T_LPAREN = 5;
const T_RPAREN = 6;
const T_COMMA = 7;
const T_COLON = 8;
const T_LBRACE = 9;
const T_RBRACE = 10;
const T_SEMICOLON = 11;
const T_PERCENT = 12;
const T_EOF = 13;
/** Union operator as written by LibreOffice XLSX export. */
const T_TILDE = 14;

type TokenKind =
  | typeof T_NUMBER
  | typeof T_STRING
  | typeof T_IDENT
  | typeof T_SHEETREF
  | typeof T_OP
  | typeof T_LPAREN
  | typeof T_RPAREN
  | typeof T_COMMA
  | typeof T_COLON
  | typeof T_LBRACE
  | typeof T_RBRACE
  | typeof T_SEMICOLON
  | typeof T_PERCENT
  | typeof T_EOF
  | typeof T_TILDE;

interface Token {
  kind: TokenKind;
  text: string;
  pos: number;
  sheetId: number;
  /** Second sheet id for a quoted 3D span ('Sheet1:Sheet3'!), else -1. */
  sheetToId: number;
  /** True when whitespace preceded the token (intersection operator). */
  wsBefore: boolean;
}

class Lexer {
  private i = 0;
  readonly token: Token = {
    kind: T_EOF,
    text: "",
    pos: 0,
    sheetId: -1,
    sheetToId: -1,
    wsBefore: false,
  };
  private pendingWs = false;

  constructor(private readonly src: string) {}

  private set(kind: TokenKind, text: string, pos: number, sheetId = -1, sheetToId = -1): void {
    this.token.kind = kind;
    this.token.text = text;
    this.token.pos = pos;
    this.token.sheetId = sheetId;
    this.token.sheetToId = sheetToId;
    this.token.wsBefore = this.pendingWs;
  }

  /** Capture lexer state so the parser can look ahead and rewind. */
  snapshot(): { i: number; token: Token } {
    return { i: this.i, token: { ...this.token } };
  }

  restore(snap: { i: number; token: Token }): void {
    this.i = snap.i;
    Object.assign(this.token, snap.token);
  }

  next(): void {
    const src = this.src;
    const len = src.length;
    let i = this.i;
    this.pendingWs = false;
    while (i < len) {
      const code = src.charCodeAt(i);
      if (code < 128 && ((CHAR_CLASS[code] ?? 0) & C_WS) !== 0) {
        i += 1;
        this.pendingWs = true;
      } else break;
    }
    if (i >= len) {
      this.i = i;
      this.set(T_EOF, "", len);
      return;
    }
    const start = i;
    const ch = src[i] ?? "";
    const code = src.charCodeAt(i);

    if (ch === '"') {
      this.lexString(i);
      return;
    }
    if (ch === "'") {
      this.lexQuotedSheet(i);
      return;
    }
    if (ch === "[") {
      // Unqualified structured reference: [@Column], [[#Data],[Col]].
      this.lexBracketSpec(i);
      return;
    }
    if (((CHAR_CLASS[code] ?? 0) & C_DIGIT) !== 0 || (ch === "." && this.isDigitAt(i + 1))) {
      this.lexNumber(i);
      return;
    }
    if (ch === "#") {
      i += 1;
      while (i < len) {
        const c = src.charCodeAt(i);
        const isErrChar =
          (c >= 65 && c <= 90) ||
          (c >= 97 && c <= 122) ||
          (c >= 48 && c <= 57) ||
          c === 47 ||
          c === 46 ||
          c === 33 ||
          c === 63;
        if (!isErrChar) break;
        i += 1;
      }
      this.i = i;
      this.set(T_IDENT, src.slice(start, i), start);
      return;
    }
    if (isIdentStart(code, ch)) {
      this.lexIdent(i);
      return;
    }
    switch (ch) {
      case "(":
        this.i = i + 1;
        this.set(T_LPAREN, ch, start);
        return;
      case ")":
        this.i = i + 1;
        this.set(T_RPAREN, ch, start);
        return;
      case ",":
        this.i = i + 1;
        this.set(T_COMMA, ch, start);
        return;
      case ";":
        this.i = i + 1;
        this.set(T_SEMICOLON, ch, start);
        return;
      case ":":
        this.i = i + 1;
        this.set(T_COLON, ch, start);
        return;
      case "{":
        this.i = i + 1;
        this.set(T_LBRACE, ch, start);
        return;
      case "}":
        this.i = i + 1;
        this.set(T_RBRACE, ch, start);
        return;
      case "%":
        this.i = i + 1;
        this.set(T_PERCENT, ch, start);
        return;
      case "~":
        this.i = i + 1;
        this.set(T_TILDE, ch, start);
        return;
      case "<":
        if (src[i + 1] === "=") {
          this.i = i + 2;
          this.set(T_OP, "<=", start);
        } else if (src[i + 1] === ">") {
          this.i = i + 2;
          this.set(T_OP, "<>", start);
        } else {
          this.i = i + 1;
          this.set(T_OP, "<", start);
        }
        return;
      case ">":
        if (src[i + 1] === "=") {
          this.i = i + 2;
          this.set(T_OP, ">=", start);
        } else {
          this.i = i + 1;
          this.set(T_OP, ">", start);
        }
        return;
      case "+":
      case "-":
      case "*":
      case "/":
      case "^":
      case "&":
      case "=":
        this.i = i + 1;
        this.set(T_OP, ch, start);
        return;
      default:
        throw new FormulaParseError(`unexpected character ${JSON.stringify(ch)}`, start);
    }
  }

  private isDigitAt(i: number): boolean {
    if (i >= this.src.length) return false;
    const code = this.src.charCodeAt(i);
    return code >= 48 && code <= 57;
  }

  private lexString(start: number): void {
    const src = this.src;
    // Fast path: no doubled-quote escape.
    const close = src.indexOf('"', start + 1);
    if (close >= 0 && src[close + 1] !== '"') {
      this.i = close + 1;
      this.set(T_STRING, src.slice(start + 1, close), start);
      return;
    }
    let i = start + 1;
    let s = "";
    while (i < src.length) {
      if (src[i] === '"') {
        if (src[i + 1] === '"') {
          s += '"';
          i += 2;
        } else {
          i += 1;
          break;
        }
      } else {
        s += src[i] ?? "";
        i += 1;
      }
    }
    this.i = i;
    this.set(T_STRING, s, start);
  }

  private lexQuotedSheet(start: number): void {
    const src = this.src;
    let i = start + 1;
    let s = "";
    for (;;) {
      const close = src.indexOf("'", i);
      if (close < 0) {
        throw new FormulaParseError("unterminated quoted sheet name", start);
      }
      s += src.slice(i, close);
      if (src[close + 1] === "'") {
        s += "'";
        i = close + 2;
        continue;
      }
      i = close + 1;
      break;
    }
    if (src[i] !== "!") {
      throw new FormulaParseError("expected ! after quoted sheet name", start);
    }
    this.i = i + 1;
    // A quoted 3D span ('Sheet1:Sheet3'!) carries both endpoint names in
    // one quoted string; sheet names cannot contain ':' in Excel.
    const colon = s.indexOf(":");
    if (colon > 0 && colon < s.length - 1) {
      this.set(
        T_SHEETREF,
        "",
        start,
        sharedInterner.internSheet(s.slice(0, colon)),
        sharedInterner.internSheet(s.slice(colon + 1)),
      );
      return;
    }
    this.set(T_SHEETREF, "", start, sharedInterner.internSheet(s));
  }

  private lexNumber(start: number): void {
    const src = this.src;
    let i = start;
    let seenDot = false;
    while (i < src.length) {
      const code = src.charCodeAt(i);
      if (code >= 48 && code <= 57) {
        i += 1;
      } else if (code === 46 && !seenDot) {
        seenDot = true;
        i += 1;
      } else break;
    }
    if (src[i] === "e" || src[i] === "E") {
      let j = i + 1;
      if (src[j] === "+" || src[j] === "-") j += 1;
      if (this.isDigitAt(j)) {
        i = j;
        while (this.isDigitAt(i)) i += 1;
      }
    }
    this.i = i;
    this.set(T_NUMBER, src.slice(start, i), start);
  }

  /** Scan a balanced [...] group starting at i; returns the end index. */
  private scanBrackets(i: number): number {
    const src = this.src;
    let depth = 0;
    while (i < src.length) {
      const ch = src[i] ?? "";
      if (ch === "'") {
        i += 2; // escaped character inside a structured reference
        continue;
      }
      if (ch === "[") depth += 1;
      else if (ch === "]") {
        depth -= 1;
        if (depth === 0) return i + 1;
      }
      i += 1;
    }
    return i;
  }

  private lexBracketSpec(start: number): void {
    const end = this.scanBrackets(start);
    this.i = end;
    this.set(T_IDENT, this.src.slice(start, end), start);
  }

  private lexIdent(start: number): void {
    const src = this.src;
    let i = start;
    // Alternate identifier runs and bracket groups: R1C1 relative
    // references (R[-1]C[2]) and structured references
    // (Table1[[#All],[Amount]]) both interleave the two.
    for (;;) {
      while (i < src.length) {
        const code = src.charCodeAt(i);
        if (isIdentPart(code, src[i] ?? "")) i += 1;
        else break;
      }
      if (src[i] === "[") {
        i = this.scanBrackets(i);
        continue;
      }
      break;
    }
    const text = src.slice(start, i);
    if (src[i] === "!") {
      this.i = i + 1;
      this.set(T_SHEETREF, "", start, sharedInterner.internSheet(text));
      return;
    }
    this.i = i;
    this.set(T_IDENT, text, start);
  }
}

export interface ParseOptions {
  /** Origin cell for R1C1 relative references. */
  readonly origin?: CellCoord;
}

class Parser {
  private readonly lexer: Lexer;
  private readonly origin: CellCoord;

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
      return { type: "unary", op: "-", operand: this.parseUnary() };
    }
    if (this.tok.kind === T_OP && this.tok.text === "+") {
      this.advance();
      return { type: "unary", op: "+", operand: this.parseUnary() };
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
      return { type: "unary", op: "-", operand: this.parseArrayElement() };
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

  private parseIdent(text: string): Node {
    // Function call?
    if (this.kind() === T_LPAREN) {
      this.advance();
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

/**
 * Parse a formula body (without the leading "="). Error positions are
 * UTF-16 code-unit offsets into the formula string.
 *
 * @example
 * ```ts
 * const ast = parseFormula("SUM(A1:A3)+1");
 * ```
 */
export function parseFormula(src: string, options: ParseOptions = {}): Node {
  return new Parser(src, options).parse();
}
