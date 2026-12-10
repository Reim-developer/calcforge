/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Formula lexer. Pull-based: the parser requests tokens one at a
 * time and no token array is materialized. Character classification
 * uses a Uint8Array table indexed by char code for ASCII; non-ASCII
 * characters take a Unicode property-escape slow path so
 * identifiers may contain Unicode letters (sheet names, defined
 * names). Token text is produced with slice, never char-by-char
 * concatenation. Error positions are UTF-16 code-unit offsets into
 * the formula string.
 */
import { sharedInterner } from "@/parser/interner";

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
export const T_NUMBER = 0;
export const T_STRING = 1;
export const T_IDENT = 2;
export const T_SHEETREF = 3;
export const T_OP = 4;
export const T_LPAREN = 5;
export const T_RPAREN = 6;
export const T_COMMA = 7;
export const T_COLON = 8;
export const T_LBRACE = 9;
export const T_RBRACE = 10;
export const T_SEMICOLON = 11;
export const T_PERCENT = 12;
export const T_EOF = 13;
/** Union operator as written by LibreOffice XLSX export. */
export const T_TILDE = 14;

export type TokenKind =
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

export interface Token {
  kind: TokenKind;
  text: string;
  pos: number;
  sheetId: number;
  /** Second sheet id for a quoted 3D span ('Sheet1:Sheet3'!), else -1. */
  sheetToId: number;
  /** True when whitespace preceded the token (intersection operator). */
  wsBefore: boolean;
}

export class Lexer {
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
