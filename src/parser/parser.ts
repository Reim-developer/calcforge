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
} from "./address.js";
import type { BinaryOp, Node } from "./ast.js";
import { bool, err, num, str, type CellValue } from "../engine/types.js";

export class FormulaParseError extends Error {
  readonly position: number;
  constructor(message: string, position: number) {
    super(`${message} at position ${position}`);
    this.position = position;
  }
}

interface Token {
  readonly kind:
    | "number"
    | "string"
    | "ident"
    | "ref"
    | "sheetRef"
    | "op"
    | "lparen"
    | "rparen"
    | "comma"
    | "colon"
    | "lbrace"
    | "rbrace"
    | "semicolon"
    | "percent"
    | "eof";
  readonly text: string;
  readonly pos: number;
  readonly sheet?: string;
  readonly sheetQuoted?: boolean;
}

const REF_START = /[A-Za-z_$]/;

function lex(src: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const push = (kind: Token["kind"], text: string, pos: number, extra?: Partial<Token>): void => {
    tokens.push({ kind, text, pos, ...extra });
  };
  while (i < src.length) {
    const ch = src[i] ?? "";
    if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
      i += 1;
      continue;
    }
    const start = i;
    if (ch === '"') {
      i += 1;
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
      push("string", s, start);
      continue;
    }
    if (ch === "'") {
      // Quoted sheet name: 'My Sheet'!A1
      i += 1;
      let s = "";
      while (i < src.length) {
        if (src[i] === "'") {
          if (src[i + 1] === "'") {
            s += "'";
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
      if (src[i] === "!") {
        i += 1;
        push("sheetRef", "", start, { sheet: s, sheetQuoted: true });
      } else {
        throw new FormulaParseError("expected ! after quoted sheet name", start);
      }
      continue;
    }
    if (/[0-9]/.test(ch) || (ch === "." && /[0-9]/.test(src[i + 1] ?? ""))) {
      let s = "";
      let seenDot = false;
      while (i < src.length && /[0-9.]/.test(src[i] ?? "")) {
        if (src[i] === ".") {
          if (seenDot) break;
          seenDot = true;
        }
        s += src[i] ?? "";
        i += 1;
      }
      if (src[i] === "e" || src[i] === "E") {
        let j = i + 1;
        if (src[j] === "+" || src[j] === "-") j += 1;
        if (/[0-9]/.test(src[j] ?? "")) {
          s += src[i] ?? "";
          i += 1;
          if (src[i] === "+" || src[i] === "-") {
            s += src[i] ?? "";
            i += 1;
          }
          while (i < src.length && /[0-9]/.test(src[i] ?? "")) {
            s += src[i] ?? "";
            i += 1;
          }
        }
      }
      push("number", s, start);
      continue;
    }
    if (ch === "#") {
      // Error literal such as #DIV/0! or #N/A
      let s = "#";
      i += 1;
      while (i < src.length && /[A-Za-z0-9/.!?]/.test(src[i] ?? "")) {
        s += src[i] ?? "";
        i += 1;
      }
      push("ident", s, start);
      continue;
    }
    if (REF_START.test(ch)) {
      let s = "";
      while (i < src.length && /[A-Za-z0-9_.$]/.test(src[i] ?? "")) {
        s += src[i] ?? "";
        i += 1;
      }
      // R1C1 relative references contain bracketed offsets: R[-1]C[2].
      while (src[i] === "[") {
        const close = src.indexOf("]", i);
        if (close < 0) break;
        s += src.slice(i, close + 1);
        i = close + 1;
        while (i < src.length && /[A-Za-z0-9_.$]/.test(src[i] ?? "")) {
          s += src[i] ?? "";
          i += 1;
        }
      }
      if (src[i] === "!") {
        // Unquoted sheet name; may include trailing digits handled above.
        i += 1;
        push("sheetRef", "", start, { sheet: s });
        continue;
      }
      // Whole-column / whole-row references: A:A, 1:1 handled in parser
      // via ident/number + colon. Function names may contain dots.
      push("ident", s, start);
      continue;
    }
    switch (ch) {
      case "(":
        push("lparen", ch, start);
        i += 1;
        break;
      case ")":
        push("rparen", ch, start);
        i += 1;
        break;
      case ",":
        push("comma", ch, start);
        i += 1;
        break;
      case ";":
        push("semicolon", ch, start);
        i += 1;
        break;
      case ":":
        push("colon", ch, start);
        i += 1;
        break;
      case "{":
        push("lbrace", ch, start);
        i += 1;
        break;
      case "}":
        push("rbrace", ch, start);
        i += 1;
        break;
      case "%":
        push("percent", ch, start);
        i += 1;
        break;
      case "<":
        if (src[i + 1] === "=") {
          push("op", "<=", start);
          i += 2;
        } else if (src[i + 1] === ">") {
          push("op", "<>", start);
          i += 2;
        } else {
          push("op", "<", start);
          i += 1;
        }
        break;
      case ">":
        if (src[i + 1] === "=") {
          push("op", ">=", start);
          i += 2;
        } else {
          push("op", ">", start);
          i += 1;
        }
        break;
      case "+":
      case "-":
      case "*":
      case "/":
      case "^":
      case "&":
      case "=":
        push("op", ch, start);
        i += 1;
        break;
      default:
        throw new FormulaParseError(`unexpected character ${JSON.stringify(ch)}`, start);
    }
  }
  push("eof", "", src.length);
  return tokens;
}

export interface ParseOptions {
  /** Origin cell for R1C1 relative references. */
  readonly origin?: CellCoord;
}

class Parser {
  private readonly tokens: Token[];
  private pos = 0;
  private readonly origin: CellCoord;

  constructor(src: string, options: ParseOptions) {
    this.tokens = lex(src);
    this.origin = options.origin ?? { row: row(1), col: col(1) };
  }

  private peek(): Token {
    return this.tokens[this.pos] ?? { kind: "eof", text: "", pos: 0 };
  }

  private next(): Token {
    const t = this.peek();
    this.pos += 1;
    return t;
  }

  private expect(kind: Token["kind"]): Token {
    const t = this.next();
    if (t.kind !== kind) {
      throw new FormulaParseError(
        `expected ${kind}, got ${t.kind} ${JSON.stringify(t.text)}`,
        t.pos,
      );
    }
    return t;
  }

  parse(): Node {
    const node = this.parseComparison();
    const t = this.peek();
    if (t.kind !== "eof") {
      throw new FormulaParseError(`unexpected trailing input ${JSON.stringify(t.text)}`, t.pos);
    }
    return node;
  }

  private parseComparison(): Node {
    let left = this.parseConcat();
    for (;;) {
      const t = this.peek();
      if (t.kind === "op" && ["=", "<>", "<", "<=", ">", ">="].includes(t.text)) {
        this.next();
        const right = this.parseConcat();
        left = { type: "binary", op: t.text as BinaryOp, left, right };
      } else return left;
    }
  }

  private parseConcat(): Node {
    let left = this.parseAddSub();
    for (;;) {
      const t = this.peek();
      if (t.kind === "op" && t.text === "&") {
        this.next();
        const right = this.parseAddSub();
        left = { type: "binary", op: "&", left, right };
      } else return left;
    }
  }

  private parseAddSub(): Node {
    let left = this.parseMulDiv();
    for (;;) {
      const t = this.peek();
      if (t.kind === "op" && (t.text === "+" || t.text === "-")) {
        this.next();
        const right = this.parseMulDiv();
        left = { type: "binary", op: t.text as BinaryOp, left, right };
      } else return left;
    }
  }

  private parseMulDiv(): Node {
    let left = this.parsePower();
    for (;;) {
      const t = this.peek();
      if (t.kind === "op" && (t.text === "*" || t.text === "/")) {
        this.next();
        const right = this.parsePower();
        left = { type: "binary", op: t.text as BinaryOp, left, right };
      } else return left;
    }
  }

  private parsePower(): Node {
    // Excel ^ is left-associative and unary minus binds tighter.
    let left = this.parseUnary();
    for (;;) {
      const t = this.peek();
      if (t.kind === "op" && t.text === "^") {
        this.next();
        const right = this.parseUnary();
        left = { type: "binary", op: "^", left, right };
      } else return left;
    }
  }

  private parseUnary(): Node {
    const t = this.peek();
    if (t.kind === "op" && t.text === "-") {
      this.next();
      return { type: "unary", op: "-", operand: this.parseUnary() };
    }
    if (t.kind === "op" && t.text === "+") {
      this.next();
      return { type: "unary", op: "+", operand: this.parseUnary() };
    }
    return this.parsePostfix();
  }

  private parsePostfix(): Node {
    let node = this.parsePrimary();
    for (;;) {
      const t = this.peek();
      if (t.kind === "percent") {
        this.next();
        node = { type: "unary", op: "%", operand: node };
      } else return node;
    }
  }

  private parsePrimary(): Node {
    const t = this.next();
    switch (t.kind) {
      case "number":
        return this.maybeRange({ type: "literal", value: num(Number(t.text)) }, undefined, t);
      case "string":
        return { type: "literal", value: str(t.text) };
      case "lparen": {
        const inner = this.parseComparison();
        this.expect("rparen");
        return inner;
      }
      case "lbrace":
        return this.parseArrayConstant();
      case "sheetRef":
        return this.parseReferenceRest(t.sheet);
      case "ident":
        return this.parseIdent(t);
      case "op":
      case "rparen":
      case "comma":
      case "colon":
      case "rbrace":
      case "semicolon":
      case "percent":
      case "ref":
      case "eof":
        throw new FormulaParseError(`unexpected token ${JSON.stringify(t.text)}`, t.pos);
    }
  }

  private parseArrayConstant(): Node {
    const rows: Node[][] = [];
    let current: Node[] = [];
    for (;;) {
      const t = this.peek();
      if (t.kind === "rbrace") {
        this.next();
        rows.push(current);
        break;
      }
      if (t.kind === "semicolon") {
        this.next();
        rows.push(current);
        current = [];
        continue;
      }
      if (t.kind === "comma") {
        this.next();
        continue;
      }
      current.push(this.parseArrayElement());
    }
    return { type: "array", rows };
  }

  private parseArrayElement(): Node {
    const t = this.peek();
    if (t.kind === "op" && t.text === "-") {
      this.next();
      const el = this.parseArrayElement();
      return { type: "unary", op: "-", operand: el };
    }
    const tok = this.next();
    if (tok.kind === "number") return { type: "literal", value: num(Number(tok.text)) };
    if (tok.kind === "string") return { type: "literal", value: str(tok.text) };
    if (tok.kind === "ident") {
      const up = tok.text.toUpperCase();
      if (up === "TRUE") return { type: "literal", value: bool(true) };
      if (up === "FALSE") return { type: "literal", value: bool(false) };
      const e = errorLiteral(tok.text);
      if (e) return { type: "literal", value: e };
    }
    throw new FormulaParseError("invalid array constant element", tok.pos);
  }

  private parseIdent(t: Token): Node {
    const text = t.text;
    const up = text.toUpperCase();
    // Function call?
    if (this.peek().kind === "lparen") {
      this.next();
      const args: Node[] = [];
      if (this.peek().kind !== "rparen") {
        for (;;) {
          if (this.peek().kind === "comma" || this.peek().kind === "rparen") {
            args.push({ type: "missing" });
          } else {
            args.push(this.parseComparison());
          }
          if (this.peek().kind === "comma") {
            this.next();
            continue;
          }
          break;
        }
      }
      this.expect("rparen");
      return {
        type: "call",
        name: up.replace(/^_XLFN\._XLWS\./, "").replace(/^_XLFN\./, ""),
        args,
      };
    }
    if (up === "TRUE") return { type: "literal", value: bool(true) };
    if (up === "FALSE") return { type: "literal", value: bool(false) };
    const e = errorLiteral(text);
    if (e) return { type: "literal", value: e };
    // Reference forms.
    const ref = this.tryReference(text, undefined);
    if (ref) return ref;
    // Whole column reference start: A:A
    if (/^\$?[A-Za-z]{1,3}$/.test(text) && this.peek().kind === "colon") {
      return this.parseWholeColumn(text, undefined);
    }
    return { type: "name", name: text };
  }

  private parseReferenceRest(sheet: string | undefined): Node {
    const t = this.next();
    if (t.kind === "number") {
      // Whole-row reference after sheet: Sheet1!1:1
      return this.maybeRange({ type: "literal", value: num(Number(t.text)) }, sheet, t);
    }
    if (t.kind !== "ident") {
      throw new FormulaParseError("expected reference after sheet name", t.pos);
    }
    const ref = this.tryReference(t.text, sheet);
    if (ref) return ref;
    if (/^\$?[A-Za-z]{1,3}$/.test(t.text) && this.peek().kind === "colon") {
      return this.parseWholeColumn(t.text, sheet);
    }
    // Sheet-scoped name.
    return { type: "name", name: sheet ? `${sheet}!${t.text}` : t.text };
  }

  private tryReference(text: string, sheet: string | undefined): Node | undefined {
    let coord: CellCoord | undefined;
    const a1 = parseA1(text);
    if (a1) coord = a1.coord;
    else if (isR1C1(text)) coord = parseR1C1(text, this.origin);
    if (!coord) return undefined;
    if (this.peek().kind === "colon") {
      this.next();
      const end = this.parseRangeEnd(sheet);
      const range = normalizeRange({
        sheet: end.sheet ?? sheet,
        startRow: coord.row,
        startCol: coord.col,
        endRow: end.coord.row,
        endCol: end.coord.col,
      });
      return { type: "range", range };
    }
    return { type: "reference", sheet, coord };
  }

  private parseRangeEnd(sheet: string | undefined): {
    coord: CellCoord;
    sheet: string | undefined;
  } {
    let endSheet = sheet;
    let t = this.next();
    if (t.kind === "sheetRef") {
      endSheet = t.sheet;
      t = this.next();
    }
    if (t.kind === "number") {
      // Row-only end (for 1:1 style ranges the start is also a number).
      const r = Number(t.text);
      return { coord: { row: row(r), col: col(MAX_COL) }, sheet: endSheet };
    }
    if (t.kind !== "ident") throw new FormulaParseError("expected range end", t.pos);
    const a1 = parseA1(t.text);
    if (a1) return { coord: a1.coord, sheet: endSheet };
    if (isR1C1(t.text)) {
      const c = parseR1C1(t.text, this.origin);
      if (c) return { coord: c, sheet: endSheet };
    }
    if (/^\$?[A-Za-z]{1,3}$/.test(t.text)) {
      const c = lettersToCol(t.text.replace("$", ""));
      return { coord: { row: row(MAX_ROW), col: col(c) }, sheet: endSheet };
    }
    throw new FormulaParseError(`invalid range end ${JSON.stringify(t.text)}`, t.pos);
  }

  private parseWholeColumn(text: string, sheet: string | undefined): Node {
    const startCol = lettersToCol(text.replace("$", ""));
    this.expect("colon");
    const end = this.parseRangeEnd(sheet);
    const range: RangeCoord = normalizeRange({
      sheet: end.sheet ?? sheet,
      startRow: row(1),
      startCol: col(startCol),
      endRow: row(MAX_ROW),
      endCol: end.coord.col,
    });
    return { type: "range", range };
  }

  private maybeRange(node: Node, sheet: string | undefined, t: Token): Node {
    if (this.peek().kind === "colon") {
      // Whole-row range 1:1
      this.next();
      const startRowNum = Number(t.text);
      const end = this.parseRangeEnd(sheet);
      const range = normalizeRange({
        sheet: end.sheet ?? sheet,
        startRow: row(startRowNum),
        startCol: col(1),
        endRow: end.coord.row,
        endCol: col(MAX_COL),
      });
      return { type: "range", range };
    }
    return node;
  }
}

function errorLiteral(text: string): CellValue | undefined {
  switch (text.toUpperCase()) {
    case "#DIV/0!":
      return err("#DIV/0!");
    case "#VALUE!":
      return err("#VALUE!");
    case "#REF!":
      return err("#REF!");
    case "#NAME?":
      return err("#NAME?");
    case "#NUM!":
      return err("#NUM!");
    case "#N/A":
      return err("#N/A");
    case "#NULL!":
      return err("#NULL!");
    default:
      return undefined;
  }
}

/**
 * Parse a formula body (without the leading "=").
 *
 * @example
 * ```ts
 * const ast = parseFormula("SUM(A1:A3)+1");
 * ```
 */
export function parseFormula(src: string, options: ParseOptions = {}): Node {
  return new Parser(src, options).parse();
}
