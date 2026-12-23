/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel wildcard matching (* and ?, ~ escapes), case-insensitive.
 *
 * This is deliberately not translated to a RegExp: a pattern such as
 * "*a*a*a*...*b" against a long run of "a" makes the equivalent
 * ".*a.*a.*a...b" backtrack combinatorially, and both the pattern and
 * the text are attacker-controlled in an untrusted workbook. The
 * matchers below are polynomial by construction: anchored matching
 * is a bitset DP over pattern positions (one BigInt step per text
 * character), and substring search places fixed-length segments
 * between stars using bitap occurrence lists.
 *
 * Semantics preserved from the previous RegExp translation: "." and
 * ".*" do not match line terminators (\n, \r, U+2028, U+2029), a
 * literal terminator in the pattern still matches itself, and
 * matching operates on UTF-16 code units.
 */

type Token =
  | { readonly kind: "star" }
  | { readonly kind: "any" }
  | { readonly kind: "lit"; readonly ch: string };

/**
 * How "~" escapes work. Criteria escape only * ? ~ (a "~" before any
 * other character is a literal "~"); SEARCH escapes any next
 * character.
 */
export type WildcardEscapeMode = "criteria" | "search";

function tokenize(pattern: string, mode: WildcardEscapeMode): Token[] {
  const tokens: Token[] = [];
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i] ?? "";
    if (ch === "~" && i + 1 < pattern.length) {
      const next = pattern[i + 1] ?? "";
      if (mode === "search" || "*?~".includes(next)) {
        tokens.push({ kind: "lit", ch: next });
        i += 1;
        continue;
      }
    }
    if (ch === "*") {
      // Consecutive stars are one star; collapsing them also keeps
      // the DP epsilon closure a single step.
      if (tokens[tokens.length - 1]?.kind !== "star") tokens.push({ kind: "star" });
    } else if (ch === "?") {
      tokens.push({ kind: "any" });
    } else {
      tokens.push({ kind: "lit", ch });
    }
  }
  return tokens;
}

function isLineTerminator(ch: string): boolean {
  return ch === "\n" || ch === "\r" || ch === "\u2028" || ch === "\u2029";
}

/**
 * Masks keyed by folded character. A literal is registered under its
 * lowercase and (single-character) uppercase forms, and a text
 * character looks up both of its forms, which reproduces the
 * case-insensitive comparisons that matter here (ASCII, the Kelvin
 * sign folding to k, long s folding to S, and similar).
 */
function litMasks(tokens: readonly Token[], bitOf: (index: number) => bigint): Map<string, bigint> {
  const masks = new Map<string, bigint>();
  tokens.forEach((tok, i) => {
    if (tok.kind !== "lit") return;
    const bit = bitOf(i);
    for (const key of [tok.ch.toLowerCase(), tok.ch.toUpperCase()]) {
      if (key.length === 1) masks.set(key, (masks.get(key) ?? 0n) | bit);
    }
  });
  return masks;
}

function maskForChar(masks: Map<string, bigint>, ch: string): bigint {
  let mask = 0n;
  const lower = ch.toLowerCase();
  if (lower.length === 1) mask |= masks.get(lower) ?? 0n;
  const upper = ch.toUpperCase();
  if (upper.length === 1) mask |= masks.get(upper) ?? 0n;
  return mask;
}

/** Anchored wildcard match: the whole text must match the pattern. */
export function wildcardMatch(
  pattern: string,
  text: string,
  mode: WildcardEscapeMode = "criteria",
): boolean {
  const tokens = tokenize(pattern, mode);
  const m = tokens.length;
  if (m === 0) return text.length === 0;
  // Bit j of the state means "the first j tokens have matched".
  let anyMask = 0n;
  let starMask = 0n;
  tokens.forEach((tok, i) => {
    if (tok.kind === "any") anyMask |= 1n << BigInt(i + 1);
    if (tok.kind === "star") starMask |= 1n << BigInt(i + 1);
  });
  const masks = litMasks(tokens, (i) => 1n << BigInt(i + 1));
  let state = 1n;
  state |= (state << 1n) & starMask;
  // Indexed loop: matching is per UTF-16 code unit, while for-of
  // over a string iterates code points.
  // eslint-disable-next-line @typescript-eslint/prefer-for-of
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i] ?? "";
    const terminator = isLineTerminator(ch);
    const matchMask = maskForChar(masks, ch) | (terminator ? 0n : anyMask);
    let next = (state << 1n) & matchMask;
    // A star consumes any character except a line terminator.
    if (!terminator) next |= state & starMask;
    next |= (next << 1n) & starMask;
    state = next;
    if (state === 0n) return false;
  }
  return (state & (1n << BigInt(m))) !== 0n;
}

/** All start positions >= from where a fixed-length segment occurs. */
function segmentOccurrences(segment: readonly Token[], text: string, from: number): number[] {
  const len = segment.length;
  const occurrences: number[] = [];
  if (len === 0 || from + len > text.length) return occurrences;
  let anyMask = 0n;
  segment.forEach((tok, i) => {
    if (tok.kind === "any") anyMask |= 1n << BigInt(i);
  });
  const masks = litMasks(segment, (i) => 1n << BigInt(i));
  const doneBit = 1n << BigInt(len - 1);
  let state = 0n;
  for (let i = from; i < text.length; i += 1) {
    const ch = text[i] ?? "";
    const matchMask = maskForChar(masks, ch) | (isLineTerminator(ch) ? 0n : anyMask);
    state = ((state << 1n) | 1n) & matchMask;
    if ((state & doneBit) !== 0n) occurrences.push(i - len + 1);
  }
  return occurrences;
}

function lowerBound(sorted: readonly number[], value: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((sorted[mid] ?? 0) < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * Leftmost index >= from at which the pattern matches a substring of
 * text, or -1. Segments between stars have fixed length, so their
 * occurrence lists are computed once (bitap) and then chained from
 * right to left: an occurrence is feasible when the next segment has
 * a feasible occurrence after it with no line terminator in the star
 * gap. The leftmost feasible first segment, extended left over a
 * leading star up to the previous line terminator, is the answer.
 */
export function wildcardSearch(
  pattern: string,
  text: string,
  from: number,
  mode: WildcardEscapeMode = "search",
): number {
  const tokens = tokenize(pattern, mode);
  const leadingStar = tokens[0]?.kind === "star";
  const segments: Token[][] = [];
  let current: Token[] = [];
  for (const tok of tokens) {
    if (tok.kind === "star") {
      if (current.length > 0) segments.push(current);
      current = [];
    } else {
      current.push(tok);
    }
  }
  if (current.length > 0) segments.push(current);
  // An empty pattern, or stars only, matches empty at the start.
  if (segments.length === 0) return from <= text.length ? from : -1;

  const terminators: number[] = [];
  for (let i = 0; i < text.length; i += 1) {
    if (isLineTerminator(text[i] ?? "")) terminators.push(i);
  }
  const occurrenceCache = new Map<string, number[]>();
  const occurrencesOf = (segment: readonly Token[]): number[] => {
    const key = segment
      .map((t) => (t.kind === "any" ? "?" : `=${t.kind === "lit" ? t.ch : ""}`))
      .join("");
    let occ = occurrenceCache.get(key);
    if (occ === undefined) {
      occ = segmentOccurrences(segment, text, from);
      occurrenceCache.set(key, occ);
    }
    return occ;
  };

  let feasible: number[] | undefined;
  for (let s = segments.length - 1; s >= 0; s -= 1) {
    const segment = segments[s] ?? [];
    const occ = occurrencesOf(segment);
    if (feasible === undefined) {
      feasible = occ;
    } else {
      const next = feasible;
      feasible = occ.filter((pos) => {
        const gapStart = pos + segment.length;
        const idx = lowerBound(next, gapStart);
        const q = next[idx];
        if (q === undefined) return false;
        // The star gap [gapStart, q) must contain no line terminator;
        // q may itself be the terminator position when the next
        // segment starts by matching that terminator literally.
        const tIdx = lowerBound(terminators, gapStart);
        const firstTerminator = terminators[tIdx];
        return firstTerminator === undefined || q <= firstTerminator;
      });
    }
    if (feasible.length === 0) return -1;
  }
  const first = feasible?.[0];
  if (first === undefined) return -1;
  if (!leadingStar) return first;
  const tIdx = lowerBound(terminators, first);
  const lastTerminator = tIdx > 0 ? (terminators[tIdx - 1] ?? -1) : -1;
  return Math.max(from, lastTerminator + 1);
}
