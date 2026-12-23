/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Excel number-format masks: the rendering engine behind TEXT().
 * Date/time codes (month and weekday names, AM/PM, elapsed
 * [h]/[m]/[s]), fraction formats, digit placeholders (0, #, ?),
 * grouping, percent, quoted literals, and
 * positive;negative;zero sections.
 */
import { numberToText } from "@/engine/coercion";
import { serialToHms, serialToYmd } from "@/engine/dates";

const MONTH_NAMES = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];
const WEEKDAY_NAMES = [
  "Sunday",
  "Monday",
  "Tuesday",
  "Wednesday",
  "Thursday",
  "Friday",
  "Saturday",
];

/**
 * Excel number-format support for TEXT(): date/time codes (including
 * month and weekday names, AM/PM, and elapsed [h]/[m]/[s]),
 * fraction formats, digit placeholders (0, #, ?), grouping, percent,
 * quoted literals, and positive;negative;zero sections.
 */
export function formatWithMask(value: number, mask: string): string {
  const sections = splitSections(mask);
  let section = sections[0] ?? "General";
  let v = value;
  if (value < 0 && sections.length > 1) {
    section = sections[1] ?? section;
    v = Math.abs(value);
  } else if (value === 0 && sections.length > 2) {
    section = sections[2] ?? section;
  }
  if (/^general$/i.test(section.trim())) return numberToText(value);
  const sign = value < 0 && sections.length <= 1 ? "-" : "";
  if (isDateTimeSection(section)) return sign + formatDateTime(v, section);
  return sign + formatNumeric(v, section);
}

/** Split a format into sections on ";" outside quoted literals. */
function splitSections(mask: string): string[] {
  const sections: string[] = [];
  let current = "";
  let quoted = false;
  for (const ch of mask) {
    if (ch === '"') quoted = !quoted;
    if (ch === ";" && !quoted) {
      sections.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  sections.push(current);
  return sections;
}

/** Remove quoted literals and bracketed color codes for code detection. */
function stripLiterals(section: string): string {
  return section
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[(red|blue|green|black|white|yellow|magenta|cyan)\]/gi, "");
}

function isDateTimeSection(section: string): boolean {
  const codes = stripLiterals(section).toLowerCase();
  return /y|d|h|s|am\/pm/.test(codes) || /mmmm|mmm|dddd|ddd/.test(codes);
}

function formatDateTime(value: number, section: string): string {
  // Serials below 1 are time-only; Excel renders their date parts
  // against day 0 (1899-12-31).
  const ymd = serialToYmd(value) ?? { year: 1900, month: 1, day: 0 };
  const hms = serialToHms(value);
  const elapsedHours = Math.floor(value * 24);
  const elapsedMinutes = Math.floor(value * 1440);
  const weekday = WEEKDAY_NAMES[(((Math.floor(value) - 1) % 7) + 7) % 7] ?? "";
  const monthName = MONTH_NAMES[ymd.month - 1] ?? "";
  const hasAmPm = /am\/pm/i.test(stripLiterals(section));
  const hour12 = hms.hour % 12 === 0 ? 12 : hms.hour % 12;

  // Tokenize into literal runs and code runs (longest codes first).
  type Tok = { kind: "lit"; text: string } | { kind: "code"; code: string };
  const tokens: Tok[] = [];
  let i = 0;
  while (i < section.length) {
    const ch = section[i] ?? "";
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      tokens.push({ kind: "lit", text: section.slice(i + 1, stop) });
      i = stop + 1;
      continue;
    }
    if (ch === "\\") {
      tokens.push({ kind: "lit", text: section[i + 1] ?? "" });
      i += 2;
      continue;
    }
    const rest = section.slice(i);
    const codeMatch =
      /^(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|am\/pm|\[h\]|\[m\]|\[s\])/i.exec(rest);
    if (codeMatch) {
      tokens.push({ kind: "code", code: (codeMatch[1] ?? "").toLowerCase() });
      i += (codeMatch[1] ?? "").length;
      continue;
    }
    tokens.push({ kind: "lit", text: ch });
    i += 1;
  }
  // m/mm means minutes when adjacent to h or s codes.
  const codeAt = (idx: number): string | undefined => {
    const t = tokens[idx];
    return t?.kind === "code" ? t.code : undefined;
  };
  let out = "";
  tokens.forEach((tok, idx) => {
    if (tok.kind === "lit") {
      out += tok.text;
      return;
    }
    const prev = codeAt(idx - 1) ?? codeAt(idx - 2);
    const next = codeAt(idx + 1) ?? codeAt(idx + 2);
    const isMinute =
      (tok.code === "m" || tok.code === "mm") &&
      (prev === "h" ||
        prev === "hh" ||
        prev === "[h]" ||
        next === "s" ||
        next === "ss" ||
        next === "[s]");
    switch (tok.code) {
      case "yyyy":
        out += String(ymd.year);
        break;
      case "yy":
        out += String(ymd.year % 100).padStart(2, "0");
        break;
      case "mmmm":
        out += monthName;
        break;
      case "mmm":
        out += monthName.slice(0, 3);
        break;
      case "mm":
        out += String(isMinute ? hms.minute : ymd.month).padStart(2, "0");
        break;
      case "m":
        out += String(isMinute ? hms.minute : ymd.month);
        break;
      case "dddd":
        out += weekday;
        break;
      case "ddd":
        out += weekday.slice(0, 3);
        break;
      case "dd":
        out += String(ymd.day).padStart(2, "0");
        break;
      case "d":
        out += String(ymd.day);
        break;
      case "hh":
        out += String(hasAmPm ? hour12 : hms.hour).padStart(2, "0");
        break;
      case "h":
        out += String(hasAmPm ? hour12 : hms.hour);
        break;
      case "ss":
        out += String(hms.second).padStart(2, "0");
        break;
      case "s":
        out += String(hms.second);
        break;
      case "am/pm":
        out += hms.hour < 12 ? "AM" : "PM";
        break;
      case "[h]":
        out += String(elapsedHours);
        break;
      case "[m]":
        out += String(elapsedMinutes);
        break;
      case "[s]":
        out += String(Math.floor(value * 86400));
        break;
      default:
        break;
    }
  });
  return out;
}
function formatNumeric(value: number, section: string): string {
  const codes = stripLiterals(section);
  if (codes.includes("/")) {
    const fraction = formatFraction(value, section);
    if (fraction !== undefined) return fraction;
  }
  const percent = codes.includes("%");
  return formatNumericCore(percent ? value * 100 : value, section, percent);
}

/** Map an index in the literal-stripped section back to the raw section. */
function indexInSection(section: string, strippedIndex: number): number {
  let stripped = 0;
  let i = 0;
  while (i < section.length) {
    const ch = section[i] ?? "";
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      i = end < 0 ? section.length : end + 1;
      continue;
    }
    if (ch === "\\") {
      i += 2;
      continue;
    }
    if (ch === "[") {
      const color = /^\[(red|blue|green|black|white|yellow|magenta|cyan)\]/i.exec(section.slice(i));
      if (color) {
        i += color[0].length;
        continue;
      }
    }
    if (stripped === strippedIndex) return i;
    stripped += 1;
    i += 1;
  }
  return i;
}

function unquote(text: string): string {
  return text
    .replace(/"([^"]*)"/g, "$1")
    .replace(/\\(.)/g, "$1")
    .replace(/\[(red|blue|green|black|white|yellow|magenta|cyan)\]/gi, "");
}

function formatNumericCore(v: number, section: string, percent: boolean): string {
  const codes = stripLiterals(section);
  const coreMatch = /[0#?][0#?,.]*[0#?]|[0#?]/.exec(codes);
  if (!coreMatch) return unquote(section);
  const core = coreMatch[0];
  const coreStart = indexInSection(section, coreMatch.index);
  const coreEnd = indexInSection(section, coreMatch.index + core.length);
  const prefix = unquote(section.slice(0, coreStart));
  const suffix = unquote(section.slice(coreEnd)).replace("%", "");
  const dot = core.indexOf(".");
  const intPattern = dot < 0 ? core : core.slice(0, dot);
  const fracPattern = dot < 0 ? "" : core.slice(dot + 1);
  const thousands = intPattern.includes(",");
  const decimals = fracPattern.length;
  // The pattern length is attacker-controlled and toFixed throws
  // above 100 digits; digits past 100 of a double are rendered as
  // zeros by the fraction loop below (fracRaw runs out).
  const fixed = v.toFixed(Math.min(decimals, 100));
  const [intRaw = "0", fracRaw = ""] = fixed.split(".");
  // Integer part: 0 forces digits, ? pads with spaces, # shows none.
  const intDigits = intPattern.replace(/,/g, "");
  let intPart = intRaw.replace(/^0+(?=\d)/, "");
  if (intPart === "0" && !intDigits.includes("0") && !intDigits.includes("?")) intPart = "";
  const zeroPad = (intDigits.match(/0/g) ?? []).length;
  const spacePad = (intDigits.match(/\?/g) ?? []).length;
  if (intPart.length < zeroPad) intPart = intPart.padStart(zeroPad, "0");
  if (thousands && intPart !== "") {
    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  }
  if (intPart.length < zeroPad + spacePad) intPart = intPart.padStart(zeroPad + spacePad, " ");
  // Fraction part: 0 forces digits, ? pads trailing zeros as spaces,
  // # drops trailing zeros.
  let fracPart = "";
  for (let i = 0; i < decimals; i += 1) {
    const digit = fracRaw[i] ?? "0";
    const ph = fracPattern[i] ?? "#";
    if (digit !== "0" || ph === "0") fracPart += digit;
    else if (ph === "?") fracPart += " ";
    else break;
  }
  const body =
    decimals > 0 && (fracPart !== "" || fracPattern.includes("0"))
      ? `${intPart}.${fracPart}`
      : intPart;
  return `${prefix}${body}${percent ? "%" : ""}${suffix}`;
}

interface FractionPattern {
  readonly intPattern: string | undefined;
  readonly numPattern: string;
  readonly denPattern: string;
}

function isPlaceholder(ch: string): boolean {
  return ch === "0" || ch === "#" || ch === "?";
}

/**
 * Find the fraction pattern in a literal-stripped section, with the
 * same result as the regular expression this replaces:
 *   /([0#?]+)?\s*([0#?]+)\/([0#?]+|[0-9]+)/
 * That expression is cubic on a long placeholder run not followed
 * by a usable "/": the two placeholder groups can split the run in
 * every possible way, retried at every start position. This scanner
 * examines each maximal placeholder run once, so it is linear.
 *
 * Equivalence, by the shape of a leftmost match:
 * - A match is anchored by a placeholder run (the numerator) ending
 *   at a "/" whose denominator is a placeholder run, or a digit run
 *   when it does not start with a placeholder character. Note "0"
 *   is a placeholder, so "01" after the slash captures only "0".
 * - If a second placeholder run precedes the numerator run with
 *   only whitespace between, the first run is the integer pattern
 *   and the second is the numerator (the greedy first group takes
 *   the whole run, then whitespace, then the numerator).
 * - With a single run before the slash, the greedy first group
 *   backtracks by one character: a run of length >= 2 splits into
 *   integer pattern (all but the last character) and a one-character
 *   numerator; a run of length 1 leaves the integer pattern absent.
 *   Unless whitespace immediately precedes the run: then the match
 *   starts in that whitespace, earlier than the run itself, with
 *   the integer pattern absent and the whole run as numerator.
 *   (Whitespace preceded by a placeholder run never reaches this
 *   case, because that earlier run already matched as the integer
 *   pattern, or the shared slash had an unusable denominator.)
 * - A run followed by whitespace and then a non-placeholder, or by
 *   whitespace, a run, and no slash, cannot match from any start
 *   position inside it; scanning resumes at the next run.
 */
function scanFractionPattern(codes: string): FractionPattern | undefined {
  const n = codes.length;
  let i = 0;
  while (i < n) {
    if (!isPlaceholder(codes[i] ?? "")) {
      i += 1;
      continue;
    }
    const runStart = i;
    while (i < n && isPlaceholder(codes[i] ?? "")) i += 1;
    const run = codes.slice(runStart, i);
    // Denominator after a slash at position `slash`, if usable.
    const denominatorAt = (slash: number): string | undefined => {
      const first = codes[slash + 1] ?? "";
      if (isPlaceholder(first)) {
        let end = slash + 1;
        while (end < n && isPlaceholder(codes[end] ?? "")) end += 1;
        return codes.slice(slash + 1, end);
      }
      if (first >= "1" && first <= "9") {
        let end = slash + 1;
        while (end < n && (codes[end] ?? "") >= "0" && (codes[end] ?? "") <= "9") end += 1;
        return codes.slice(slash + 1, end);
      }
      return undefined;
    };
    if (codes[i] === "/") {
      const denPattern = denominatorAt(i);
      if (denPattern !== undefined) {
        const afterWhitespace = runStart > 0 && /\s/.test(codes[runStart - 1] ?? "");
        return run.length >= 2 && !afterWhitespace
          ? { intPattern: run.slice(0, -1), numPattern: run.slice(-1), denPattern }
          : { intPattern: undefined, numPattern: run, denPattern };
      }
      i += 1; // Skip the slash; later runs may still match.
      continue;
    }
    // Whitespace, then a second run, then a slash: integer pattern,
    // numerator, denominator.
    let j = i;
    while (j < n && /\s/.test(codes[j] ?? "")) j += 1;
    if (j > i && j < n && isPlaceholder(codes[j] ?? "")) {
      let end = j;
      while (end < n && isPlaceholder(codes[end] ?? "")) end += 1;
      if (codes[end] === "/") {
        const denPattern = denominatorAt(end);
        if (denPattern !== undefined) {
          return { intPattern: run, numPattern: codes.slice(j, end), denPattern };
        }
        i = end + 1; // Same slash, same unusable denominator.
        continue;
      }
      // No slash after the second run: it may itself be the integer
      // pattern of a following numerator run.
      i = j;
      continue;
    }
    // Otherwise this run cannot start a match; i is already past it.
  }
  return undefined;
}

/**
 * Best rational approximation of frac (>= 0) with denominator at
 * most maxDen, minimizing |frac - num/den| with num the nearest
 * integer to frac * den (halves rounding up, as Math.round does for
 * non-negative values), ties keeping the smallest denominator.
 *
 * Enumerating every denominator up to 10^k - 1 for a k-placeholder
 * denominator is exponential in the pattern length (nine "?" built
 * a 10^9-entry array and killed the process). Instead, candidate
 * denominators come from the continued fraction of the exact binary
 * value of frac: the last convergent within the bound, the boundary
 * semiconvergent (largest intermediate fraction within the bound),
 * its predecessor, and every earlier convergent denominator. The
 * exact-arithmetic optimum is always the convergent or the boundary
 * semiconvergent; the extra candidates keep the smallest-denominator
 * tie rule intact when floating-point error values tie. Each
 * candidate is scored with the same floating-point error expression
 * the enumeration used.
 */
function bestApproximation(frac: number, maxDen: number): { num: number; den: number } {
  if (frac === 0) return { num: 0, den: 1 };
  if (Number.isInteger(frac)) return { num: frac, den: 1 };
  const bound = BigInt(Math.min(maxDen, Number.MAX_SAFE_INTEGER));
  // Exact rational value of the double: mantissa * 2^exponent.
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, frac);
  const bits = view.getBigUint64(0);
  const exponentBits = Number((bits >> 52n) & 0x7ffn);
  const mantissa =
    exponentBits === 0 ? bits & ((1n << 52n) - 1n) : (bits & ((1n << 52n) - 1n)) | (1n << 52n);
  const exponent = exponentBits === 0 ? -1074 : exponentBits - 1075;
  // frac is not an integer, so exponent < 0 here in every case that
  // reaches this point with a fractional part.
  let num = mantissa;
  let den = 1n;
  if (exponent >= 0) {
    num <<= BigInt(exponent);
  } else {
    den <<= BigInt(-exponent);
  }
  // Continued-fraction convergents p/q of num/den, keeping the last
  // one whose denominator fits the bound.
  const candidateDens = new Set<bigint>([1n]);
  let pPrev = 0n;
  let qPrev = 1n;
  let pCurr = 1n;
  let qCurr = 0n;
  let a = num;
  let b = den;
  for (;;) {
    const term = a / b;
    const qNext = qPrev + term * qCurr;
    if (qNext > bound) {
      // Boundary semiconvergent: largest intermediate fraction
      // between the previous convergent and this one within bound.
      if (qCurr > 0n) {
        const t = (bound - qPrev) / qCurr;
        if (t >= 1n) {
          candidateDens.add(qPrev + t * qCurr);
          if (t >= 2n) candidateDens.add(qPrev + (t - 1n) * qCurr);
        }
      }
      break;
    }
    const pNext = pPrev + term * pCurr;
    pPrev = pCurr;
    qPrev = qCurr;
    pCurr = pNext;
    qCurr = qNext;
    candidateDens.add(qCurr);
    const remainder = a - term * b;
    if (remainder === 0n) break;
    a = b;
    b = remainder;
  }
  let bestNum = 0;
  let bestDen = 1;
  let bestErr = Number.POSITIVE_INFINITY;
  const dens = [...candidateDens]
    .filter((d) => d >= 1n && d <= bound)
    .map((d) => Number(d))
    .sort((x, y) => x - y);
  for (const d of dens) {
    const candidateNum = Math.round(frac * d);
    const err = Math.abs(frac - candidateNum / d);
    if (err < bestErr) {
      bestErr = err;
      bestNum = candidateNum;
      bestDen = d;
    }
  }
  return { num: bestNum, den: bestDen };
}

function formatFraction(value: number, section: string): string | undefined {
  const codes = stripLiterals(section);
  const pattern = scanFractionPattern(codes);
  if (!pattern) return undefined;
  const { intPattern, numPattern, denPattern } = pattern;
  const fixedDen = /^[0-9]+$/.test(denPattern) ? Number.parseInt(denPattern, 10) : undefined;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  let whole = intPattern !== undefined ? Math.floor(abs) : 0;
  const frac = abs - whole;
  // A fixed denominator is a single candidate. fixedDen 0 arises
  // from a denominator pattern of "0" or "00" (placeholders that are
  // also digits); it historically produced 0/1, as does a fixed
  // denominator too large to be finite.
  const best =
    fixedDen !== undefined
      ? fixedDen === 0 || !Number.isFinite(fixedDen)
        ? { num: 0, den: 1 }
        : { num: Math.round(frac * fixedDen), den: fixedDen }
      : bestApproximation(frac, 10 ** denPattern.length - 1);
  let bestNum = best.num;
  const bestDen = best.den;
  if (bestNum === bestDen && bestDen !== 0) {
    whole += 1;
    bestNum = 0;
  }
  const pad = (n: number, patternText: string): string => {
    const s = String(n);
    if (patternText.includes("0")) return s.padStart(patternText.length, "0");
    if (patternText.includes("?")) return s.padStart(patternText.length, " ");
    return s;
  };
  const parts: string[] = [];
  if (intPattern !== undefined && (whole !== 0 || bestNum === 0)) {
    parts.push(pad(whole, intPattern));
  }
  if (bestNum !== 0) {
    const denText = pad(bestDen, denPattern);
    // Excel aligns the numerator to the denominator width when the
    // numerator pattern uses ? placeholders.
    const numText = numPattern.includes("?")
      ? String(bestNum).padStart(denText.length, " ")
      : pad(bestNum, numPattern);
    parts.push(`${numText}/${denText}`);
  }
  if (parts.length === 0) parts.push("0");
  return sign + parts.join(" ");
}
