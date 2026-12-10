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
  const fixed = v.toFixed(decimals);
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

function formatFraction(value: number, section: string): string | undefined {
  const codes = stripLiterals(section);
  const m = /([0#?]+)?\s*([0#?]+)\/([0#?]+|[0-9]+)/.exec(codes);
  if (!m) return undefined;
  const intPattern = m[1];
  const numPattern = m[2] ?? "?";
  const denPattern = m[3] ?? "?";
  const fixedDen = /^[0-9]+$/.test(denPattern) ? Number.parseInt(denPattern, 10) : undefined;
  const maxDen = fixedDen ?? 10 ** denPattern.length - 1;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  let whole = intPattern !== undefined ? Math.floor(abs) : 0;
  const frac = abs - whole;
  // Best rational approximation with denominator <= maxDen.
  let bestNum = 0;
  let bestDen = 1;
  let bestErr = Number.POSITIVE_INFINITY;
  const dens =
    fixedDen !== undefined ? [fixedDen] : Array.from({ length: maxDen }, (_v, i) => i + 1);
  for (const den of dens) {
    const num = Math.round(frac * den);
    const err = Math.abs(frac - num / den);
    if (err < bestErr) {
      bestErr = err;
      bestNum = num;
      bestDen = den;
    }
  }
  if (bestNum === bestDen && bestDen !== 0) {
    whole += 1;
    bestNum = 0;
  }
  const pad = (n: number, pattern: string): string => {
    const s = String(n);
    if (pattern.includes("0")) return s.padStart(pattern.length, "0");
    if (pattern.includes("?")) return s.padStart(pattern.length, " ");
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
