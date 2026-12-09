/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Minimal XLSX reader: workbook structure, shared strings, cell values,
 * formulas, and cached results. Sufficient to load workbooks for
 * calculation and differential testing; styling and charts are ignored.
 * Decision: XLSX import ships in the core package (not a separate entry
 * point) because the ZIP/inflate implementation is small, synchronous,
 * and dependency-free.
 */
import { unzip } from "./zip.js";
import { bool, EMPTY, err, num, str, type CellValue, type ErrorCode } from "../engine/types.js";
import { Workbook, type WorkbookOptions } from "../engine/workbook.js";

export interface XlsxCell {
  readonly sheet: string;
  readonly address: string;
  readonly formula: string | undefined;
  readonly cached: CellValue;
}

export interface XlsxWorkbookData {
  readonly sheets: readonly string[];
  readonly cells: readonly XlsxCell[];
}

function decodeXml(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) =>
      String.fromCodePoint(Number.parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_m, dec: string) => String.fromCodePoint(Number.parseInt(dec, 10)))
    .replace(/&amp;/g, "&");
}

function attr(tag: string, name: string): string | undefined {
  const re = new RegExp(`${name}="([^"]*)"`);
  const m = re.exec(tag);
  return m ? decodeXml(m[1] ?? "") : undefined;
}

function errorFromText(text: string): CellValue {
  const known: Record<string, ErrorCode> = {
    "#DIV/0!": "#DIV/0!",
    "#VALUE!": "#VALUE!",
    "#REF!": "#REF!",
    "#NAME?": "#NAME?",
    "#NUM!": "#NUM!",
    "#N/A": "#N/A",
    "#NULL!": "#NULL!",
    "Err:522": "#CYCLE!",
  };
  const code = known[text.trim()];
  return code ? err(code) : err("#VALUE!");
}

/**
 * Read an XLSX file into sheets, formulas, and cached values.
 *
 * @example
 * ```ts
 * const parsed = readXlsx(bytes);
 * parsed.sheets; // ["Sheet1"]
 * ```
 */
export function readXlsx(data: Uint8Array): XlsxWorkbookData {
  const entries = unzip(data);
  const byName = new Map(entries.map((e) => [e.name, e.data]));
  const decoder = new TextDecoder();
  const getText = (name: string): string | undefined => {
    const bytes = byName.get(name);
    return bytes ? decoder.decode(bytes) : undefined;
  };

  // Shared strings.
  const sharedStrings: string[] = [];
  const ssXml = getText("xl/sharedStrings.xml");
  if (ssXml) {
    const siRe = /<si>([\s\S]*?)<\/si>/g;
    let m: RegExpExecArray | null;
    while ((m = siRe.exec(ssXml)) !== null) {
      const inner = m[1] ?? "";
      const parts: string[] = [];
      const tRe = /<t[^>]*>([\s\S]*?)<\/t>/g;
      let tm: RegExpExecArray | null;
      while ((tm = tRe.exec(inner)) !== null) parts.push(decodeXml(tm[1] ?? ""));
      sharedStrings.push(parts.join(""));
    }
  }

  // Workbook sheets and relationships.
  const workbookXml = getText("xl/workbook.xml") ?? "";
  const relsXml = getText("xl/_rels/workbook.xml.rels") ?? "";
  const relTargets = new Map<string, string>();
  const relRe = /<Relationship\s+([^>]*?)\/>/g;
  let rm: RegExpExecArray | null;
  while ((rm = relRe.exec(relsXml)) !== null) {
    const tag = rm[1] ?? "";
    const id = attr(tag, "Id");
    const target = attr(tag, "Target");
    if (id && target) relTargets.set(id, target);
  }

  interface SheetInfo {
    name: string;
    path: string;
  }
  const sheetInfos: SheetInfo[] = [];
  const sheetRe = /<sheet\s+([^>]*?)\/>/g;
  let sm: RegExpExecArray | null;
  while ((sm = sheetRe.exec(workbookXml)) !== null) {
    const tag = sm[1] ?? "";
    const name = attr(tag, "name") ?? "Sheet";
    const rid = attr(tag, "r:id");
    let target = rid ? relTargets.get(rid) : undefined;
    if (!target) {
      const sheetId = attr(tag, "sheetId") ?? "1";
      target = `worksheets/sheet${sheetId}.xml`;
    }
    const path = target.startsWith("/") ? target.slice(1) : `xl/${target.replace(/^\.\//, "")}`;
    sheetInfos.push({ name, path });
  }

  const cells: XlsxCell[] = [];
  for (const info of sheetInfos) {
    const xml = getText(info.path);
    if (!xml) continue;
    const cellRe = /<c\s+([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let cm: RegExpExecArray | null;
    while ((cm = cellRe.exec(xml)) !== null) {
      const tag = cm[1] ?? "";
      const inner = cm[2] ?? "";
      const address = attr(tag, "r");
      if (!address) continue;
      const type = attr(tag, "t");
      const formulaMatch = /<f[^>]*>([\s\S]*?)<\/f>/.exec(inner);
      const formula = formulaMatch ? decodeXml(formulaMatch[1] ?? "") : undefined;
      const valueMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
      const rawValue = valueMatch ? decodeXml(valueMatch[1] ?? "") : undefined;
      let cached: CellValue = EMPTY;
      if (type === "inlineStr") {
        const tMatch = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner);
        cached = str(tMatch ? decodeXml(tMatch[1] ?? "") : "");
      } else if (rawValue !== undefined) {
        switch (type) {
          case "s": {
            const idx = Number.parseInt(rawValue, 10);
            cached = str(sharedStrings[idx] ?? "");
            break;
          }
          case "str":
            cached = str(rawValue);
            break;
          case "b":
            cached = bool(rawValue === "1" || rawValue.toLowerCase() === "true");
            break;
          case "e":
            cached = errorFromText(rawValue);
            break;
          case undefined:
          default: {
            const n = Number(rawValue);
            cached = Number.isFinite(n) ? num(n) : str(rawValue);
            break;
          }
        }
      }
      cells.push({ sheet: info.name, address, formula, cached });
    }
  }

  return { sheets: sheetInfos.map((s) => s.name), cells };
}

/**
 * Load an XLSX file into a Workbook (formulas become live).
 *
 * @example
 * ```ts
 * const wb = workbookFromXlsx(bytes);
 * wb.recalculate();
 * ```
 */
export function workbookFromXlsx(data: Uint8Array, options: WorkbookOptions = {}): Workbook {
  const parsed = readXlsx(data);
  const wb = new Workbook(options);
  for (const name of parsed.sheets) wb.addSheet(name);
  for (const cell of parsed.cells) {
    if (cell.formula !== undefined && cell.formula !== "") {
      wb.setFormula(cell.sheet, cell.address, cell.formula);
    } else if (cell.cached.kind !== "empty") {
      wb.setCell(cell.sheet, cell.address, cell.cached);
    }
  }
  return wb;
}
