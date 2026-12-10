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
 * point); ZIP and inflate are provided by fflate, the package's single
 * runtime dependency.
 */
import { unzip } from "@/xlsx/zip";
import { builtinFormatCode } from "@/xlsx/formats";
import { stripFuturePrefixes } from "@/xlsx/futurefn";
import { MAX_COL, MAX_ROW, parseA1 } from "@/parser/address";
import {
  bool,
  EMPTY,
  err,
  isErrorCode,
  makeRange,
  MAX_MATERIALIZED_CELLS,
  num,
  str,
  type CellValue,
  type EvalValue,
} from "@/engine/types";
import { Workbook, type WorkbookOptions } from "@/engine/workbook";
import type { TotalsFunction } from "@/engine/tables";

export interface XlsxCell {
  readonly sheet: string;
  readonly address: string;
  readonly formula: string | undefined;
  readonly cached: CellValue;
  /** Number format code from the cell style, when not General. */
  readonly numberFormat: string | undefined;
  /**
   * For array formulas (`<f t="array" ref="...">`), the covered range
   * (for example "D1:D4"). Cells inside the range other than the
   * anchor hold spill results, not independent values.
   */
  readonly arrayRef: string | undefined;
}

export interface XlsxWorkbookData {
  readonly sheets: readonly string[];
  readonly cells: readonly XlsxCell[];
  readonly tables: readonly XlsxTable[];
  /** Defined names as stored: name plus raw definition text. */
  readonly definedNames: readonly { readonly name: string; readonly text: string }[];
  /** Per-sheet layout: merges, frozen panes, column widths, row heights. */
  readonly layout: readonly XlsxSheetLayout[];
}

export interface XlsxSheetLayout {
  readonly sheet: string;
  /** Merged ranges in A1 form. */
  readonly merges: readonly string[];
  /** Top-left unfrozen cell in A1 form, when panes are frozen. */
  readonly frozenPanes: string | undefined;
  /** Custom column widths in character units, by 1-based column. */
  readonly columnWidths: readonly { readonly column: number; readonly width: number }[];
  /** Custom row heights in points, by 1-based row. */
  readonly rowHeights: readonly { readonly row: number; readonly height: number }[];
}

export interface XlsxTable {
  readonly sheet: string;
  readonly name: string;
  readonly ref: string;
  readonly headerRow: boolean;
  readonly totalsRow: boolean;
  readonly columns: readonly {
    readonly name: string;
    readonly totalsFunction: string | undefined;
  }[];
  readonly styleName: string | undefined;
}

function decodeXml(text: string): string {
  const codePoint = (n: number): string =>
    Number.isInteger(n) && n >= 0 && n <= 0x10ffff && !(n >= 0xd800 && n <= 0xdfff)
      ? String.fromCodePoint(n)
      : "\uFFFD";
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) => codePoint(Number.parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec: string) => codePoint(Number.parseInt(dec, 10)))
    .replace(/&amp;/g, "&");
}

const attrRes = new Map<string, RegExp>();

function attr(tag: string, name: string): string | undefined {
  let re = attrRes.get(name);
  if (!re) {
    re = new RegExp(`${name}="([^"]*)"`);
    attrRes.set(name, re);
  }
  const m = re.exec(tag);
  return m ? decodeXml(m[1] ?? "") : undefined;
}

/** One XML element: its attribute text and inner XML. */
interface XmlElement {
  readonly attrs: string;
  readonly inner: string;
}

/**
 * Yield every element with the given name in document order.
 *
 * The scan is linear: each search resumes where the previous
 * element ended, and an unterminated tag or element ends the
 * scan. A regular-expression element loop backtracks
 * quadratically on hostile input (a sheet of repeated "<c "
 * fragments); this scanner does not. Attribute values containing
 * ">" and same-name nesting follow the same first-close rule a
 * non-greedy regex would apply.
 */
function* elements(xml: string, name: string): Generator<XmlElement> {
  const open = `<${name}`;
  const close = `</${name}>`;
  let pos = 0;
  while (pos < xml.length) {
    const start = xml.indexOf(open, pos);
    if (start < 0) return;
    const after = start + open.length;
    const boundary = xml[after];
    if (
      boundary !== ">" &&
      boundary !== "/" &&
      boundary !== " " &&
      boundary !== "\t" &&
      boundary !== "\n" &&
      boundary !== "\r"
    ) {
      pos = after;
      continue;
    }
    const tagEnd = xml.indexOf(">", after);
    if (tagEnd < 0) return;
    const attrs = xml.slice(after, tagEnd);
    if (attrs.endsWith("/")) {
      yield { attrs, inner: "" };
      pos = tagEnd + 1;
      continue;
    }
    const closeAt = xml.indexOf(close, tagEnd + 1);
    if (closeAt < 0) return;
    yield { attrs, inner: xml.slice(tagEnd + 1, closeAt) };
    pos = closeAt + close.length;
  }
}

/** The first element with the given name, if any. */
function firstElement(xml: string, name: string): XmlElement | undefined {
  for (const el of elements(xml, name)) return el;
  return undefined;
}

function errorFromText(text: string): CellValue {
  const trimmed = text.trim();
  // LibreOffice writes Err:522 for circular references.
  if (trimmed === "Err:522") return err("#CYCLE!");
  return isErrorCode(trimmed) ? err(trimmed) : err("#VALUE!");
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
    for (const si of elements(ssXml, "si")) {
      const parts: string[] = [];
      for (const t of elements(si.inner, "t")) parts.push(decodeXml(t.inner));
      sharedStrings.push(parts.join(""));
    }
  }

  // Styles: number formats per cell style index.
  const formatByStyle: (string | undefined)[] = [];
  const stylesXml = getText("xl/styles.xml");
  if (stylesXml) {
    const customFormats = new Map<number, string>();
    for (const numFmt of elements(stylesXml, "numFmt")) {
      const id = Number.parseInt(attr(numFmt.attrs, "numFmtId") ?? "", 10);
      const code = attr(numFmt.attrs, "formatCode");
      if (Number.isFinite(id) && code !== undefined) customFormats.set(id, code);
    }
    const xfs = firstElement(stylesXml, "cellXfs");
    if (xfs) {
      for (const xf of elements(xfs.inner, "xf")) {
        const fmtId = Number.parseInt(attr(xf.attrs, "numFmtId") ?? "0", 10);
        const code = customFormats.get(fmtId) ?? builtinFormatCode(fmtId);
        formatByStyle.push(code === "General" ? undefined : code);
      }
    }
  }

  // Defined names (raw definition text; resolved at load).
  const definedNames: { name: string; text: string }[] = [];
  const workbookXmlForNames = getText("xl/workbook.xml") ?? "";
  for (const dn of elements(workbookXmlForNames, "definedName")) {
    const dnName = attr(dn.attrs, "name");
    if (dnName && !dnName.startsWith("_xlnm.")) {
      definedNames.push({ name: dnName, text: decodeXml(dn.inner.trim()) });
    }
  }

  // Workbook sheets and relationships.
  const workbookXml = workbookXmlForNames;
  const relsXml = getText("xl/_rels/workbook.xml.rels") ?? "";
  const relTargets = new Map<string, string>();
  for (const rel of elements(relsXml, "Relationship")) {
    const id = attr(rel.attrs, "Id");
    const target = attr(rel.attrs, "Target");
    if (id && target) relTargets.set(id, target);
  }

  interface SheetInfo {
    name: string;
    path: string;
  }
  const sheetInfos: SheetInfo[] = [];
  for (const sheetEl of elements(workbookXml, "sheet")) {
    const tag = sheetEl.attrs;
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
    for (const cellEl of elements(xml, "c")) {
      const tag = cellEl.attrs;
      const inner = cellEl.inner;
      const address = attr(tag, "r");
      // A malformed address cannot load; skip the cell rather
      // than failing the workbook with an untyped error.
      if (!address || !parseA1(address)) continue;
      const type = attr(tag, "t");
      const fEl = firstElement(inner, "f");
      const formula =
        fEl && fEl.inner !== "" ? stripFuturePrefixes(decodeXml(fEl.inner)) : undefined;
      const fTag = fEl?.attrs ?? "";
      const arrayRef = attr(fTag, "t") === "array" ? attr(fTag, "ref") : undefined;
      const vEl = firstElement(inner, "v");
      const rawValue = vEl ? decodeXml(vEl.inner) : undefined;
      let cached: CellValue = EMPTY;
      if (type === "inlineStr") {
        const tEl = firstElement(inner, "t");
        cached = str(tEl ? decodeXml(tEl.inner) : "");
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
      const styleIndex = Number.parseInt(attr(tag, "s") ?? "", 10);
      const numberFormat = Number.isFinite(styleIndex) ? formatByStyle[styleIndex] : undefined;
      cells.push({ sheet: info.name, address, formula, cached, numberFormat, arrayRef });
    }
  }

  // Tables: sheet XML references table parts through sheet rels.
  const tables: XlsxTable[] = [];
  for (const info of sheetInfos) {
    const xml = getText(info.path);
    if (!xml?.includes("<tableParts")) continue;
    const relsPath = info.path.replace(/^(.*\/)([^/]+)$/, "$1_rels/$2.rels");
    const sheetRelsXml = getText(relsPath) ?? "";
    const sheetRels = new Map<string, string>();
    for (const rel of elements(sheetRelsXml, "Relationship")) {
      const id = attr(rel.attrs, "Id");
      const target = attr(rel.attrs, "Target");
      if (id && target) sheetRels.set(id, target);
    }
    for (const part of elements(xml, "tablePart")) {
      const rid = attr(part.attrs, "r:id");
      const target = rid ? sheetRels.get(rid) : undefined;
      if (!target) continue;
      const tablePath = resolvePartPath(info.path, target);
      const tableXml = getText(tablePath);
      if (!tableXml) continue;
      const table = parseTableXml(info.name, tableXml);
      if (table) tables.push(table);
    }
  }

  return {
    sheets: sheetInfos.map((s) => s.name),
    cells,
    tables,
    definedNames,
    layout: sheetInfos.map((info) => parseSheetLayout(info.name, getText(info.path) ?? "")),
  };
}

function truthyAttr(value: string | undefined): boolean {
  return value === "1" || value?.toLowerCase() === "true";
}

/** Maximum merges read from one sheet; further merges are ignored. */
const MAX_MERGES_PER_SHEET = 50_000;

function parseSheetLayout(sheet: string, xml: string): XlsxSheetLayout {
  const merges: string[] = [];
  for (const mergeEl of elements(xml, "mergeCell")) {
    if (merges.length >= MAX_MERGES_PER_SHEET) break;
    const ref = attr(mergeEl.attrs, "ref");
    if (ref) merges.push(ref.replace(/\$/g, ""));
  }
  let frozenPanes: string | undefined;
  const paneTag = firstElement(xml, "pane")?.attrs;
  if (paneTag && attr(paneTag, "state") === "frozen") {
    const topLeft = attr(paneTag, "topLeftCell");
    if (topLeft) {
      frozenPanes = topLeft.replace(/\$/g, "");
    } else {
      const xSplit = Number.parseInt(attr(paneTag, "xSplit") ?? "0", 10);
      const ySplit = Number.parseInt(attr(paneTag, "ySplit") ?? "0", 10);
      if (xSplit > 0 || ySplit > 0) {
        frozenPanes = `${columnName((Number.isFinite(xSplit) ? xSplit : 0) + 1)}${(Number.isFinite(ySplit) ? ySplit : 0) + 1}`;
      }
    }
  }
  const widthByColumn = new Map<number, number>();
  for (const colEl of elements(xml, "col")) {
    const tag = colEl.attrs;
    const width = Number(attr(tag, "width"));
    const customWidth = attr(tag, "customWidth");
    if (!Number.isFinite(width) || width <= 0) continue;
    if (customWidth !== undefined && !truthyAttr(customWidth)) continue;
    const min = Number.parseInt(attr(tag, "min") ?? "", 10);
    const max = Number.parseInt(attr(tag, "max") ?? "", 10);
    if (!Number.isFinite(min) || !Number.isFinite(max)) continue;
    const end = Math.min(max, 16384);
    for (let c = Math.max(min, 1); c <= end; c += 1) {
      widthByColumn.set(c, width);
    }
  }
  const columnWidths = [...widthByColumn].map(([column, width]) => ({ column, width }));
  const heightByRow = new Map<number, number>();
  for (const rowEl of elements(xml, "row")) {
    const tag = rowEl.attrs;
    if (!truthyAttr(attr(tag, "customHeight"))) continue;
    const row = Number.parseInt(attr(tag, "r") ?? "", 10);
    const height = Number(attr(tag, "ht"));
    if (Number.isFinite(row) && Number.isFinite(height) && height >= 0) {
      heightByRow.set(row, height);
    }
  }
  const rowHeights = [...heightByRow].map(([row, height]) => ({ row, height }));
  return { sheet, merges, frozenPanes, columnWidths, rowHeights };
}

/** Resolve a relationship target against the referring part's folder. */
function resolvePartPath(fromPart: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const folder = fromPart.slice(0, fromPart.lastIndexOf("/") + 1);
  const parts = `${folder}${target}`.split("/");
  const out: string[] = [];
  for (const part of parts) {
    if (part === "..") out.pop();
    else if (part !== "." && part !== "") out.push(part);
  }
  return out.join("/");
}

function parseTableXml(sheet: string, xml: string): XlsxTable | undefined {
  const tableTag = firstElement(xml, "table")?.attrs ?? "";
  const name = attr(tableTag, "displayName") ?? attr(tableTag, "name");
  const ref = attr(tableTag, "ref");
  if (!name || !ref) return undefined;
  const headerRowCount = Number.parseInt(attr(tableTag, "headerRowCount") ?? "1", 10);
  const totalsRowCount = Number.parseInt(attr(tableTag, "totalsRowCount") ?? "0", 10);
  const columns: { name: string; totalsFunction: string | undefined }[] = [];
  for (const colEl of elements(xml, "tableColumn")) {
    const colName = attr(colEl.attrs, "name");
    if (!colName) continue;
    columns.push({ name: colName, totalsFunction: attr(colEl.attrs, "totalsRowFunction") });
  }
  const styleTag = firstElement(xml, "tableStyleInfo")?.attrs ?? "";
  return {
    sheet,
    name,
    ref,
    headerRow: headerRowCount > 0,
    totalsRow: totalsRowCount > 0,
    columns,
    styleName: attr(styleTag, "name"),
  };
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
  // Cells covered by an array formula's range hold spill results; the
  // anchor formula recreates them, so they are not set as literals
  // (a literal there would obstruct the spill).
  const covered = coveredByArrayRefs(parsed.cells);
  for (const cell of parsed.cells) {
    if (cell.formula !== undefined && cell.formula !== "") {
      wb.setFormula(cell.sheet, cell.address, cell.formula);
    } else if (cell.cached.kind !== "empty" && !covered.has(`${cell.sheet}!${cell.address}`)) {
      wb.setCell(cell.sheet, cell.address, cell.cached);
    }
    if (cell.numberFormat !== undefined) {
      wb.setNumberFormat(cell.sheet, cell.address, cell.numberFormat);
    }
  }
  // Merges register after cells (covered cells clear) and before
  // tables, mirroring Excel's mutual exclusion. A malformed or
  // conflicting merge is skipped; its cells remain loaded.
  for (const layout of parsed.layout) {
    for (const merge of layout.merges) {
      try {
        wb.merge(layout.sheet, merge);
      } catch {
        // Skip: cells already loaded.
      }
    }
  }
  // Tables register after cells so loading does not trigger expansion.
  // A malformed or conflicting table definition is skipped; its cells
  // remain loaded as ordinary cells.
  for (const table of parsed.tables) {
    try {
      wb.addTable(table.sheet, table.name, table.ref, {
        headerRow: table.headerRow,
        totalsRow: table.totalsRow,
        columns: table.columns.map((c) => ({
          name: c.name,
          totalsFunction: toTotalsFunction(c.totalsFunction),
        })),
        styleName: table.styleName,
      });
    } catch {
      // Skip: cells already loaded.
    }
  }
  // Defined names resolve to values (the model's name store holds
  // values, so reference-form names import as their current values).
  // Lambda defined names import as callable lambdas: two passes so
  // a lambda whose defining expression reads another name still
  // resolves.
  const pendingNames = [...parsed.definedNames];
  for (let pass = 0; pass < 2 && pendingNames.length > 0; pass += 1) {
    for (let i = pendingNames.length - 1; i >= 0; i -= 1) {
      const dn = pendingNames[i];
      if (!dn) continue;
      try {
        wb.defineLambda(dn.name, stripFuturePrefixes(dn.text));
        pendingNames.splice(i, 1);
      } catch {
        // Not a lambda definition; the value path below handles it.
      }
    }
  }
  for (const dn of pendingNames) {
    const value = resolveDefinedName(wb, dn.text);
    if (value !== undefined) wb.defineName(dn.name, value);
  }
  // Frozen panes and dimensions carry no calculation effect.
  for (const layout of parsed.layout) {
    if (layout.frozenPanes) {
      try {
        wb.freezePanes(layout.sheet, layout.frozenPanes);
      } catch {
        // Skip malformed pane state.
      }
    }
    for (const w of layout.columnWidths) {
      try {
        wb.setColumnWidth(layout.sheet, w.column, w.width);
      } catch {
        // Skip malformed widths.
      }
    }
    for (const h of layout.rowHeights) {
      try {
        wb.setRowHeight(layout.sheet, h.row, h.height);
      } catch {
        // Skip malformed heights.
      }
    }
  }
  return wb;
}

/** Maximum nesting of array constants in a defined name. */
const MAX_DEFINED_NAME_DEPTH = 32;

function resolveDefinedName(wb: Workbook, text: string, depth = 0): EvalValue | undefined {
  if (depth > MAX_DEFINED_NAME_DEPTH) return undefined;
  const trimmed = text.trim();
  if (trimmed === "") return undefined;
  if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
    return str(trimmed.slice(1, -1).replace(/""/g, '"'));
  }
  if (/^TRUE$/i.test(trimmed)) return bool(true);
  if (/^FALSE$/i.test(trimmed)) return bool(false);
  if (isErrorCode(trimmed)) return err(trimmed);
  const asNumber = Number(trimmed);
  if (Number.isFinite(asNumber) && /^[+-]?[0-9]/.test(trimmed)) return num(asNumber);
  if (trimmed.startsWith("{") && trimmed.endsWith("}")) {
    const rows = trimmed.slice(1, -1).split(";");
    const rowParts = rows.map((rowText) => rowText.split(","));
    const cols = Math.max(0, ...rowParts.map((parts) => parts.length));
    if (rows.length * cols > MAX_MATERIALIZED_CELLS) return undefined;
    const values: CellValue[] = [];
    for (const parts of rowParts) {
      for (let c = 0; c < cols; c += 1) {
        const part = parts[c];
        if (part === undefined) {
          values.push(EMPTY);
          continue;
        }
        const v = resolveDefinedName(wb, part.trim(), depth + 1);
        values.push(v !== undefined && v.kind !== "range" && v.kind !== "lambda" ? v : EMPTY);
      }
    }
    return makeRange(rows.length, cols, values, 1, 1, undefined);
  }
  // Reference form: Sheet1!$A$1 or 'My Sheet'!$A$1:$B$2.
  const bang = trimmed.lastIndexOf("!");
  if (bang > 0) {
    let sheetPart = trimmed.slice(0, bang);
    if (sheetPart.startsWith("'") && sheetPart.endsWith("'")) {
      sheetPart = sheetPart.slice(1, -1).replace(/''/g, "'");
    }
    const range = parseRefRange(trimmed.slice(bang + 1).replace(/\$/g, ""));
    if (range && wb.hasSheet(sheetPart)) {
      if (range.r1 === range.r2 && range.c1 === range.c2) {
        return wb.getCellValue(sheetPart, range.r1, range.c1);
      }
      return wb.readRangeValues(sheetPart, range.r1, range.c1, range.r2, range.c2);
    }
  }
  return undefined;
}

function toTotalsFunction(raw: string | undefined): TotalsFunction | undefined {
  switch (raw) {
    case "sum":
    case "average":
    case "count":
    case "countNums":
    case "max":
    case "min":
    case "stdDev":
    case "var":
      return raw;
    case undefined:
    default:
      return undefined;
  }
}

/** Addresses covered by array-formula ranges, excluding anchors. */
function coveredByArrayRefs(cells: readonly XlsxCell[]): Set<string> {
  const covered = new Set<string>();
  for (const cell of cells) {
    if (!cell.arrayRef) continue;
    const range = parseRefRange(cell.arrayRef);
    if (!range) continue;
    // A range beyond the materialization cap cannot spill; skip
    // covered-marking instead of iterating billions of addresses.
    if ((range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1) > MAX_MATERIALIZED_CELLS) {
      continue;
    }
    for (let r = range.r1; r <= range.r2; r += 1) {
      for (let c = range.c1; c <= range.c2; c += 1) {
        const address = `${columnName(c)}${r}`;
        if (address !== cell.address) covered.add(`${cell.sheet}!${address}`);
      }
    }
  }
  return covered;
}

function parseRefRange(
  ref: string,
): { r1: number; c1: number; r2: number; c2: number } | undefined {
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(ref);
  if (!m) return undefined;
  const col = (letters: string): number => {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  };
  const c1 = col(m[1] ?? "A");
  const r1 = Number.parseInt(m[2] ?? "1", 10);
  const c2 = m[3] ? col(m[3]) : c1;
  const r2 = m[4] ? Number.parseInt(m[4], 10) : r1;
  if (r1 < 1 || r2 < 1 || r1 > MAX_ROW || r2 > MAX_ROW) return undefined;
  if (c1 < 1 || c2 < 1 || c1 > MAX_COL || c2 > MAX_COL) return undefined;
  return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
}

function columnName(col: number): string {
  let name = "";
  let n = col;
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}
