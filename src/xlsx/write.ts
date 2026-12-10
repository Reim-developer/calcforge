/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * XLSX writer: serializes a Workbook to Office Open XML bytes.
 * Writes workbook structure, shared strings, numbers, booleans,
 * errors, formulas with cached values, array formulas for spill
 * anchors, number formats (including date formats over serials),
 * defined names, and table parts. ZIP entries carry a constant
 * timestamp so output is reproducible. See docs/xlsx.md for the
 * supported parts and stated limitations.
 */
import { zipSync } from "fflate";
import type { EvalValue } from "@/engine/types";
import type { SheetSnapshot, SnapshotCell, Workbook, WorkbookSnapshot } from "@/engine/workbook";
import { builtinFormatId, FIRST_CUSTOM_FORMAT_ID } from "@/xlsx/formats";
import { prefixFutureFunctions } from "@/xlsx/futurefn";

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const TABLE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
const WORKSHEET_REL = `${REL_NS}/worksheet`;
const SHARED_STRINGS_REL = `${REL_NS}/sharedStrings`;
const STYLES_REL = `${REL_NS}/styles`;

/** Fixed ZIP timestamp (DOS epoch) for reproducible output. */
const ZIP_MTIME = new Date(Date.UTC(1980, 0, 1));

function escAttr(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function escText(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

interface StylePlan {
  /** Format code -> style index (0 is General). */
  readonly indexByFormat: Map<string, number>;
  /** Custom formats needing numFmt entries: id -> code. */
  readonly customFormats: Map<number, string>;
  /** numFmtId per style index. */
  readonly fmtIdByIndex: number[];
}

function planStyles(snapshot: WorkbookSnapshot): StylePlan {
  const indexByFormat = new Map<string, number>();
  const customFormats = new Map<number, string>();
  const fmtIdByIndex: number[] = [0];
  let nextCustom = FIRST_CUSTOM_FORMAT_ID;
  for (const sheet of snapshot.sheets) {
    for (const cell of sheet.cells) {
      const format = cell.numberFormat;
      if (format === undefined || format === "General") continue;
      if (indexByFormat.has(format)) continue;
      const builtin = builtinFormatId(format);
      let fmtId: number;
      if (builtin !== undefined) {
        fmtId = builtin;
      } else {
        fmtId = nextCustom;
        nextCustom += 1;
        customFormats.set(fmtId, format);
      }
      indexByFormat.set(format, fmtIdByIndex.length);
      fmtIdByIndex.push(fmtId);
    }
  }
  return { indexByFormat, customFormats, fmtIdByIndex };
}

function stylesXml(plan: StylePlan): string {
  const numFmts =
    plan.customFormats.size === 0
      ? ""
      : `<numFmts count="${plan.customFormats.size}">` +
        [...plan.customFormats]
          .map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escAttr(code)}"/>`)
          .join("") +
        "</numFmts>";
  const xfs = plan.fmtIdByIndex
    .map(
      (fmtId) =>
        `<xf numFmtId="${fmtId}" fontId="0" fillId="0" borderId="0" xfId="0"${fmtId === 0 ? "" : ' applyNumberFormat="1"'}/>`,
    )
    .join("");
  return (
    XML_DECL +
    `<styleSheet xmlns="${MAIN_NS}">` +
    numFmts +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${plan.fmtIdByIndex.length}">${xfs}</cellXfs>` +
    "</styleSheet>"
  );
}

function sharedStringsXml(strings: readonly string[]): string {
  const items = strings
    .map((s) => `<si><t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ""}>${escText(s)}</t></si>`)
    .join("");
  return (
    XML_DECL +
    `<sst xmlns="${MAIN_NS}" count="${strings.length}" uniqueCount="${strings.length}">${items}</sst>`
  );
}

function cellXml(cell: SnapshotCell, stringIndex: Map<string, number>, styles: StylePlan): string {
  const styleIndex =
    cell.numberFormat !== undefined ? styles.indexByFormat.get(cell.numberFormat) : undefined;
  const sAttr = styleIndex !== undefined && styleIndex > 0 ? ` s="${styleIndex}"` : "";
  const value = cell.value;
  let tAttr = "";
  let vXml = "";
  switch (value.kind) {
    case "number":
      vXml = `<v>${formatNumber(value.value)}</v>`;
      break;
    case "boolean":
      tAttr = ' t="b"';
      vXml = `<v>${value.value ? "1" : "0"}</v>`;
      break;
    case "error":
      tAttr = ' t="e"';
      vXml = `<v>${escText(value.code)}</v>`;
      break;
    case "string":
      if (cell.formula !== undefined) {
        tAttr = ' t="str"';
        vXml = `<v>${escText(value.value)}</v>`;
      } else {
        tAttr = ' t="s"';
        vXml = `<v>${stringIndex.get(value.value) ?? 0}</v>`;
      }
      break;
    case "empty":
      if (cell.formula !== undefined) {
        tAttr = ' t="str"';
        vXml = "<v></v>";
      }
      break;
  }
  let fXml = "";
  if (cell.formula !== undefined) {
    const stored = prefixFutureFunctions(cell.formula);
    fXml =
      cell.arrayRef !== undefined
        ? `<f t="array" ref="${escAttr(cell.arrayRef)}">${escText(stored)}</f>`
        : `<f>${escText(stored)}</f>`;
  }
  if (fXml === "" && vXml === "" && sAttr === "") return "";
  return `<c r="${cell.address}"${sAttr}${tAttr}>${fXml}${vXml}</c>`;
}

function formatNumber(n: number): string {
  if (Object.is(n, -0)) return "0";
  return String(n);
}

function sheetXml(
  sheet: SheetSnapshot,
  stringIndex: Map<string, number>,
  styles: StylePlan,
  tableCount: number,
): string {
  const cells = sheet.cells;
  const byRow = new Map<number, SnapshotCell[]>();
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of cells) {
    const list = byRow.get(cell.row) ?? [];
    list.push(cell);
    byRow.set(cell.row, list);
    maxRow = Math.max(maxRow, cell.row);
    maxCol = Math.max(maxCol, cell.col);
  }
  const heightByRow = new Map(sheet.rowHeights.map((h) => [h.row, h.height]));
  for (const h of sheet.rowHeights) maxRow = Math.max(maxRow, h.row);
  for (const w of sheet.columnWidths) maxCol = Math.max(maxCol, w.column);
  for (const merge of sheet.merges) {
    const end = merge.split(":")[1] ?? merge;
    const m = /^([A-Z]+)(\d+)$/.exec(end);
    if (m) {
      maxRow = Math.max(maxRow, Number.parseInt(m[2] ?? "0", 10));
      maxCol = Math.max(maxCol, lettersToCol(m[1] ?? "A"));
    }
  }
  const rowNumbers = [...new Set([...byRow.keys(), ...heightByRow.keys()])].sort((a, b) => a - b);
  const rows = rowNumbers
    .map((r) => {
      const rowCells = (byRow.get(r) ?? [])
        .map((c) => cellXml(c, stringIndex, styles))
        .filter((x) => x !== "")
        .join("");
      const height = heightByRow.get(r);
      const heightAttrs =
        height !== undefined ? ` ht="${formatNumber(height)}" customHeight="1"` : "";
      if (rowCells === "" && heightAttrs === "") return "";
      return rowCells === ""
        ? `<row r="${r}"${heightAttrs}/>`
        : `<row r="${r}"${heightAttrs}>${rowCells}</row>`;
    })
    .filter((x) => x !== "")
    .join("");
  const dimension = maxRow > 0 ? `<dimension ref="A1:${colLetters(maxCol)}${maxRow}"/>` : "";
  const sheetViews = frozenPanesXml(sheet.frozenPanes);
  const cols = colsXml(sheet.columnWidths);
  const mergeCells =
    sheet.merges.length > 0
      ? `<mergeCells count="${sheet.merges.length}">${sheet.merges
          .map((m) => `<mergeCell ref="${escAttr(m)}"/>`)
          .join("")}</mergeCells>`
      : "";
  const tableParts =
    tableCount > 0
      ? `<tableParts count="${tableCount}">${Array.from(
          { length: tableCount },
          (_v, i) => `<tablePart r:id="rId${i + 1}"/>`,
        ).join("")}</tableParts>`
      : "";
  return (
    XML_DECL +
    `<worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}">` +
    dimension +
    sheetViews +
    cols +
    `<sheetData>${rows}</sheetData>` +
    mergeCells +
    tableParts +
    "</worksheet>"
  );
}

function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function frozenPanesXml(frozenPanes: string | undefined): string {
  if (!frozenPanes) return "";
  const m = /^([A-Z]+)(\d+)$/.exec(frozenPanes);
  if (!m) return "";
  const xSplit = lettersToCol(m[1] ?? "A") - 1;
  const ySplit = Number.parseInt(m[2] ?? "1", 10) - 1;
  if (xSplit <= 0 && ySplit <= 0) return "";
  const activePane =
    xSplit > 0 && ySplit > 0 ? "bottomRight" : xSplit > 0 ? "topRight" : "bottomLeft";
  const splits =
    (xSplit > 0 ? ` xSplit="${xSplit}"` : "") + (ySplit > 0 ? ` ySplit="${ySplit}"` : "");
  return (
    `<sheetViews><sheetView workbookViewId="0">` +
    `<pane${splits} topLeftCell="${frozenPanes}" activePane="${activePane}" state="frozen"/>` +
    `<selection pane="${activePane}" activeCell="${frozenPanes}" sqref="${frozenPanes}"/>` +
    `</sheetView></sheetViews>`
  );
}

function colsXml(
  columnWidths: readonly { readonly column: number; readonly width: number }[],
): string {
  if (columnWidths.length === 0) return "";
  const sorted = [...columnWidths].sort((a, b) => a.column - b.column);
  const groups: { min: number; max: number; width: number }[] = [];
  for (const w of sorted) {
    const last = groups[groups.length - 1];
    if (last?.width === w.width && last.max === w.column - 1) last.max = w.column;
    else groups.push({ min: w.column, max: w.column, width: w.width });
  }
  return `<cols>${groups
    .map(
      (g) =>
        `<col min="${g.min}" max="${g.max}" width="${formatNumber(g.width)}" customWidth="1"/>`,
    )
    .join("")}</cols>`;
}

function colLetters(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function definedNameText(value: EvalValue): string {
  switch (value.kind) {
    case "number":
      return formatNumber(value.value);
    case "string":
      return `"${value.value.replace(/"/g, '""')}"`;
    case "boolean":
      return value.value ? "TRUE" : "FALSE";
    case "error":
      return value.code;
    case "empty":
      return '""';
    case "lambda":
      // A lambda defined name stores its defining formula text.
      return value.source !== undefined ? prefixFutureFunctions(value.source) : "#CALC!";
    case "range": {
      const rows: string[] = [];
      for (let r = 0; r < value.rows; r += 1) {
        const parts: string[] = [];
        for (let c = 0; c < value.cols; c += 1) {
          const v = value.values[r * value.cols + c];
          parts.push(v ? definedNameText(v) : '""');
        }
        rows.push(parts.join(","));
      }
      return `{${rows.join(";")}}`;
    }
  }
}

/**
 * Serialize a workbook to XLSX bytes. The workbook is recalculated
 * first so cached formula values are current.
 *
 * @example
 * ```ts
 * const bytes = workbookToXlsx(wb);
 * const restored = workbookFromXlsx(bytes);
 * ```
 */
export function workbookToXlsx(wb: Workbook): Uint8Array {
  wb.recalculate();
  const snapshot = wb.snapshot();
  const styles = planStyles(snapshot);

  // Shared strings: literal strings only (formula results use t="str").
  const stringIndex = new Map<string, number>();
  for (const sheet of snapshot.sheets) {
    for (const cell of sheet.cells) {
      if (cell.formula === undefined && cell.value.kind === "string") {
        if (!stringIndex.has(cell.value.value)) {
          stringIndex.set(cell.value.value, stringIndex.size);
        }
      }
    }
  }
  const sharedStrings = [...stringIndex.keys()];

  // Table parts per sheet.
  const tablesBySheet = new Map<string, number[]>();
  snapshot.tables.forEach((table, i) => {
    const list = tablesBySheet.get(table.sheet) ?? [];
    list.push(i);
    tablesBySheet.set(table.sheet, list);
  });

  const files: Record<string, Uint8Array> = {};
  const encoder = new TextEncoder();
  const put = (name: string, text: string): void => {
    files[name] = encoder.encode(text);
  };

  const sheetRels: string[] = [];
  snapshot.sheets.forEach((sheet, i) => {
    const n = i + 1;
    const tableIndexes = tablesBySheet.get(sheet.name) ?? [];
    put(`xl/worksheets/sheet${n}.xml`, sheetXml(sheet, stringIndex, styles, tableIndexes.length));
    if (tableIndexes.length > 0) {
      const rels = tableIndexes
        .map(
          (tableIndex, k) =>
            `<Relationship Id="rId${k + 1}" Type="${TABLE_REL}" Target="../tables/table${tableIndex + 1}.xml"/>`,
        )
        .join("");
      put(
        `xl/worksheets/_rels/sheet${n}.xml.rels`,
        XML_DECL + `<Relationships xmlns="${PKG_REL_NS}">${rels}</Relationships>`,
      );
    }
    sheetRels.push(
      `<Relationship Id="rId${n}" Type="${WORKSHEET_REL}" Target="worksheets/sheet${n}.xml"/>`,
    );
  });

  snapshot.tables.forEach((table, i) => {
    const columns = table.columns
      .map((c, k) => {
        const totals =
          c.totalsFunction !== undefined && c.totalsFunction !== "none"
            ? ` totalsRowFunction="${escAttr(c.totalsFunction)}"`
            : "";
        return `<tableColumn id="${k + 1}" name="${escAttr(c.name)}"${totals}/>`;
      })
      .join("");
    const style =
      table.styleName !== undefined
        ? `<tableStyleInfo name="${escAttr(table.styleName)}" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>`
        : "";
    put(
      `xl/tables/table${i + 1}.xml`,
      XML_DECL +
        `<table xmlns="${MAIN_NS}" id="${i + 1}" name="${escAttr(table.name)}" displayName="${escAttr(table.name)}" ref="${escAttr(table.ref)}" headerRowCount="${table.headerRow ? 1 : 0}" totalsRowCount="${table.totalsRow ? 1 : 0}">` +
        `<tableColumns count="${table.columns.length}">${columns}</tableColumns>${style}</table>`,
    );
  });

  put("xl/sharedStrings.xml", sharedStringsXml(sharedStrings));
  put("xl/styles.xml", stylesXml(styles));

  const definedNames =
    snapshot.definedNames.length === 0
      ? ""
      : `<definedNames>${snapshot.definedNames
          .map(
            (dn) =>
              `<definedName name="${escAttr(dn.name)}">${escText(definedNameText(dn.value))}</definedName>`,
          )
          .join("")}</definedNames>`;
  const sheetsXml = snapshot.sheets
    .map(
      (sheet, i) => `<sheet name="${escAttr(sheet.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`,
    )
    .join("");
  put(
    "xl/workbook.xml",
    XML_DECL +
      `<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets>${sheetsXml}</sheets>${definedNames}<calcPr fullCalcOnLoad="1"/></workbook>`,
  );
  const sharedStringsRelId = snapshot.sheets.length + 1;
  const stylesRelId = snapshot.sheets.length + 2;
  put(
    "xl/_rels/workbook.xml.rels",
    XML_DECL +
      `<Relationships xmlns="${PKG_REL_NS}">${sheetRels.join("")}` +
      `<Relationship Id="rId${sharedStringsRelId}" Type="${SHARED_STRINGS_REL}" Target="sharedStrings.xml"/>` +
      `<Relationship Id="rId${stylesRelId}" Type="${STYLES_REL}" Target="styles.xml"/></Relationships>`,
  );
  put(
    "_rels/.rels",
    XML_DECL +
      `<Relationships xmlns="${PKG_REL_NS}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );

  const overrides: string[] = [
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
  ];
  snapshot.sheets.forEach((_sheet, i) => {
    overrides.push(
      `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    );
  });
  snapshot.tables.forEach((_table, i) => {
    overrides.push(
      `<Override PartName="/xl/tables/table${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`,
    );
  });
  put(
    "[Content_Types].xml",
    XML_DECL +
      `<Types xmlns="${CONTENT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join("")}</Types>`,
  );

  const zipped: Record<string, [Uint8Array, { mtime: Date }]> = {};
  for (const [name, data] of Object.entries(files)) {
    zipped[name] = [data, { mtime: ZIP_MTIME }];
  }
  return zipSync(zipped);
}
