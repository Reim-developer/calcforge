/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 035: XLSX reader hardening.
 *
 * - Decompression was unbounded: a zip bomb (a small archive
 *   inflating to hundreds of megabytes) exhausted memory.
 *   Decompression is now streamed under entry-count and
 *   decompressed-size limits, failing with ZipError.
 * - Invalid numeric character references (&#x110000;) threw a raw
 *   RangeError from String.fromCodePoint. They now decode to the
 *   Unicode replacement character.
 * - The regex element loops backtracked quadratically: a sheet of
 *   repeated "<c " fragments hung the reader. Element scanning is
 *   now linear.
 * - An array formula over A1:XFD1048576 iterated 17 billion
 *   covered addresses at load. Oversized array ranges no longer
 *   mark covered cells.
 * - Deeply nested defined-name array constants recursed without
 *   bound; nesting is now capped.
 */
import { describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { readXlsx, workbookFromXlsx, ZipError } from "calcforge";

function minimalXlsx(parts: {
  sheetXml: string;
  sharedStringsXml?: string;
  definedNamesXml?: string;
}): Uint8Array {
  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>` +
    (parts.definedNamesXml ? `<definedNames>${parts.definedNamesXml}</definedNames>` : "") +
    `</workbook>`;
  const relsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
    `</Relationships>`;
  const files: Record<string, Uint8Array> = {
    "xl/workbook.xml": strToU8(workbookXml),
    "xl/_rels/workbook.xml.rels": strToU8(relsXml),
    "xl/worksheets/sheet1.xml": strToU8(parts.sheetXml),
  };
  if (parts.sharedStringsXml) {
    files["xl/sharedStrings.xml"] = strToU8(parts.sharedStringsXml);
  }
  return zipSync(files);
}

const SHEET_OPEN =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`;
const SHEET_CLOSE = `</sheetData></worksheet>`;

describe("regression 035: XLSX reader hardening", () => {
  it("corrupt bytes fail with ZipError", () => {
    expect(() => readXlsx(new Uint8Array([1, 2, 3, 4]))).toThrow(ZipError);
    expect(() => workbookFromXlsx(strToU8("not a zip"))).toThrow(ZipError);
  });

  it("a zip bomb entry fails with ZipError instead of inflating", { timeout: 60_000 }, () => {
    const bomb = zipSync(
      { "xl/worksheets/sheet1.xml": new Uint8Array(129 * 1024 * 1024) },
      { level: 1 },
    );
    expect(() => readXlsx(bomb)).toThrow(ZipError);
  });

  it("an archive over the entry count limit fails with ZipError", () => {
    const files: Record<string, Uint8Array> = {};
    for (let i = 0; i < 4097; i += 1) files[`entry${i}.xml`] = strToU8("<x/>");
    expect(() => readXlsx(zipSync(files))).toThrow(ZipError);
  });

  it("invalid numeric character references decode to U+FFFD", () => {
    const bytes = minimalXlsx({
      sheetXml: `${SHEET_OPEN}<row r="1"><c r="A1" t="s"><v>0</v></c></row>${SHEET_CLOSE}`,
      sharedStringsXml:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">` +
        `<si><t>a&#x110000;b&#99999999999999999999;c&#65;d</t></si></sst>`,
    });
    const wb = workbookFromXlsx(bytes);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "string", value: "a\uFFFDb\uFFFDcAd" });
  });

  it("a sheet of repeated cell fragments loads without hanging", { timeout: 30_000 }, () => {
    const bytes = minimalXlsx({
      sheetXml: `${SHEET_OPEN}${"<c ".repeat(200_000)}${SHEET_CLOSE}`,
    });
    const parsed = readXlsx(bytes);
    expect(parsed.sheets).toEqual(["Sheet1"]);
    expect(parsed.cells).toEqual([]);
  });

  it("an array formula over the whole sheet loads", () => {
    const bytes = minimalXlsx({
      sheetXml: `${SHEET_OPEN}<row r="1"><c r="A1"><f t="array" ref="A1:XFD1048576">SEQUENCE(2)</f><v>1</v></c></row>${SHEET_CLOSE}`,
    });
    const wb = workbookFromXlsx(bytes);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 1 });
  });

  it("cells with malformed addresses are skipped, not fatal", () => {
    const bytes = minimalXlsx({
      sheetXml: `${SHEET_OPEN}<row r="1"><c r="!!"><v>1</v></c><c r="A99999999"><v>2</v></c><c r="B2"><v>3</v></c></row>${SHEET_CLOSE}`,
    });
    const wb = workbookFromXlsx(bytes);
    expect(wb.getValue("Sheet1", "B2")).toEqual({ kind: "number", value: 3 });
  });

  it("deeply nested defined-name array constants do not overflow", () => {
    const nested = `${"{".repeat(5_000)}1${"}".repeat(5_000)}`;
    const bytes = minimalXlsx({
      sheetXml: `${SHEET_OPEN}<row r="1"><c r="A1"><v>7</v></c></row>${SHEET_CLOSE}`,
      definedNamesXml: `<definedName name="Deep">${nested}</definedName>`,
    });
    const wb = workbookFromXlsx(bytes);
    expect(wb.getValue("Sheet1", "A1")).toEqual({ kind: "number", value: 7 });
  });
});
