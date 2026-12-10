/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * XLSX reader properties (fast-check, fixed seeds; scale run
 * counts with CALCFORGE_FUZZ_SCALE, see arbitraries.ts):
 *
 * - Mutated corpus bytes (flips, truncations, insertions, zip
 *   entry corruption) either load or throw ZipError, never
 *   another exception type and never hang.
 * - Hostile sheet XML (huge fragment runs, invalid entities,
 *   invalid UTF-8, deep nesting) loads or throws ZipError.
 */
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import fc from "fast-check";
import { describe, it } from "vitest";
import { strToU8, unzipSync, zipSync } from "fflate";
import { readXlsx, workbookFromXlsx, ZipError } from "calcforge";
import { fuzzRuns } from "./arbitraries";

const CORPUS_DIR = join(process.cwd(), "tests", "corpus");
const corpusFiles = readdirSync(CORPUS_DIR)
  .filter((name) => name.endsWith(".xlsx"))
  .sort();
const corpusBytes = corpusFiles.map((name) => readFileSync(join(CORPUS_DIR, name)));

type Mutation =
  | { readonly kind: "flip"; readonly at: number; readonly xor: number }
  | { readonly kind: "truncate"; readonly keep: number }
  | { readonly kind: "insert"; readonly at: number; readonly bytes: readonly number[] }
  | { readonly kind: "zero"; readonly at: number; readonly length: number };

const mutationArb: fc.Arbitrary<Mutation> = fc.oneof(
  fc
    .tuple(fc.nat({ max: 1_000_000 }), fc.integer({ min: 1, max: 255 }))
    .map(([at, xor]): Mutation => ({ kind: "flip", at, xor })),
  fc.nat({ max: 1_000_000 }).map((keep): Mutation => ({ kind: "truncate", keep })),
  fc
    .tuple(
      fc.nat({ max: 1_000_000 }),
      fc.array(fc.integer({ min: 0, max: 255 }), { maxLength: 16 }),
    )
    .map(([at, bytes]): Mutation => ({ kind: "insert", at, bytes })),
  fc
    .tuple(fc.nat({ max: 1_000_000 }), fc.nat({ max: 4096 }))
    .map(([at, length]): Mutation => ({ kind: "zero", at, length })),
);

function applyMutations(source: Uint8Array, mutations: readonly Mutation[]): Uint8Array {
  let bytes = new Uint8Array(source);
  for (const mutation of mutations) {
    switch (mutation.kind) {
      case "flip": {
        if (bytes.length === 0) break;
        const at = mutation.at % bytes.length;
        bytes[at] = (bytes[at] ?? 0) ^ mutation.xor;
        break;
      }
      case "truncate":
        bytes = bytes.slice(0, mutation.keep % (bytes.length + 1));
        break;
      case "insert": {
        const at = bytes.length === 0 ? 0 : mutation.at % (bytes.length + 1);
        const next = new Uint8Array(bytes.length + mutation.bytes.length);
        next.set(bytes.slice(0, at), 0);
        next.set(mutation.bytes, at);
        next.set(bytes.slice(at), at + mutation.bytes.length);
        bytes = next;
        break;
      }
      case "zero": {
        if (bytes.length === 0) break;
        const at = mutation.at % bytes.length;
        bytes.fill(0, at, Math.min(bytes.length, at + mutation.length));
        break;
      }
    }
  }
  return bytes;
}

function expectLoadsOrZipError(bytes: Uint8Array): void {
  try {
    const wb = workbookFromXlsx(bytes);
    wb.recalculate();
    for (const sheet of wb.sheetNames()) {
      wb.getValue(sheet, "A1");
      wb.getValue(sheet, "B2");
    }
  } catch (error) {
    if (!(error instanceof ZipError)) throw error;
  }
  try {
    readXlsx(bytes);
  } catch (error) {
    if (!(error instanceof ZipError)) throw error;
  }
}

describe("fuzz: xlsx reader", () => {
  it("mutated corpus bytes load or throw ZipError only", { timeout: 180_000 }, () => {
    fc.assert(
      fc.property(
        fc.nat({ max: corpusBytes.length - 1 }),
        fc.array(mutationArb, { minLength: 1, maxLength: 6 }),
        (index, mutations) => {
          const source = corpusBytes[index];
          if (!source) throw new Error("corpus index out of range");
          expectLoadsOrZipError(applyMutations(new Uint8Array(source), mutations));
        },
      ),
      { seed: 20261230, numRuns: fuzzRuns(300) },
    );
  });

  it("corrupted zip entries load or throw ZipError only", { timeout: 180_000 }, () => {
    fc.assert(
      fc.property(
        fc.nat({ max: corpusBytes.length - 1 }),
        fc.array(mutationArb, { minLength: 1, maxLength: 4 }),
        (index, mutations) => {
          const source = corpusBytes[index];
          if (!source) throw new Error("corpus index out of range");
          let entries: Record<string, Uint8Array>;
          try {
            entries = unzipSync(new Uint8Array(source));
          } catch {
            return;
          }
          const names = Object.keys(entries);
          const target = names[mutations.length % names.length];
          if (!target) return;
          const entry = entries[target];
          if (!entry) return;
          entries[target] = applyMutations(entry, mutations);
          expectLoadsOrZipError(zipSync(entries));
        },
      ),
      { seed: 20261231, numRuns: fuzzRuns(200) },
    );
  });

  it("hostile sheet XML loads or throws ZipError only", { timeout: 180_000 }, () => {
    const hostileXml = fc.oneof(
      fc
        .integer({ min: 1_000, max: 100_000 })
        .map((n) => `<worksheet><sheetData>${"<c ".repeat(n)}</sheetData></worksheet>`),
      fc
        .integer({ min: 1_000, max: 20_000 })
        .map((n) => `<worksheet><sheetData>${"<row>".repeat(n)}</sheetData></worksheet>`),
      fc
        .array(
          fc.constantFrom(
            "&#x110000;",
            "&#99999999999999999999;",
            "&#xD800;",
            "&undefined;",
            "&#;",
            "&amp;amp;",
          ),
          {
            maxLength: 50,
          },
        )
        .map(
          (entities) =>
            `<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${entities.join("")}</t></is></c></row></sheetData></worksheet>`,
        ),
      fc
        .array(fc.integer({ min: 0, max: 255 }), { maxLength: 2_000 })
        .map((bytes) => new Uint8Array(bytes)),
    );
    fc.assert(
      fc.property(hostileXml, (sheetXml) => {
        const bytes = zipSync({
          "xl/workbook.xml": strToU8(
            `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
          ),
          "xl/_rels/workbook.xml.rels": strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
          ),
          "xl/worksheets/sheet1.xml": typeof sheetXml === "string" ? strToU8(sheetXml) : sheetXml,
        });
        expectLoadsOrZipError(bytes);
      }),
      { seed: 20261232, numRuns: fuzzRuns(150) },
    );
  });
});
