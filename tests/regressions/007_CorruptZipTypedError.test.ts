/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Regression 007: corrupt ZIP/deflate input to the XLSX reader fails
 * closed with the typed ZipError. The hand-written inflate was
 * replaced by fflate; fflate's own errors must never propagate raw
 * to callers of unzip, inflate, or readXlsx.
 */
import { describe, expect, it } from "vitest";
import { readXlsx, ZipError } from "calcforge";
import { inflate, unzip } from "@/xlsx/zip";

function expectZipError(fn: () => unknown): void {
  let caught: unknown;
  try {
    fn();
  } catch (e) {
    caught = e;
  }
  expect(caught).toBeInstanceOf(ZipError);
  expect(caught).toBeInstanceOf(Error);
  expect((caught as Error).name).toBe("ZipError");
}

describe("regression 007: corrupt zip input throws ZipError", () => {
  it("unzip rejects non-ZIP bytes with ZipError", () => {
    expectZipError(() => unzip(new TextEncoder().encode("this is not a zip file")));
  });

  it("unzip rejects a truncated archive with ZipError", () => {
    const truncated = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00, 0x00]);
    expectZipError(() => unzip(truncated));
  });

  it("inflate rejects a corrupt deflate stream with ZipError", () => {
    expectZipError(() => inflate(new Uint8Array([0xff, 0xff, 0xff, 0xff])));
  });

  it("readXlsx surfaces ZipError for corrupt input", () => {
    expectZipError(() => readXlsx(new Uint8Array([1, 2, 3, 4])));
  });

  it("inflate round-trips a stored deflate block", () => {
    // Stored block: BFINAL=1, BTYPE=00, LEN=3, NLEN=~3, "abc".
    const stored = new Uint8Array([0x01, 0x03, 0x00, 0xfc, 0xff, 0x61, 0x62, 0x63]);
    expect(new TextDecoder().decode(inflate(stored))).toBe("abc");
  });
});
