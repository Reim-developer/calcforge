/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * ZIP reading for the XLSX reader, backed by fflate. Only the entry
 * points used here are imported, so bundlers can tree-shake the rest
 * of fflate out of consumer bundles. Corrupt input fails closed with
 * {@link ZipError}; fflate errors never propagate raw.
 */
import { inflateSync, unzipSync } from "fflate";

/** Thrown when ZIP or deflate input is corrupt or unsupported. */
export class ZipError extends Error {
  constructor(message: string, options?: { cause?: unknown }) {
    super(message, options);
    this.name = "ZipError";
  }
}

/**
 * Decompress a raw DEFLATE stream (RFC 1951).
 *
 * @throws ZipError when the stream is corrupt.
 */
export function inflate(data: Uint8Array): Uint8Array {
  try {
    return inflateSync(data);
  } catch (cause) {
    throw new ZipError("invalid deflate stream", { cause });
  }
}

export interface ZipEntry {
  readonly name: string;
  readonly data: Uint8Array;
}

/**
 * Read all entries of a ZIP archive.
 *
 * @throws ZipError when the archive is corrupt or uses an unsupported
 * compression method.
 */
export function unzip(data: Uint8Array): ZipEntry[] {
  let record: Record<string, Uint8Array>;
  try {
    record = unzipSync(data);
  } catch (cause) {
    throw new ZipError("corrupt ZIP archive", { cause });
  }
  return Object.entries(record).map(([name, content]) => ({ name, data: content }));
}
