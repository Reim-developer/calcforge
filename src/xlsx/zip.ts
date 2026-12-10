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
 *
 * Decompression is streamed and bounded: an archive with more than
 * {@link MAX_ZIP_ENTRIES} entries, an entry decompressing beyond
 * {@link MAX_ZIP_ENTRY_BYTES}, or entries decompressing beyond
 * {@link MAX_ZIP_TOTAL_BYTES} in total fails with ZipError instead
 * of exhausting memory (zip-bomb guard).
 */
import { Inflate, Unzip, UnzipInflate } from "fflate";

/** Thrown when ZIP or deflate input is corrupt or unsupported. */
export class ZipError extends Error {
  constructor(message: string, options?: { cause?: unknown }) {
    super(message, options);
    this.name = "ZipError";
  }
}

/** Maximum number of entries read from one archive. */
export const MAX_ZIP_ENTRIES = 4096;
/** Maximum decompressed size of one entry (128 MiB). */
export const MAX_ZIP_ENTRY_BYTES = 128 * 1024 * 1024;
/** Maximum total decompressed size of one archive (256 MiB). */
export const MAX_ZIP_TOTAL_BYTES = 256 * 1024 * 1024;

function concatChunks(chunks: readonly Uint8Array[], size: number): Uint8Array {
  const out = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.length;
  }
  return out;
}

/**
 * Decompress a raw DEFLATE stream (RFC 1951), bounded by
 * {@link MAX_ZIP_ENTRY_BYTES}.
 *
 * @throws ZipError when the stream is corrupt or too large.
 */
export function inflate(data: Uint8Array): Uint8Array {
  const chunks: Uint8Array[] = [];
  let size = 0;
  let failure: ZipError | undefined;
  // The synchronous stream handler receives (data, final);
  // corruption surfaces as a throw from push.
  const stream = new Inflate((chunk) => {
    if (failure) return;
    size += chunk.length;
    if (size > MAX_ZIP_ENTRY_BYTES) {
      failure = new ZipError("deflate stream exceeds decompressed size limit");
      return;
    }
    chunks.push(chunk);
  });
  try {
    stream.push(data, true);
  } catch (cause) {
    throw new ZipError("invalid deflate stream", { cause });
  }
  if (failure) throw failure;
  return concatChunks(chunks, size);
}

export interface ZipEntry {
  readonly name: string;
  readonly data: Uint8Array;
}

/**
 * Read all entries of a ZIP archive, streaming decompression under
 * the module's size limits.
 *
 * @throws ZipError when the archive is corrupt, uses an unsupported
 * compression method, or exceeds a size limit.
 */
export function unzip(data: Uint8Array): ZipEntry[] {
  // The streaming reader yields nothing for input without a local
  // file header; reject non-ZIP input up front (an empty archive
  // starts with the end-of-central-directory signature).
  const signature = data.length >= 4 ? ((data[2] ?? 0) << 8) | (data[3] ?? 0) : -1;
  const isZip =
    data[0] === 0x50 && data[1] === 0x4b && (signature === 0x0304 || signature === 0x0506);
  if (!isZip) throw new ZipError("corrupt ZIP archive");
  const entries: ZipEntry[] = [];
  let fileCount = 0;
  let openFiles = 0;
  let total = 0;
  let failure: ZipError | undefined;
  const stream = new Unzip();
  stream.register(UnzipInflate);
  stream.onfile = (file) => {
    if (failure) return;
    fileCount += 1;
    if (fileCount > MAX_ZIP_ENTRIES) {
      failure = new ZipError("ZIP archive exceeds entry count limit");
      return;
    }
    if (file.originalSize !== undefined && file.originalSize > MAX_ZIP_ENTRY_BYTES) {
      failure = new ZipError("ZIP entry exceeds decompressed size limit");
      return;
    }
    openFiles += 1;
    const chunks: Uint8Array[] = [];
    let size = 0;
    file.ondata = (err, chunk, final) => {
      if (failure) return;
      if (err) {
        failure = new ZipError("corrupt ZIP archive", { cause: err });
        return;
      }
      size += chunk.length;
      total += chunk.length;
      if (size > MAX_ZIP_ENTRY_BYTES || total > MAX_ZIP_TOTAL_BYTES) {
        failure = new ZipError("ZIP archive exceeds decompressed size limit");
        return;
      }
      chunks.push(chunk);
      if (final) {
        openFiles -= 1;
        entries.push({ name: file.name, data: concatChunks(chunks, size) });
      }
    };
    file.start();
  };
  try {
    stream.push(data, true);
  } catch (cause) {
    throw new ZipError("corrupt ZIP archive", { cause });
  }
  if (failure) throw failure;
  // A local file header with no complete entry, or an entry left
  // unfinished, means the archive was truncated.
  if (openFiles > 0 || (fileCount === 0 && signature === 0x0304)) {
    throw new ZipError("corrupt ZIP archive");
  }
  return entries;
}
