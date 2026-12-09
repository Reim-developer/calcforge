/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Minimal ZIP reader (stored + deflate) with a self-contained RFC 1951
 * inflate implementation. Zero dependencies; works in Node and browsers.
 */

class BitReader {
  private pos = 0;
  private bitBuf = 0;
  private bitLen = 0;

  constructor(private readonly data: Uint8Array) {}

  bits(count: number): number {
    while (this.bitLen < count) {
      const byte = this.data[this.pos] ?? 0;
      this.pos += 1;
      this.bitBuf |= byte << this.bitLen;
      this.bitLen += 8;
    }
    const value = this.bitBuf & ((1 << count) - 1);
    this.bitBuf >>= count;
    this.bitLen -= count;
    return value;
  }

  alignToByte(): void {
    const drop = this.bitLen % 8;
    this.bitBuf >>= drop;
    this.bitLen -= drop;
  }
}

interface Huffman {
  readonly counts: Uint16Array;
  readonly symbols: Uint16Array;
}

function buildHuffman(lengths: readonly number[]): Huffman {
  const maxBits = Math.max(0, ...lengths);
  const counts = new Uint16Array(maxBits + 1);
  for (const len of lengths) {
    if (len > 0) counts[len] = (counts[len] ?? 0) + 1;
  }
  const offsets = new Uint16Array(maxBits + 1);
  for (let i = 1; i <= maxBits; i += 1) {
    offsets[i] = (offsets[i - 1] ?? 0) + (counts[i - 1] ?? 0);
  }
  const symbols = new Uint16Array(lengths.filter((l) => l > 0).length);
  for (let sym = 0; sym < lengths.length; sym += 1) {
    const len = lengths[sym] ?? 0;
    if (len > 0) {
      symbols[offsets[len] ?? 0] = sym;
      offsets[len] = (offsets[len] ?? 0) + 1;
    }
  }
  return { counts, symbols };
}

function decodeSymbol(reader: BitReader, huff: Huffman): number {
  let code = 0;
  let first = 0;
  let index = 0;
  for (let len = 1; len < huff.counts.length; len += 1) {
    code = (code << 1) | reader.bits(1);
    const count = huff.counts[len] ?? 0;
    if (code - first < count) {
      return huff.symbols[index + (code - first)] ?? 0;
    }
    index += count;
    first = (first + count) << 1;
  }
  throw new Error("invalid Huffman code in deflate stream");
}

const LENGTH_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131,
  163, 195, 227, 258,
];
const LENGTH_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049,
  3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];
const CLEN_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

export function inflate(data: Uint8Array): Uint8Array {
  const reader = new BitReader(data);
  const out: number[] = [];
  let finalBlock = false;
  while (!finalBlock) {
    finalBlock = reader.bits(1) === 1;
    const type = reader.bits(2);
    if (type === 0) {
      // Stored block: skip to byte boundary.
      reader.alignToByte();
      const len = reader.bits(16);
      reader.bits(16); // NLEN
      for (let i = 0; i < len; i += 1) out.push(reader.bits(8));
    } else if (type === 1 || type === 2) {
      let litHuff: Huffman;
      let distHuff: Huffman;
      if (type === 1) {
        const litLengths = new Array<number>(288).fill(8);
        for (let i = 144; i < 256; i += 1) litLengths[i] = 9;
        for (let i = 256; i < 280; i += 1) litLengths[i] = 7;
        litHuff = buildHuffman(litLengths);
        distHuff = buildHuffman(new Array<number>(32).fill(5));
      } else {
        const hlit = reader.bits(5) + 257;
        const hdist = reader.bits(5) + 1;
        const hclen = reader.bits(4) + 4;
        const clenLengths = new Array<number>(19).fill(0);
        for (let i = 0; i < hclen; i += 1) {
          clenLengths[CLEN_ORDER[i] ?? 0] = reader.bits(3);
        }
        const clenHuff = buildHuffman(clenLengths);
        const lengths: number[] = [];
        while (lengths.length < hlit + hdist) {
          const sym = decodeSymbol(reader, clenHuff);
          if (sym < 16) {
            lengths.push(sym);
          } else if (sym === 16) {
            const prev = lengths[lengths.length - 1] ?? 0;
            const repeat = reader.bits(2) + 3;
            for (let i = 0; i < repeat; i += 1) lengths.push(prev);
          } else if (sym === 17) {
            const repeat = reader.bits(3) + 3;
            for (let i = 0; i < repeat; i += 1) lengths.push(0);
          } else {
            const repeat = reader.bits(7) + 11;
            for (let i = 0; i < repeat; i += 1) lengths.push(0);
          }
        }
        litHuff = buildHuffman(lengths.slice(0, hlit));
        distHuff = buildHuffman(lengths.slice(hlit, hlit + hdist));
      }
      for (;;) {
        const sym = decodeSymbol(reader, litHuff);
        if (sym < 256) {
          out.push(sym);
        } else if (sym === 256) {
          break;
        } else {
          const li = sym - 257;
          const length = (LENGTH_BASE[li] ?? 0) + reader.bits(LENGTH_EXTRA[li] ?? 0);
          const distSym = decodeSymbol(reader, distHuff);
          const dist = (DIST_BASE[distSym] ?? 0) + reader.bits(DIST_EXTRA[distSym] ?? 0);
          const start = out.length - dist;
          if (start < 0) throw new Error("invalid deflate distance");
          for (let i = 0; i < length; i += 1) {
            out.push(out[start + i] ?? 0);
          }
        }
      }
    } else {
      throw new Error("invalid deflate block type");
    }
  }
  return new Uint8Array(out);
}

export interface ZipEntry {
  readonly name: string;
  readonly data: Uint8Array;
}

function readU16(data: Uint8Array, offset: number): number {
  return (data[offset] ?? 0) | ((data[offset + 1] ?? 0) << 8);
}

function readU32(data: Uint8Array, offset: number): number {
  return (
    ((data[offset] ?? 0) |
      ((data[offset + 1] ?? 0) << 8) |
      ((data[offset + 2] ?? 0) << 16) |
      ((data[offset + 3] ?? 0) << 24)) >>>
    0
  );
}

export function unzip(data: Uint8Array): ZipEntry[] {
  // Find End Of Central Directory.
  let eocd = -1;
  for (let i = data.length - 22; i >= 0; i -= 1) {
    if (readU32(data, i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("not a ZIP file (no end of central directory)");
  const count = readU16(data, eocd + 10);
  let offset = readU32(data, eocd + 16);
  const entries: ZipEntry[] = [];
  const decoder = new TextDecoder();
  for (let n = 0; n < count; n += 1) {
    if (readU32(data, offset) !== 0x02014b50) throw new Error("corrupt ZIP central directory");
    const method = readU16(data, offset + 10);
    const compressedSize = readU32(data, offset + 20);
    const nameLen = readU16(data, offset + 28);
    const extraLen = readU16(data, offset + 30);
    const commentLen = readU16(data, offset + 32);
    const localOffset = readU32(data, offset + 42);
    const name = decoder.decode(data.subarray(offset + 46, offset + 46 + nameLen));
    // Local header: skip to data.
    const localNameLen = readU16(data, localOffset + 26);
    const localExtraLen = readU16(data, localOffset + 28);
    const dataStart = localOffset + 30 + localNameLen + localExtraLen;
    const compressed = data.subarray(dataStart, dataStart + compressedSize);
    let content: Uint8Array;
    if (method === 0) content = new Uint8Array(compressed);
    else if (method === 8) content = inflate(compressed);
    else throw new Error(`unsupported ZIP compression method ${method}`);
    entries.push({ name, data: content });
    offset += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}
