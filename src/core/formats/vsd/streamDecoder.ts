/**
 * Visio binary stream decompressor (LZSS), pointer-list decoder, chunk framing
 * parser, and little-endian primitive readers for legacy `.vsd`/`.vss`/`.vst`.
 *
 * Pure TypeScript core module: zero React/DOM dependencies.
 */

import {
  VSD_POINTER_SIZE,
  VsdFormatError,
  readVsdPointer,
  type VsdPointer,
} from './oleReader';

/** LZSS ring buffer size (4096 bytes). */
const RING_SIZE = 4096;

/** Bitmask for wrapping indices within the 4096-byte ring buffer. */
const RING_MASK = RING_SIZE - 1;

/** Initial write index into the zero-filled Visio LZSS ring buffer (`N - F = 4096 - 18`). */
const INITIAL_RING_POS = 0xfee;

/** Minimum back-reference match length (encoded as nibble `0`). */
const MIN_MATCH_LEN = 3;

/** Maximum back-reference match length (encoded as nibble `15`). */
const MAX_MATCH_LEN = 18;

/** Standard Visio v6/v11 chunk header size in bytes. */
const CHUNK_HEADER_SIZE_STANDARD = 19;

/** Legacy pre-v6 (v1–v5) chunk header fallback size without `level` (u16) and `unknown` (u8). */
const CHUNK_HEADER_SIZE_LEGACY = 16;

/**
 * Framed binary chunk decoded from a Visio stream.
 */
export interface VsdChunk {
  type: number;
  id: number;
  list: number;
  dataLength: number;
  level: number;
  unknown: number;
  dataOffset: number;
  data: Uint8Array;
}

/**
 * Result returned by `parseVsdChunks`.
 */
export interface VsdChunkParseResult {
  chunks: VsdChunk[];
  warnings: string[];
}

function assertBounds(bytes: Uint8Array, offset: number, size: number, label: string): void {
  if (!Number.isInteger(offset) || offset < 0 || offset + size > bytes.length) {
    throw new VsdFormatError(
      `Out-of-bounds ${label} read at offset ${offset} (need ${size} bytes, length ${bytes.length}).`,
    );
  }
}

/** Reads an unsigned 16-bit little-endian integer with bounds validation. */
export function readU16LE(bytes: Uint8Array, offset: number): number {
  assertBounds(bytes, offset, 2, 'u16le');
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint16(offset, true);
}

/** Reads an unsigned 32-bit little-endian integer with bounds validation. */
export function readU32LE(bytes: Uint8Array, offset: number): number {
  assertBounds(bytes, offset, 4, 'u32le');
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(offset, true);
}

/** Reads a signed 32-bit little-endian integer with bounds validation. */
export function readI32LE(bytes: Uint8Array, offset: number): number {
  assertBounds(bytes, offset, 4, 'i32le');
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getInt32(offset, true);
}

/** Reads an IEEE 754 64-bit little-endian floating-point number with bounds validation. */
export function readF64LE(bytes: Uint8Array, offset: number): number {
  assertBounds(bytes, offset, 8, 'f64le');
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getFloat64(offset, true);
}

/**
 * Decompresses a Visio LZSS-compressed binary sub-stream.
 *
 * Algorithm parameters (`N = 4096`, `F = 18`, `THRESHOLD = 2`):
 * - 4096-byte ring buffer initialized to `0x00`, initial write cursor `pos = 0xFEE`.
 * - Each flag byte governs 8 tokens from LSB (`bit = 0`) to MSB (`bit = 7`):
 *   - `1`: 1-byte literal -> emit byte, store at `ring[pos]`, advance `pos`.
 *   - `0`: 2-byte back-reference `(b1, b2)`:
 *       `addr = b1 | ((b2 & 0xF0) << 4)` (direct 12-bit ring buffer index)
 *       `len  = (b2 & 0x0F) + 3`         (3..18 bytes)
 *     Copy `len` bytes sequentially from `ring[(addr + k) & 0xFFF]`, writing each
 *     emitted byte back into `ring[pos]` (supports RLE/overlapping copies).
 *
 * Terminates safely at EOF or once `expectedLength` bytes have been emitted.
 */
export function decompressVsdStream(compressed: Uint8Array, expectedLength?: number): Uint8Array {
  if (compressed.length === 0 || (expectedLength !== undefined && expectedLength <= 0)) {
    return new Uint8Array(0);
  }

  const ring = new Uint8Array(RING_SIZE);
  let pos = INITIAL_RING_POS;
  const out: number[] = [];
  let inIdx = 0;

  while (inIdx < compressed.length) {
    if (expectedLength !== undefined && out.length >= expectedLength) {
      break;
    }

    const flag = compressed[inIdx++];

    for (let bit = 0; bit < 8; bit++) {
      if (expectedLength !== undefined && out.length >= expectedLength) {
        break;
      }

      if ((flag & (1 << bit)) !== 0) {
        if (inIdx >= compressed.length) {
          return Uint8Array.from(out);
        }
        const byte = compressed[inIdx++];
        out.push(byte);
        ring[pos] = byte;
        pos = (pos + 1) & RING_MASK;
      } else {
        if (inIdx + 1 >= compressed.length) {
          return Uint8Array.from(out);
        }
        const b1 = compressed[inIdx++];
        const b2 = compressed[inIdx++];
        const addr = b1 | ((b2 & 0xf0) << 4);
        const len = (b2 & 0x0f) + MIN_MATCH_LEN;

        for (let k = 0; k < len; k++) {
          if (expectedLength !== undefined && out.length >= expectedLength) {
            break;
          }
          const byte = ring[(addr + k) & RING_MASK];
          out.push(byte);
          ring[pos] = byte;
          pos = (pos + 1) & RING_MASK;
        }
      }
    }
  }

  return Uint8Array.from(out);
}

/**
 * Compresses raw bytes using the exact inverse of `decompressVsdStream`
 * (greedy LZSS encoder over the 4096-byte zero-initialized ring buffer starting at `0xFEE`).
 */
export function compressVsdStream(raw: Uint8Array): Uint8Array {
  if (raw.length === 0) {
    return new Uint8Array(0);
  }

  const ring = new Uint8Array(RING_SIZE);
  let pos = INITIAL_RING_POS;
  const out: number[] = [];
  let i = 0;

  while (i < raw.length) {
    let flag = 0;
    const group: number[] = [];

    for (let bit = 0; bit < 8 && i < raw.length; bit++) {
      const remaining = raw.length - i;
      const maxLen = Math.min(MAX_MATCH_LEN, remaining);
      let bestAddr = 0;
      let bestLen = 0;

      if (maxLen >= MIN_MATCH_LEN) {
        const firstByte = raw[i];
        const secondByte = raw[i + 1];

        for (let addr = 0; addr < RING_SIZE; addr++) {
          if (ring[addr] !== firstByte) {
            continue;
          }

          // Check step k = 1 while accounting for self-overlapping writes at ring[pos].
          const idx1 = (addr + 1) & RING_MASK;
          const b1 = ((idx1 - pos) & RING_MASK) === 0 ? raw[i] : ring[idx1];
          if (b1 !== secondByte) {
            continue;
          }

          let len = 2;
          while (len < maxLen) {
            const idx = (addr + len) & RING_MASK;
            const writeStep = (idx - pos) & RING_MASK;
            const candidate = writeStep < len ? raw[i + writeStep] : ring[idx];
            if (candidate !== raw[i + len]) {
              break;
            }
            len++;
          }

          if (len > bestLen) {
            bestLen = len;
            bestAddr = addr;
            if (bestLen === maxLen) {
              break;
            }
          }
        }
      }

      if (bestLen >= MIN_MATCH_LEN) {
        // Flag bit remains 0 for a 2-byte back-reference token.
        group.push(bestAddr & 0xff);
        group.push(((bestAddr >> 4) & 0xf0) | ((bestLen - MIN_MATCH_LEN) & 0x0f));

        for (let k = 0; k < bestLen; k++) {
          ring[pos] = raw[i + k];
          pos = (pos + 1) & RING_MASK;
        }
        i += bestLen;
      } else {
        flag |= 1 << bit;
        const byte = raw[i++];
        group.push(byte);
        ring[pos] = byte;
        pos = (pos + 1) & RING_MASK;
      }
    }

    out.push(flag);
    for (let g = 0; g < group.length; g++) {
      out.push(group[g]);
    }
  }

  return Uint8Array.from(out);
}

/**
 * Slices a sub-stream referenced by `pointer` from `docStream`, decompressing it
 * via LZSS when `pointer.isCompressed` is true.
 */
export function extractPointerSlice(docStream: Uint8Array, pointer: VsdPointer): Uint8Array {
  if (pointer.length === 0) {
    return new Uint8Array(0);
  }

  if (
    !Number.isInteger(pointer.offset) ||
    !Number.isInteger(pointer.length) ||
    pointer.offset < 0 ||
    pointer.length < 0 ||
    pointer.offset + pointer.length > docStream.length
  ) {
    throw new VsdFormatError(
      `Pointer slice out of bounds: offset=${pointer.offset}, length=${pointer.length}, streamLength=${docStream.length}.`,
    );
  }

  const rawSlice = docStream.subarray(pointer.offset, pointer.offset + pointer.length);
  if (pointer.isCompressed) {
    return decompressVsdStream(rawSlice);
  }
  return Uint8Array.from(rawSlice);
}

/**
 * Reads up to `count` sequential 18-byte `VsdPointer` records starting at `startOffset`.
 * Stops safely without throwing if the buffer ends before `count` records are available.
 */
export function parseVsdPointerEntries(
  bytes: Uint8Array,
  startOffset: number,
  count: number,
  version: number,
): VsdPointer[] {
  if (!Number.isInteger(startOffset) || startOffset < 0 || !Number.isInteger(count) || count <= 0) {
    return [];
  }

  if (startOffset >= bytes.length) {
    return [];
  }

  const available = Math.floor((bytes.length - startOffset) / VSD_POINTER_SIZE);
  const safeCount = Math.min(count, available);
  const entries: VsdPointer[] = [];

  for (let i = 0; i < safeCount; i++) {
    entries.push(readVsdPointer(bytes, startOffset + i * VSD_POINTER_SIZE, version));
  }

  return entries;
}

/**
 * Parses a Visio pointer-list stream:
 * - `0x00`: `listOffset` (`u32le`) pointing to the pointer-list header
 * - `listOffset + 0`: `count` (`u32le`) number of entries
 * - `listOffset + 4`: 4-byte unknown/reserved field (skipped)
 * - `listOffset + 8`: `count` sequential 18-byte `VsdPointer` entries
 *
 * Handles malformed/truncated offsets and inflated counts safely without crashing.
 */
export function parseVsdPointerList(stream: Uint8Array, version: number): VsdPointer[] {
  if (stream.length < 4) {
    return [];
  }

  const listOffset = readU32LE(stream, 0);
  if (listOffset + 8 > stream.length) {
    return [];
  }

  const count = readU32LE(stream, listOffset);
  const entriesStart = listOffset + 8;
  return parseVsdPointerEntries(stream, entriesStart, count, version);
}

/**
 * Parses a real Visio v11 pointer-list stream (`format & 0xf0 === 0x50`).
 *
 * Real Visio 2003–2010 (v11) files use two pointer-list header layouts:
 * - Uncompressed `0x50` / `0x54` lists (`PagesList`, `MastersList`, `NameList`):
 *   `u32[0]` is `listOffset`; at `listOffset`: `count (u32le)`, `unk (u32le)`,
 *   followed by `count` 18-byte `VsdPointer` entries.
 * - Compressed `0x52` trailer streams:
 *   `u32[4]` is `pOff` (offset of a 4-byte reserved zero before `count`);
 *   at `pOff + 4`: `count (u32le)`, `unk (u32le)`, followed by entries at `pOff + 12`.
 */
export function parseVsdV11PointerList(
  stream: Uint8Array,
  version: number,
  options?: { isTrailer?: boolean; maxDocLength?: number },
): VsdPointer[] {
  if (stream.length < 12) {
    return [];
  }

  const maxDocLength = options?.maxDocLength;
  const isPlausible = (entries: VsdPointer[]): boolean => {
    if (entries.length === 0) {
      return false;
    }
    if (maxDocLength === undefined) {
      return entries.some((p) => p.length > 0);
    }
    return entries.some(
      (p) => p.length > 0 && p.offset >= 0x36 && p.offset + p.length <= maxDocLength,
    );
  };

  if (options?.isTrailer) {
    const pOff = readU32LE(stream, 4);
    if (pOff + 12 <= stream.length && readU32LE(stream, pOff) === 0) {
      const count = readU32LE(stream, pOff + 4);
      if (count > 0 && count <= 100_000) {
        const entries = parseVsdPointerEntries(stream, pOff + 12, count, version);
        if (isPlausible(entries)) {
          return entries;
        }
      }
    }
  }

  const listOffset = readU32LE(stream, 0);
  if (listOffset + 8 <= stream.length) {
    const count = readU32LE(stream, listOffset);
    if (count > 0 && count <= 100_000) {
      const entries = parseVsdPointerEntries(stream, listOffset + 8, count, version);
      if (isPlausible(entries)) {
        return entries;
      }
    }
  }

  // Fallback for compressed non-trailer `0x52` pointer-list streams where u32[8] holds listOffset.
  if (readU32LE(stream, 4) === 0x100) {
    const altOffset = readU32LE(stream, 8);
    if (altOffset + 8 <= stream.length) {
      const count = readU32LE(stream, altOffset);
      if (count > 0 && count <= 100_000) {
        const entries = parseVsdPointerEntries(stream, altOffset + 8, count, version);
        if (isPlausible(entries)) {
          return entries;
        }
      }
    }
  }

  return [];
}

/**
 * Walks chunks inside a real Visio v11 stream (e.g. `0x15` page streams, `0x1a` name tables),
 * probing for the 0/4/8/12-byte trailing separator that Visio 2003–2010 emits after chunk payloads.
 *
 * Uses `[12, 8, 4, 0]` when `list !== 0` and `[0, 4, 8, 12]` when `list === 0`.
 */
export function parseVsdV11Chunks(stream: Uint8Array, version = 11): VsdChunkParseResult {
  const chunks: VsdChunk[] = [];
  const warnings: string[] = [];

  if (stream.length === 0) {
    return { chunks, warnings };
  }

  const headerSize = CHUNK_HEADER_SIZE_STANDARD;
  let offset = 0;

  while (offset < stream.length) {
    const remaining = stream.length - offset;
    if (remaining < headerSize) {
      warnings.push(
        `Truncated VSD v${version} chunk header at offset ${offset}: ${remaining} byte(s) remaining, expected ${headerSize}.`,
      );
      break;
    }

    const type = readU32LE(stream, offset);
    const id = readU32LE(stream, offset + 4);
    const list = readU32LE(stream, offset + 8);
    const dataLength = readU32LE(stream, offset + 12);
    const level = readU16LE(stream, offset + 16);
    const unknown = stream[offset + 18];
    const dataOffset = offset + headerSize;

    if (dataLength > stream.length - dataOffset) {
      warnings.push(
        `Truncated VSD v${version} chunk payload for type 0x${type.toString(16)} (id=${id}) at offset ${offset}: declares dataLength=${dataLength}, but only ${stream.length - dataOffset} byte(s) remain.`,
      );
      break;
    }

    chunks.push({
      type,
      id,
      list,
      dataLength,
      level,
      unknown,
      dataOffset,
      data: stream.subarray(dataOffset, dataOffset + dataLength),
    });

    const nextBase = dataOffset + dataLength;
    if (nextBase === stream.length) {
      break;
    }

    const probes = list !== 0 ? [12, 8, 4, 0] : [0, 4, 8, 12];
    let nextOffset = -1;
    for (const sep of probes) {
      const cand = nextBase + sep;
      if (cand === stream.length) {
        nextOffset = cand;
        break;
      }
      if (cand + headerSize <= stream.length) {
        const nextType = readU32LE(stream, cand);
        const nextDataLen = readU32LE(stream, cand + 12);
        const nextLevel = readU16LE(stream, cand + 16);
        if (
          nextType > 0 &&
          nextType <= 0x250 &&
          nextLevel <= 15 &&
          nextDataLen <= stream.length - (cand + headerSize)
        ) {
          nextOffset = cand;
          break;
        }
      }
    }

    if (nextOffset < 0) {
      warnings.push(
        `Unable to locate next VSD v${version} chunk header after type 0x${type.toString(16)} (id=${id}, list=${list}) at offset ${nextBase}.`,
      );
      break;
    }

    offset = nextOffset;
  }

  return { chunks, warnings };
}

/**
 * Parses sequential framed chunks from a decompressed Visio binary stream.
 *
 * Header layouts:
 * - Standard v6 / v11 (19 bytes): `type (u32le)`, `id (u32le)`, `list (u32le)`,
 *   `dataLength (u32le)`, `level (u16le)`, `unknown (u8)`.
 * - Legacy pre-v6 fallback (16 bytes, when `version > 0 && version < 6`):
 *   `type (u32le)`, `id (u32le)`, `list (u32le)`, `dataLength (u32le)`, with
 *   `level = 0` and `unknown = 0`.
 *
 * Stops gracefully with a structured warning if a header or payload is truncated.
 */
export function parseVsdChunks(stream: Uint8Array, version: number): VsdChunkParseResult {
  const chunks: VsdChunk[] = [];
  const warnings: string[] = [];

  if (stream.length === 0) {
    return { chunks, warnings };
  }

  const useLegacyHeader = version > 0 && version < 6;
  const headerSize = useLegacyHeader ? CHUNK_HEADER_SIZE_LEGACY : CHUNK_HEADER_SIZE_STANDARD;
  let offset = 0;

  while (offset < stream.length) {
    const remaining = stream.length - offset;
    if (remaining < headerSize) {
      warnings.push(
        `Truncated VSD v${version} chunk header at offset ${offset}: ${remaining} byte(s) remaining, expected ${headerSize}.`,
      );
      break;
    }

    const type = readU32LE(stream, offset);
    const id = readU32LE(stream, offset + 4);
    const list = readU32LE(stream, offset + 8);
    const dataLength = readU32LE(stream, offset + 12);
    const level = useLegacyHeader ? 0 : readU16LE(stream, offset + 16);
    const unknown = useLegacyHeader ? 0 : stream[offset + 18];
    const dataOffset = offset + headerSize;

    if (dataLength > stream.length - dataOffset) {
      warnings.push(
        `Truncated VSD v${version} chunk payload for type 0x${type.toString(16)} (id=${id}) at offset ${offset}: declares dataLength=${dataLength}, but only ${stream.length - dataOffset} byte(s) remain.`,
      );
      break;
    }

    const data = stream.subarray(dataOffset, dataOffset + dataLength);
    chunks.push({
      type,
      id,
      list,
      dataLength,
      level,
      unknown,
      dataOffset,
      data,
    });

    offset = dataOffset + dataLength;
  }

  return { chunks, warnings };
}
