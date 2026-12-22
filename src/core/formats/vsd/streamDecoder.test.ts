import { describe, expect, it } from 'vitest';
import { VsdFormatError, type VsdPointer } from './oleReader';
import {
  compressVsdStream,
  decompressVsdStream,
  extractPointerSlice,
  parseVsdChunks,
  parseVsdPointerEntries,
  parseVsdPointerList,
  readF64LE,
  readI32LE,
  readU16LE,
  readU32LE,
} from './streamDecoder';

function writePointer(
  buf: Uint8Array,
  offset: number,
  ptr: { type: number; address: number; offset: number; length: number; format: number },
): void {
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  view.setUint32(offset, ptr.type, true);
  view.setUint32(offset + 4, ptr.address, true);
  view.setUint32(offset + 8, ptr.offset, true);
  view.setUint32(offset + 12, ptr.length, true);
  view.setUint16(offset + 16, ptr.format, true);
}

function buildChunk(
  type: number,
  id: number,
  list: number,
  level: number,
  unknown: number,
  payload: Uint8Array,
  legacy16 = false,
): Uint8Array {
  const headerSize = legacy16 ? 16 : 19;
  const out = new Uint8Array(headerSize + payload.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, type, true);
  view.setUint32(4, id, true);
  view.setUint32(8, list, true);
  view.setUint32(12, payload.length, true);
  if (!legacy16) {
    view.setUint16(16, level, true);
    out[18] = unknown;
  }
  out.set(payload, headerSize);
  return out;
}

describe('binary primitive readers', () => {
  it('reads u16le, u32le, i32le, and f64le accurately including subarray offsets', () => {
    const backing = new Uint8Array(32);
    const view = new DataView(backing.buffer);
    view.setUint16(4, 0xbeef, true);
    view.setUint32(6, 0x89abcdef, true);
    view.setInt32(10, -424242, true);
    view.setFloat64(14, 8.5, true);

    const sub = backing.subarray(4, 22);
    expect(readU16LE(sub, 0)).toBe(0xbeef);
    expect(readU32LE(sub, 2)).toBe(0x89abcdef);
    expect(readI32LE(sub, 6)).toBe(-424242);
    expect(readF64LE(sub, 10)).toBeCloseTo(8.5, 12);
  });

  it('throws VsdFormatError on out-of-bounds primitive reads', () => {
    const buf = new Uint8Array(4);
    expect(() => readU16LE(buf, 3)).toThrow(VsdFormatError);
    expect(() => readU32LE(buf, 1)).toThrow(VsdFormatError);
    expect(() => readI32LE(buf, -1)).toThrow(VsdFormatError);
    expect(() => readF64LE(buf, 0)).toThrow(VsdFormatError);
  });
});

describe('LZSS compressVsdStream / decompressVsdStream', () => {
  it('round-trips empty payload', () => {
    const empty = new Uint8Array(0);
    const compressed = compressVsdStream(empty);
    expect(compressed).toEqual(empty);
    expect(decompressVsdStream(compressed)).toEqual(empty);
  });

  it('round-trips pure literal payload with no repeated runs', () => {
    const raw = new TextEncoder().encode('ABCDEFGHIJKLMNOPQRSTUVWX');
    const compressed = compressVsdStream(raw);
    expect(decompressVsdStream(compressed)).toEqual(raw);
  });

  it('compresses and round-trips highly repetitive and RLE payloads', () => {
    const raw = new Uint8Array(1024);
    raw.fill(0x41);
    const compressed = compressVsdStream(raw);
    expect(compressed.length).toBeLessThan(raw.length / 4);
    expect(decompressVsdStream(compressed)).toEqual(raw);

    const zeroRun = new Uint8Array(512);
    const compressedZeros = compressVsdStream(zeroRun);
    expect(compressedZeros.length).toBeLessThan(zeroRun.length / 4);
    expect(decompressVsdStream(compressedZeros)).toEqual(zeroRun);
  });

  it('round-trips structured repeated text patterns', () => {
    const phrase = 'OpenVisio Pro ShapeSheet Formula=GUARD(Width*0.5)\n';
    const raw = new TextEncoder().encode(phrase.repeat(30));
    const compressed = compressVsdStream(raw);
    expect(compressed.length).toBeLessThan(raw.length);
    expect(decompressVsdStream(compressed)).toEqual(raw);
  });

  it('round-trips large payload exceeding the 4096-byte ring buffer wrap', () => {
    const raw = new Uint8Array(10240);
    // Deterministic PRNG mixed with periodic repeats to exercise ring wrapping & overlapping copies
    let seed = 0x12345678;
    for (let i = 0; i < raw.length; i++) {
      if (i % 512 < 64) {
        raw[i] = i % 7;
      } else if (i % 1024 >= 900) {
        raw[i] = raw[i - 200];
      } else {
        seed = (seed * 1664525 + 1013904223) >>> 0;
        raw[i] = (seed >>> 24) & 0xff;
      }
    }

    const compressed = compressVsdStream(raw);
    expect(decompressVsdStream(compressed)).toEqual(raw);
    expect(decompressVsdStream(compressed, 250)).toEqual(raw.subarray(0, 250));
  });

  it('terminates safely on truncated compressed tokens', () => {
    // Flag byte 0xFF says 8 literals follow, but only 2 bytes are present
    expect(decompressVsdStream(new Uint8Array([0xff, 0x41, 0x42]))).toEqual(
      new Uint8Array([0x41, 0x42]),
    );
    // Flag byte 0x00 says back-reference follows, but only 1 byte is present
    expect(decompressVsdStream(new Uint8Array([0x00, 0x12]))).toEqual(new Uint8Array(0));
  });

  it('respects expectedLength <= 0', () => {
    expect(decompressVsdStream(new Uint8Array([0x01, 0x41]), 0)).toEqual(new Uint8Array(0));
  });
});

describe('extractPointerSlice', () => {
  it('extracts uncompressed and LZSS-compressed slices', () => {
    const raw = new TextEncoder().encode('Visio Page Stream Data '.repeat(12));
    const compressed = compressVsdStream(raw);
    const doc = new Uint8Array(10 + raw.length + compressed.length);
    doc.set(raw, 10);
    doc.set(compressed, 10 + raw.length);

    const rawPtr: VsdPointer = {
      type: 0x15,
      address: 0,
      offset: 10,
      length: raw.length,
      format: 0,
      isCompressed: false,
    };
    const compPtr: VsdPointer = {
      type: 0x14,
      address: 1,
      offset: 10 + raw.length,
      length: compressed.length,
      format: 2,
      isCompressed: true,
    };

    expect(extractPointerSlice(doc, rawPtr)).toEqual(raw);
    expect(extractPointerSlice(doc, compPtr)).toEqual(raw);
  });

  it('returns empty slice for length 0 and throws on out-of-bounds pointer', () => {
    const doc = new Uint8Array(16);
    expect(
      extractPointerSlice(doc, {
        type: 0,
        address: 0,
        offset: 0,
        length: 0,
        format: 0,
        isCompressed: false,
      }),
    ).toEqual(new Uint8Array(0));

    expect(() =>
      extractPointerSlice(doc, {
        type: 0,
        address: 0,
        offset: 10,
        length: 10,
        format: 0,
        isCompressed: false,
      }),
    ).toThrow(VsdFormatError);
  });
});

describe('pointer list parsing', () => {
  it('parses a standard pointer-list stream', () => {
    const listOffset = 8;
    const count = 2;
    const stream = new Uint8Array(listOffset + 8 + count * 18);
    const view = new DataView(stream.buffer);
    view.setUint32(0, listOffset, true);
    view.setUint32(listOffset, count, true);
    view.setUint32(listOffset + 4, 0, true); // unknown

    writePointer(stream, listOffset + 8, {
      type: 0x0d,
      address: 1,
      offset: 100,
      length: 50,
      format: 2,
    });
    writePointer(stream, listOffset + 8 + 18, {
      type: 0x15,
      address: 2,
      offset: 150,
      length: 80,
      format: 0,
    });

    const list = parseVsdPointerList(stream, 11);
    expect(list).toHaveLength(2);
    expect(list[0]).toEqual({
      type: 0x0d,
      address: 1,
      offset: 100,
      length: 50,
      format: 2,
      isCompressed: true,
    });
    expect(list[1]).toEqual({
      type: 0x15,
      address: 2,
      offset: 150,
      length: 80,
      format: 0,
      isCompressed: false,
    });
  });

  it('safely handles malformed offsets, inflated counts, and truncated entries', () => {
    expect(parseVsdPointerList(new Uint8Array(2), 11)).toEqual([]);

    const badOffset = new Uint8Array(12);
    new DataView(badOffset.buffer).setUint32(0, 9999, true);
    expect(parseVsdPointerList(badOffset, 11)).toEqual([]);

    const inflated = new Uint8Array(4 + 8 + 18);
    const view = new DataView(inflated.buffer);
    view.setUint32(0, 4, true);
    view.setUint32(4, 0xffffffff, true); // bogus count
    writePointer(inflated, 12, { type: 0x46, address: 9, offset: 0, length: 4, format: 0 });
    const parsed = parseVsdPointerList(inflated, 11);
    expect(parsed).toHaveLength(1);
    expect(parsed[0].type).toBe(0x46);

    expect(parseVsdPointerEntries(inflated, 12, 5, 11)).toHaveLength(1);
    expect(parseVsdPointerEntries(inflated, -4, 2, 11)).toEqual([]);
  });
});

describe('parseVsdChunks', () => {
  it('parses sequential v11 19-byte framed chunks', () => {
    const p1 = new Uint8Array([0x01, 0x02, 0x03, 0x04]);
    const p2 = new Uint8Array([0xaa, 0xbb]);
    const c1 = buildChunk(0x47, 1, 0, 2, 0x05, p1);
    const c2 = buildChunk(0x87, 2, 1, 3, 0x00, p2);
    const stream = new Uint8Array(c1.length + c2.length);
    stream.set(c1, 0);
    stream.set(c2, c1.length);

    const { chunks, warnings } = parseVsdChunks(stream, 11);
    expect(warnings).toEqual([]);
    expect(chunks).toHaveLength(2);
    expect(chunks[0]).toMatchObject({
      type: 0x47,
      id: 1,
      list: 0,
      dataLength: 4,
      level: 2,
      unknown: 0x05,
      dataOffset: 19,
    });
    expect(chunks[0].data).toEqual(p1);
    expect(chunks[1]).toMatchObject({
      type: 0x87,
      id: 2,
      list: 1,
      dataLength: 2,
      level: 3,
      unknown: 0x00,
      dataOffset: c1.length + 19,
    });
    expect(chunks[1].data).toEqual(p2);
  });

  it('parses v6 standard 19-byte chunks and pre-v6 16-byte fallback chunks', () => {
    const payload = new Uint8Array([10, 20, 30]);
    const v6Stream = buildChunk(0x64, 7, 0, 1, 0, payload, false);
    const v6Res = parseVsdChunks(v6Stream, 6);
    expect(v6Res.warnings).toEqual([]);
    expect(v6Res.chunks[0]).toMatchObject({ type: 0x64, id: 7, level: 1, dataOffset: 19 });
    expect(v6Res.chunks[0].data).toEqual(payload);

    const v5Stream = buildChunk(0x64, 8, 0, 0, 0, payload, true);
    const v5Res = parseVsdChunks(v5Stream, 5);
    expect(v5Res.warnings).toEqual([]);
    expect(v5Res.chunks[0]).toMatchObject({
      type: 0x64,
      id: 8,
      level: 0,
      unknown: 0,
      dataOffset: 16,
    });
    expect(v5Res.chunks[0].data).toEqual(payload);
  });

  it('returns warnings without crashing on truncated chunk header or payload', () => {
    const truncHeader = new Uint8Array(10);
    const resHeader = parseVsdChunks(truncHeader, 11);
    expect(resHeader.chunks).toEqual([]);
    expect(resHeader.warnings).toHaveLength(1);
    expect(resHeader.warnings[0]).toMatch(/truncated.*header/i);

    const goodChunk = buildChunk(0x47, 1, 0, 1, 0, new Uint8Array([1, 2]));
    const badChunk = new Uint8Array(19 + 3);
    const badView = new DataView(badChunk.buffer);
    badView.setUint32(0, 0x89, true);
    badView.setUint32(4, 2, true);
    badView.setUint32(12, 50, true); // claims 50 bytes, only 3 available
    const combined = new Uint8Array(goodChunk.length + badChunk.length);
    combined.set(goodChunk, 0);
    combined.set(badChunk, goodChunk.length);

    const resPayload = parseVsdChunks(combined, 11);
    expect(resPayload.chunks).toHaveLength(1);
    expect(resPayload.warnings).toHaveLength(1);
    expect(resPayload.warnings[0]).toMatch(/truncated.*payload/i);
  });

  it('handles empty stream cleanly', () => {
    expect(parseVsdChunks(new Uint8Array(0), 11)).toEqual({ chunks: [], warnings: [] });
  });
});
