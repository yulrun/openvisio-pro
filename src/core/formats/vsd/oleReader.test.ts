import * as CFB from 'cfb';
import { describe, expect, it } from 'vitest';
import {
  VISIO_MAGIC,
  VSD_HEADER_FILE_LENGTH_OFFSET,
  VSD_HEADER_TRAILER_PTR_OFFSET,
  VSD_HEADER_VERSION_OFFSET,
  VsdFormatError,
  readOleVisioDocument,
  readVsdPointer,
} from './oleReader';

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

function buildVisioDocumentStream(options?: {
  magic?: string;
  version?: number;
  fileLength?: number;
  trailer?: { type: number; address: number; offset: number; length: number; format: number };
  extraPayload?: Uint8Array;
}): Uint8Array {
  const magic = options?.magic ?? VISIO_MAGIC;
  const version = options?.version ?? 11;
  const extraLen = options?.extraPayload?.length ?? 64;
  const totalLen = Math.max(0x36 + extraLen, 0x36);
  const stream = new Uint8Array(totalLen);
  const view = new DataView(stream.buffer);

  for (let i = 0; i < magic.length; i++) {
    stream[i] = magic.charCodeAt(i);
  }
  stream[VSD_HEADER_VERSION_OFFSET] = version;
  view.setUint32(VSD_HEADER_FILE_LENGTH_OFFSET, options?.fileLength ?? totalLen, true);

  writePointer(stream, VSD_HEADER_TRAILER_PTR_OFFSET, options?.trailer ?? {
    type: 0x14,
    address: 0x100,
    offset: 0x36,
    length: extraLen,
    format: 0x02,
  });

  if (options?.extraPayload) {
    stream.set(options.extraPayload, 0x36);
  }

  return stream;
}

function buildSyntheticOleContainer(entries: Array<{ name: string; data: Uint8Array }>): Uint8Array {
  const cfb = CFB.utils.cfb_new();
  for (const entry of entries) {
    CFB.utils.cfb_add(cfb, entry.name, entry.data);
  }
  const written = CFB.write(cfb, { type: 'array' }) as number[] | Uint8Array;
  return written instanceof Uint8Array ? written : Uint8Array.from(written);
}

describe('readVsdPointer', () => {
  it('parses v11 18-byte pointer with compression flag set', () => {
    const buf = new Uint8Array(24);
    writePointer(buf, 4, {
      type: 0x14,
      address: 0x12345678,
      offset: 0x80,
      length: 0x200,
      format: 0x02,
    });

    const ptr = readVsdPointer(buf, 4, 11);
    expect(ptr).toEqual({
      type: 0x14,
      address: 0x12345678,
      offset: 0x80,
      length: 0x200,
      format: 0x02,
      isCompressed: true,
    });
  });

  it('parses v6 18-byte pointer without compression flag', () => {
    const buf = new Uint8Array(18);
    writePointer(buf, 0, {
      type: 0x0d,
      address: 0x10,
      offset: 0x40,
      length: 0x100,
      format: 0x00,
    });

    const ptr = readVsdPointer(buf, 0, 6);
    expect(ptr).toEqual({
      type: 0x0d,
      address: 0x10,
      offset: 0x40,
      length: 0x100,
      format: 0x00,
      isCompressed: false,
    });
  });

  it('handles subarray byteOffset correctly', () => {
    const backing = new Uint8Array(40);
    writePointer(backing, 12, {
      type: 0x1f,
      address: 1,
      offset: 64,
      length: 32,
      format: 0x03,
    });
    const view = backing.subarray(12, 30);
    const ptr = readVsdPointer(view, 0, 11);
    expect(ptr.type).toBe(0x1f);
    expect(ptr.offset).toBe(64);
    expect(ptr.length).toBe(32);
    expect(ptr.isCompressed).toBe(true);
  });

  it('throws VsdFormatError when pointer is truncated or offset is negative', () => {
    expect(() => readVsdPointer(new Uint8Array(17), 0, 11)).toThrow(VsdFormatError);
    expect(() => readVsdPointer(new Uint8Array(30), 15, 6)).toThrow(VsdFormatError);
    expect(() => readVsdPointer(new Uint8Array(30), -1, 11)).toThrow(VsdFormatError);
  });
});

describe('readOleVisioDocument', () => {
  it('extracts a synthetic v11 VisioDocument from an OLE2 container', () => {
    const payload = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]);
    const visioStream = buildVisioDocumentStream({
      version: 11,
      fileLength: 4096,
      trailer: { type: 0x14, address: 0x22, offset: 0x36, length: payload.length, format: 0x02 },
      extraPayload: payload,
    });
    const containerBytes = buildSyntheticOleContainer([
      { name: 'VisioDocument', data: visioStream },
      { name: '\x05SummaryInformation', data: new Uint8Array([1, 2, 3, 4]) },
    ]);

    const doc = readOleVisioDocument(containerBytes);
    expect(doc.version).toBe(11);
    expect(doc.fileLength).toBe(4096);
    expect(doc.isLegacyBinary).toBe(true);
    expect(doc.trailerPointer).toEqual({
      type: 0x14,
      address: 0x22,
      offset: 0x36,
      length: payload.length,
      format: 0x02,
      isCompressed: true,
    });
    expect(doc.stream.length).toBe(visioStream.length);
    expect(doc.stream.subarray(0x36, 0x36 + payload.length)).toEqual(payload);
    expect(doc.streamNames.some((n) => n.toLowerCase().includes('visiodocument'))).toBe(true);
  });

  it('supports v6 version header and LF-only magic terminator', () => {
    const visioStream = buildVisioDocumentStream({
      magic: 'Visio (TM) Drawing\n',
      version: 6,
      trailer: { type: 0x14, address: 0, offset: 0x36, length: 0, format: 0 },
    });
    const containerBytes = buildSyntheticOleContainer([
      { name: 'VisioDocument', data: visioStream },
    ]);

    const doc = readOleVisioDocument(containerBytes);
    expect(doc.version).toBe(6);
    expect(doc.trailerPointer.isCompressed).toBe(false);
  });

  it('falls back to case-insensitive stream lookup for visiodocument', () => {
    const visioStream = buildVisioDocumentStream({ version: 11 });
    const containerBytes = buildSyntheticOleContainer([
      { name: 'visiodocument', data: visioStream },
    ]);

    const doc = readOleVisioDocument(containerBytes);
    expect(doc.version).toBe(11);
    expect(doc.isLegacyBinary).toBe(true);
  });

  it('throws VsdFormatError for non-OLE2 bytes or empty input', () => {
    expect(() => readOleVisioDocument(new Uint8Array(0))).toThrow(VsdFormatError);
    expect(() => readOleVisioDocument(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]))).toThrow(
      /OLE2/,
    );
  });

  it('throws VsdFormatError when OLE2 container lacks VisioDocument', () => {
    const containerBytes = buildSyntheticOleContainer([
      { name: 'OtherStream', data: new Uint8Array([1, 2, 3]) },
    ]);
    expect(() => readOleVisioDocument(containerBytes)).toThrow(/VisioDocument/);
  });

  it('throws VsdFormatError when VisioDocument magic header is invalid', () => {
    const badStream = buildVisioDocumentStream({ magic: 'Not A Visio File  \r\n' });
    const containerBytes = buildSyntheticOleContainer([
      { name: 'VisioDocument', data: badStream },
    ]);
    expect(() => readOleVisioDocument(containerBytes)).toThrow(/magic header/i);
  });

  it('throws VsdFormatError when VisioDocument stream is truncated below 0x36 bytes', () => {
    const truncated = new Uint8Array(32);
    for (let i = 0; i < VISIO_MAGIC.length; i++) {
      truncated[i] = VISIO_MAGIC.charCodeAt(i);
    }
    const containerBytes = buildSyntheticOleContainer([
      { name: 'VisioDocument', data: truncated },
    ]);
    expect(() => readOleVisioDocument(containerBytes)).toThrow(/truncated/i);
  });
});
