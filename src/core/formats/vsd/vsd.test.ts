import * as CFB from 'cfb';
import { describe, expect, it } from 'vitest';
import {
  VSD_CHUNK_ARC_TO,
  VSD_CHUNK_CHAR_IX,
  VSD_CHUNK_COLORS,
  VSD_CHUNK_CONNECTS,
  VSD_CHUNK_DOCUMENT,
  VSD_CHUNK_ELLIPSE,
  VSD_CHUNK_ELLIPTICAL_ARC_TO,
  VSD_CHUNK_FILL,
  VSD_CHUNK_FONTS,
  VSD_CHUNK_FOREIGN,
  VSD_CHUNK_GROUP,
  VSD_CHUNK_GUIDE,
  VSD_CHUNK_INFINITE_LINE,
  VSD_CHUNK_LINE,
  VSD_CHUNK_LINE_TO,
  VSD_CHUNK_MASTER,
  VSD_CHUNK_MOVE_TO,
  VSD_CHUNK_NAME,
  VSD_CHUNK_NURBS_TO,
  VSD_CHUNK_PAGE,
  VSD_CHUNK_PAGE_SHEET,
  VSD_CHUNK_PARA_IX,
  VSD_CHUNK_POLYLINE_TO,
  VSD_CHUNK_SHAPE,
  VSD_CHUNK_SHAPE_DATA,
  VSD_CHUNK_SPLINE_KNOT,
  VSD_CHUNK_SPLINE_START,
  VSD_CHUNK_TEXT,
  VSD_CHUNK_TEXT_BLOCK,
  VSD_CHUNK_TXT_XFORM,
  VSD_CHUNK_USER_DATA,
  VSD_CHUNK_XFORM_1D,
  VSD_CHUNK_XFORM_DATA,
  decodeVsdText,
  parseVsdChunkStream,
  readVsd,
} from './chunkParsers';
import {
  VISIO_MAGIC,
  VSD_HEADER_FILE_LENGTH_OFFSET,
  VSD_HEADER_TRAILER_PTR_OFFSET,
  VSD_HEADER_VERSION_OFFSET,
  VSD_POINTER_SIZE,
} from './oleReader';
import { compressVsdStream, type VsdChunk } from './streamDecoder';

// ---------------------------------------------------------------------------
// Synthetic Binary Fixture Builders
// ---------------------------------------------------------------------------

function concatBytes(parts: readonly Uint8Array[]): Uint8Array {
  let total = 0;
  for (const part of parts) {
    total += part.length;
  }
  const out = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}

function encodeText(text: string, version: number): Uint8Array {
  if (version >= 11) {
    const out = new Uint8Array(text.length * 2);
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i);
      out[i * 2] = code & 0xff;
      out[i * 2 + 1] = (code >> 8) & 0xff;
    }
    return out;
  }
  const out = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) {
    out[i] = text.charCodeAt(i) & 0xff;
  }
  return out;
}

function encodeChunk(
  type: number,
  id: number,
  data: Uint8Array,
  options?: { list?: number; level?: number; unknown?: number },
): Uint8Array {
  const buf = new Uint8Array(19 + data.length);
  const view = new DataView(buf.buffer);
  view.setUint32(0, type, true);
  view.setUint32(4, id, true);
  view.setUint32(8, options?.list ?? 0, true);
  view.setUint32(12, data.length, true);
  view.setUint16(16, options?.level ?? 0, true);
  buf[18] = options?.unknown ?? 0;
  buf.set(data, 19);
  return buf;
}

function makeChunk(
  type: number,
  id: number,
  data: Uint8Array,
  options?: { list?: number; level?: number; unknown?: number },
): VsdChunk {
  return {
    type,
    id,
    list: options?.list ?? 0,
    dataLength: data.length,
    level: options?.level ?? 0,
    unknown: options?.unknown ?? 0,
    dataOffset: 0,
    data,
  };
}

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

function encodeColors(entries: ReadonlyArray<[number, number, number, number]>): Uint8Array {
  const buf = new Uint8Array(4 + entries.length * 4);
  new DataView(buf.buffer).setUint32(0, entries.length, true);
  entries.forEach(([r, g, b, a], idx) => {
    buf[4 + idx * 4] = r;
    buf[4 + idx * 4 + 1] = g;
    buf[4 + idx * 4 + 2] = b;
    buf[4 + idx * 4 + 3] = a;
  });
  return buf;
}

function encodeFonts(entries: ReadonlyArray<[number, string]>, version: number): Uint8Array {
  const parts: Uint8Array[] = [];
  const countBuf = new Uint8Array(4);
  new DataView(countBuf.buffer).setUint32(0, entries.length, true);
  parts.push(countBuf);

  for (const [fontId, name] of entries) {
    const nameBytes = encodeText(name, version);
    const hdr = new Uint8Array(6);
    const view = new DataView(hdr.buffer);
    view.setUint32(0, fontId, true);
    view.setUint16(4, nameBytes.length, true);
    parts.push(hdr, nameBytes);
  }
  return concatBytes(parts);
}

function encodePageSheet(
  width: number,
  height: number,
  pageScale = 1,
  drawingScale = 1,
): Uint8Array {
  const buf = new Uint8Array(32);
  const view = new DataView(buf.buffer);
  view.setFloat64(0, width, true);
  view.setFloat64(8, height, true);
  view.setFloat64(16, pageScale, true);
  view.setFloat64(24, drawingScale, true);
  return buf;
}

function encodeXForm(
  pinX: number,
  pinY: number,
  width: number,
  height: number,
  locPinX: number,
  locPinY: number,
  angle: number,
  flipX = 0,
  flipY = 0,
): Uint8Array {
  const buf = new Uint8Array(58);
  const view = new DataView(buf.buffer);
  view.setFloat64(0, pinX, true);
  view.setFloat64(8, pinY, true);
  view.setFloat64(16, width, true);
  view.setFloat64(24, height, true);
  view.setFloat64(32, locPinX, true);
  view.setFloat64(40, locPinY, true);
  view.setFloat64(48, angle, true);
  buf[56] = flipX;
  buf[57] = flipY;
  return buf;
}

function encodeXForm1D(beginX: number, beginY: number, endX: number, endY: number): Uint8Array {
  const buf = new Uint8Array(32);
  const view = new DataView(buf.buffer);
  view.setFloat64(0, beginX, true);
  view.setFloat64(8, beginY, true);
  view.setFloat64(16, endX, true);
  view.setFloat64(24, endY, true);
  return buf;
}

function encodeLine(
  weightIn: number,
  color: [number, number, number, number],
  pattern: number,
  roundingIn: number,
  beginArrow: number,
  endArrow: number,
): Uint8Array {
  const buf = new Uint8Array(23);
  const view = new DataView(buf.buffer);
  view.setFloat64(0, weightIn, true);
  buf.set(color, 8);
  buf[12] = pattern;
  view.setFloat64(13, roundingIn, true);
  buf[21] = beginArrow;
  buf[22] = endArrow;
  return buf;
}

function encodeFill(
  fg: [number, number, number, number],
  bg: [number, number, number, number],
  pattern: number,
): Uint8Array {
  const buf = new Uint8Array(9);
  buf.set(fg, 0);
  buf.set(bg, 4);
  buf[8] = pattern;
  return buf;
}

function encodeTextBlock(
  left: number,
  right: number,
  top: number,
  bottom: number,
  verticalAlign: number,
): Uint8Array {
  const buf = new Uint8Array(33);
  const view = new DataView(buf.buffer);
  view.setFloat64(0, left, true);
  view.setFloat64(8, right, true);
  view.setFloat64(16, top, true);
  view.setFloat64(24, bottom, true);
  buf[32] = verticalAlign;
  return buf;
}

function encodeFloats(values: readonly number[]): Uint8Array {
  const buf = new Uint8Array(values.length * 8);
  const view = new DataView(buf.buffer);
  values.forEach((v, idx) => view.setFloat64(idx * 8, v, true));
  return buf;
}

function encodeConnect(
  fromSheet: number,
  toSheet: number,
  fromPart: number,
  toPart: number,
): Uint8Array {
  const buf = new Uint8Array(16);
  const view = new DataView(buf.buffer);
  view.setUint32(0, fromSheet, true);
  view.setUint32(4, toSheet, true);
  view.setInt32(8, fromPart, true);
  view.setInt32(12, toPart, true);
  return buf;
}

function encodeCharIx(
  fontId: number,
  color: [number, number, number, number],
  style: number,
  sizeIn: number,
): Uint8Array {
  const buf = new Uint8Array(15);
  const view = new DataView(buf.buffer);
  view.setUint16(0, fontId, true);
  buf.set(color, 2);
  buf[6] = style;
  view.setFloat64(7, sizeIn, true);
  return buf;
}

function encodeParaIx(
  horzAlign: number,
  indFirst: number,
  indLeft: number,
  indRight: number,
): Uint8Array {
  const buf = new Uint8Array(25);
  const view = new DataView(buf.buffer);
  buf[0] = horzAlign;
  view.setFloat64(1, indFirst, true);
  view.setFloat64(9, indLeft, true);
  view.setFloat64(17, indRight, true);
  return buf;
}

function encodeShapeData(
  propType: number,
  name: string,
  label: string,
  value: string,
  version: number,
): Uint8Array {
  const nameBytes = encodeText(name, version);
  const labelBytes = encodeText(label, version);
  const valueBytes = encodeText(value, version);
  const hdr = new Uint8Array(7);
  const view = new DataView(hdr.buffer);
  hdr[0] = propType;
  view.setUint16(1, nameBytes.length, true);
  view.setUint16(3, labelBytes.length, true);
  view.setUint16(5, valueBytes.length, true);
  return concatBytes([hdr, nameBytes, labelBytes, valueBytes]);
}

function encodeUserData(name: string, value: string, version: number): Uint8Array {
  const nameBytes = encodeText(name, version);
  const valueBytes = encodeText(value, version);
  const hdr = new Uint8Array(4);
  const view = new DataView(hdr.buffer);
  view.setUint16(0, nameBytes.length, true);
  view.setUint16(2, valueBytes.length, true);
  return concatBytes([hdr, nameBytes, valueBytes]);
}

function wrapInOleVsd(
  version: number,
  trailerRaw: Uint8Array,
  options?: {
    compressTrailer?: boolean;
    childStreams?: ReadonlyArray<{ type: number; raw: Uint8Array; compress?: boolean }>;
  },
): Uint8Array {
  const headerSize = 0x36;
  const segments: Uint8Array[] = [];
  let cursor = headerSize;

  let trailerBytes = trailerRaw;
  const childEntries: Array<{
    type: number;
    offset: number;
    length: number;
    format: number;
    bytes: Uint8Array;
  }> = [];

  if (options?.childStreams && options.childStreams.length > 0) {
    // First reserve space for child streams right after trailer.
    // Encode trailer pointer list after calculating child offsets.
    const listOffset = 4;
    const pointerListBuf = new Uint8Array(listOffset + 8 + options.childStreams.length * VSD_POINTER_SIZE);
    const plView = new DataView(pointerListBuf.buffer);
    plView.setUint32(0, listOffset, true);
    plView.setUint32(listOffset, options.childStreams.length, true);
    plView.setUint32(listOffset + 4, 0, true);

    const encodedTrailerPlaceholder = options.compressTrailer
      ? compressVsdStream(pointerListBuf)
      : pointerListBuf;
    // Note: child offsets must account for actual compressed trailer length.
    // Compute compressed child streams first, place them after a fixed trailer slot.
    let childCursor = headerSize;
    for (const child of options.childStreams) {
      const childBytes = child.compress ? compressVsdStream(child.raw) : child.raw;
      childEntries.push({
        type: child.type,
        offset: childCursor,
        length: childBytes.length,
        format: child.compress ? 0x02 : 0x00,
        bytes: childBytes,
      });
      childCursor += childBytes.length;
    }

    childEntries.forEach((entry, idx) => {
      writePointer(pointerListBuf, listOffset + 8 + idx * VSD_POINTER_SIZE, {
        type: entry.type,
        address: 0x100 + idx,
        offset: entry.offset,
        length: entry.length,
        format: entry.format,
      });
    });

    void encodedTrailerPlaceholder;
    trailerBytes = options.compressTrailer ? compressVsdStream(pointerListBuf) : pointerListBuf;
    for (const entry of childEntries) {
      segments.push(entry.bytes);
    }
    cursor = childCursor;
  }

  const trailerOffset = cursor;
  segments.push(trailerBytes);
  const totalLen = trailerOffset + trailerBytes.length;

  const header = new Uint8Array(headerSize);
  const hView = new DataView(header.buffer);
  for (let i = 0; i < VISIO_MAGIC.length; i++) {
    header[i] = VISIO_MAGIC.charCodeAt(i);
  }
  header[VSD_HEADER_VERSION_OFFSET] = version;
  hView.setUint32(VSD_HEADER_FILE_LENGTH_OFFSET, totalLen, true);
  writePointer(header, VSD_HEADER_TRAILER_PTR_OFFSET, {
    type: 0x0d,
    address: 0,
    offset: trailerOffset,
    length: trailerBytes.length,
    format: options?.compressTrailer ? 0x02 : 0x00,
  });

  const docStream = concatBytes([header, ...segments]);
  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, '/VisioDocument', docStream);
  const written = CFB.write(cfb, { type: 'array' }) as number[] | Uint8Array;
  return written instanceof Uint8Array ? written : Uint8Array.from(written);
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

describe('decodeVsdText', () => {
  it('decodes UTF-16LE text for v11 and trims trailing NUL characters', () => {
    const raw = concatBytes([encodeText('Café Ω', 11), new Uint8Array([0, 0, 0, 0])]);
    expect(decodeVsdText(raw, 11)).toBe('Café Ω');
  });

  it('decodes Latin-1/codepage text for v6 and trims trailing NUL bytes', () => {
    const raw = new Uint8Array([0x50, 0x72, 0x6f, 0x63, 0x65, 0x73, 0x73, 0x20, 0xe9, 0x00, 0x00]);
    expect(decodeVsdText(raw, 6)).toBe('Process é');
  });

  it('handles empty buffers and odd trailing bytes in v11 safely', () => {
    expect(decodeVsdText(new Uint8Array(0), 11)).toBe('');
    expect(decodeVsdText(new Uint8Array([0x41, 0x00, 0x42]), 11)).toBe('A');
  });
});

describe('readVsd — v11 OLE2 compressed binary with pointer list', () => {
  it('decodes colors, fonts, master, page, shapes, group hierarchy, geometry, text, formatting, data, connector, connects, and unknown chunk warnings', () => {
    const v = 11;

    // Child stream 1: Document tables & Master
    const tableAndMasterChunks = concatBytes([
      encodeChunk(VSD_CHUNK_DOCUMENT, 0, new Uint8Array(0)),
      encodeChunk(VSD_CHUNK_NAME, 0, encodeText('Architecture Diagram', v)),
      encodeChunk(
        VSD_CHUNK_COLORS,
        1,
        encodeColors([
          [0x11, 0x22, 0x33, 0],
          [0xff, 0xee, 0xdd, 0],
          [0x2b, 0x57, 0x9a, 0],
        ]),
      ),
      encodeChunk(
        VSD_CHUNK_FONTS,
        1,
        encodeFonts(
          [
            [0, 'Segoe UI'],
            [5, 'Consolas'],
          ],
          v,
        ),
      ),
      encodeChunk(VSD_CHUNK_MASTER, 2, new Uint8Array(0)),
      encodeChunk(VSD_CHUNK_NAME, 2, encodeText('Server Node', v)),
      encodeChunk(VSD_CHUNK_SHAPE, 10, new Uint8Array(0), { level: 1 }),
      encodeChunk(VSD_CHUNK_NAME, 10, encodeText('ServerBox', v), { level: 1 }),
      encodeChunk(VSD_CHUNK_XFORM_DATA, 10, encodeXForm(0.75, 0.5, 1.5, 1.0, 0.75, 0.5, 0, 0, 0), {
        level: 1,
      }),
    ]);

    // Child stream 2: Page with rich shape, group + child, 1-D connector, connects, and unknown chunk
    const pageChunks = concatBytes([
      encodeChunk(VSD_CHUNK_PAGE, 0, new Uint8Array([0, 0xff, 0xff, 0xff, 0xff])),
      encodeChunk(VSD_CHUNK_NAME, 0, encodeText('Overview', v)),
      encodeChunk(VSD_CHUNK_PAGE_SHEET, 0, encodePageSheet(11, 8.5, 1, 1)),

      // Shape 1: Process rectangle with ArcTo, styling, UTF-16LE text, CharIX, ParaIX, Shape Data, User Data
      encodeChunk(VSD_CHUNK_SHAPE, 1, new Uint8Array([2, 0, 0, 0]), { level: 1 }),
      encodeChunk(VSD_CHUNK_NAME, 1, encodeText('Process.1', v), { level: 1 }),
      encodeChunk(
        VSD_CHUNK_XFORM_DATA,
        1,
        encodeXForm(4.25, 5.5, 2.0, 1.0, 1.0, 0.5, Math.PI / 4, 1, 0),
        { level: 1 },
      ),
      encodeChunk(
        VSD_CHUNK_TXT_XFORM,
        1,
        encodeXForm(1.0, 0.5, 1.8, 0.8, 0.9, 0.4, 0),
        { level: 1 },
      ),
      encodeChunk(VSD_CHUNK_LINE, 1, encodeLine(0.02, [0x2b, 0x57, 0x9a, 0], 1, 0.125, 0, 4), {
        level: 1,
      }),
      encodeChunk(VSD_CHUNK_FILL, 1, encodeFill([0xe8, 0xee, 0xf5, 0], [0xff, 0xff, 0xff, 0], 1), {
        level: 1,
      }),
      encodeChunk(VSD_CHUNK_TEXT_BLOCK, 1, encodeTextBlock(0.1, 0.1, 0.05, 0.05, 1), { level: 1 }),
      encodeChunk(VSD_CHUNK_MOVE_TO, 1, encodeFloats([0, 0]), { level: 1 }),
      encodeChunk(VSD_CHUNK_LINE_TO, 2, encodeFloats([2.0, 0]), { level: 1 }),
      encodeChunk(VSD_CHUNK_ARC_TO, 3, encodeFloats([2.0, 1.0, 0.25]), { level: 1 }),
      encodeChunk(VSD_CHUNK_TEXT, 1, encodeText('API Gateway — v2\0', v), { level: 1 }),
      encodeChunk(VSD_CHUNK_CHAR_IX, 0, encodeCharIx(5, [0x11, 0x22, 0x33, 0], 1, 14 / 72), {
        level: 1,
      }),
      encodeChunk(VSD_CHUNK_PARA_IX, 0, encodeParaIx(2, 0.1, 0.05, 0.05), { level: 1 }),
      encodeChunk(VSD_CHUNK_SHAPE_DATA, 1, encodeShapeData(7, 'Cost', 'Unit Cost', '250.00', v), {
        level: 1,
      }),
      encodeChunk(VSD_CHUNK_USER_DATA, 1, encodeUserData('OwnerTag', 'CoreTeam', v), { level: 1 }),

      // Group 2 with nested child Foreign shape 3
      encodeChunk(VSD_CHUNK_GROUP, 2, new Uint8Array(0), { level: 1 }),
      encodeChunk(VSD_CHUNK_FOREIGN, 3, new Uint8Array(0), { level: 2 }),
      encodeChunk(VSD_CHUNK_GUIDE, 4, new Uint8Array(0), { level: 1 }),

      // 1-D Connector shape 5
      encodeChunk(VSD_CHUNK_SHAPE, 5, new Uint8Array(0), { level: 1 }),
      encodeChunk(VSD_CHUNK_NAME, 5, encodeText('Link.5', v), { level: 1 }),
      encodeChunk(VSD_CHUNK_XFORM_1D, 5, encodeXForm1D(1.0, 2.0, 4.25, 5.5), { level: 1 }),

      // Connects: shape 5 BeginX -> shape 1 PinX; shape 5 EndX -> shape 2 Connections.X1 (toPart 100)
      encodeChunk(
        VSD_CHUNK_CONNECTS,
        1,
        concatBytes([encodeConnect(5, 1, 9, 3), encodeConnect(5, 2, 12, 100)]),
      ),

      // Unknown chunk ID should produce a structured warning without aborting parsing
      encodeChunk(0xfe, 99, new Uint8Array([1, 2, 3, 4])),
    ]);

    const oleBytes = wrapInOleVsd(v, new Uint8Array(0), {
      compressTrailer: true,
      childStreams: [
        { type: 0x0d, raw: tableAndMasterChunks, compress: true },
        { type: 0x14, raw: pageChunks, compress: true },
      ],
    });

    const res = readVsd(oleBytes, 'Network.vsd');
    expect(res.version).toBe(11);
    expect(res.document.metadata.sourceFormat).toBe('vsd');
    expect(res.document.metadata.fileName).toBe('Network.vsd');
    expect(res.document.metadata.title).toBe('Architecture Diagram');

    // Color & Font tables
    expect(res.document.colors[0]).toBe('#112233');
    expect(res.document.colors[1]).toBe('#FFEEDD');
    expect(res.document.colors[2]).toBe('#2B579A');
    expect(res.document.faceNames[0]).toBe('Segoe UI');
    expect(res.document.faceNames[5]).toBe('Consolas');

    // Master & its child shape
    const master = res.document.masters[2];
    expect(master).toBeDefined();
    expect(master.name).toBe('Server Node');
    expect(master.shapes).toHaveLength(1);
    expect(master.shapes[0].name).toBe('ServerBox');
    expect(master.shapes[0].sheet.cells.Width.numericValue).toBeCloseTo(1.5);

    // Page & PageSheet
    expect(res.document.pages).toHaveLength(1);
    const page = res.document.pages[0];
    expect(page.name).toBe('Overview');
    expect(page.sheet.cells.PageWidth.numericValue).toBeCloseTo(11);
    expect(page.sheet.cells.PageHeight.numericValue).toBeCloseTo(8.5);

    // Shapes: Process.1, Group 2 (containing Foreign 3), Guide 4, Connector 5
    expect(page.shapes).toHaveLength(4);
    const proc = page.shapes[0];
    expect(proc.id).toBe(1);
    expect(proc.name).toBe('Process.1');
    expect(proc.masterId).toBe(2);
    expect(proc.sheet.cells.PinX.numericValue).toBeCloseTo(4.25);
    expect(proc.sheet.cells.PinY.numericValue).toBeCloseTo(5.5);
    expect(proc.sheet.cells.Width.numericValue).toBeCloseTo(2.0);
    expect(proc.sheet.cells.Height.numericValue).toBeCloseTo(1.0);
    expect(proc.sheet.cells.LocPinX.numericValue).toBeCloseTo(1.0);
    expect(proc.sheet.cells.LocPinY.numericValue).toBeCloseTo(0.5);
    expect(proc.sheet.cells.Angle.numericValue).toBeCloseTo(Math.PI / 4);
    expect(proc.sheet.cells.FlipX.numericValue).toBe(1);
    expect(proc.sheet.cells.FlipY.numericValue).toBe(0);
    expect(proc.sheet.cells.TxtWidth.numericValue).toBeCloseTo(1.8);
    expect(proc.sheet.cells.LineWeight.numericValue).toBeCloseTo(0.02);
    expect(proc.sheet.cells.LineColor.value).toBe('#2B579A');
    expect(proc.sheet.cells.LinePattern.numericValue).toBe(1);
    expect(proc.sheet.cells.Rounding.numericValue).toBeCloseTo(0.125);
    expect(proc.sheet.cells.BeginArrow.numericValue).toBe(0);
    expect(proc.sheet.cells.EndArrow.numericValue).toBe(4);
    expect(proc.sheet.cells.FillForegnd.value).toBe('#E8EEF5');
    expect(proc.sheet.cells.FillBkgnd.value).toBe('#FFFFFF');
    expect(proc.sheet.cells.FillPattern.numericValue).toBe(1);
    expect(proc.sheet.cells.LeftMargin.numericValue).toBeCloseTo(0.1);
    expect(proc.sheet.cells.VerticalAlign.numericValue).toBe(1);

    // Geometry rows
    const geom = proc.sheet.sections['Geometry:0'];
    expect(geom).toBeDefined();
    expect(geom.rows.map((r) => r.type)).toEqual(['MoveTo', 'LineTo', 'ArcTo']);
    expect(geom.rows[2].cells.A.numericValue).toBeCloseTo(0.25);

    // Text, CharIX, ParaIX
    expect(proc.text).toEqual([{ text: 'API Gateway — v2', cp: 0, pp: 0 }]);
    const charRow = proc.sheet.sections.Character.rows[0];
    expect(charRow.cells.Font.numericValue).toBe(5);
    expect(charRow.cells.Color.value).toBe('#112233');
    expect(charRow.cells.Style.numericValue).toBe(1);
    expect(charRow.cells.Size.numericValue).toBeCloseTo(14 / 72);
    const paraRow = proc.sheet.sections.Paragraph.rows[0];
    expect(paraRow.cells.HorzAlign.numericValue).toBe(2);
    expect(paraRow.cells.IndFirst.numericValue).toBeCloseTo(0.1);

    // Shape Data & User cells
    const propRow = proc.sheet.sections.Property.rows[0];
    expect(propRow.name).toBe('Cost');
    expect(propRow.cells.Label.value).toBe('Unit Cost');
    expect(propRow.cells.Value.value).toBe('250.00');
    expect(propRow.cells.Type.numericValue).toBe(7);

    const userRow = proc.sheet.sections.User.rows[0];
    expect(userRow.name).toBe('OwnerTag');
    expect(userRow.cells.Value.value).toBe('CoreTeam');

    // Group hierarchy & types
    expect(page.shapes[1].type).toBe('Group');
    expect(page.shapes[1].shapes).toHaveLength(1);
    expect(page.shapes[1].shapes[0].type).toBe('Foreign');
    expect(page.shapes[2].type).toBe('Guide');

    // 1-D Connector
    const conn = page.shapes[3];
    expect(conn.name).toBe('Link.5');
    expect(conn.sheet.cells.ObjType.numericValue).toBe(2);
    expect(conn.sheet.cells.BeginX.numericValue).toBeCloseTo(1.0);
    expect(conn.sheet.cells.BeginY.numericValue).toBeCloseTo(2.0);
    expect(conn.sheet.cells.EndX.numericValue).toBeCloseTo(4.25);
    expect(conn.sheet.cells.EndY.numericValue).toBeCloseTo(5.5);

    // Connects
    expect(page.connects).toEqual([
      { fromSheet: 5, fromCell: 'BeginX', fromPart: 9, toSheet: 1, toCell: 'PinX', toPart: 3 },
      {
        fromSheet: 5,
        fromCell: 'EndX',
        fromPart: 12,
        toSheet: 2,
        toCell: 'Connections.X1',
        toPart: 100,
      },
    ]);

    // Unknown chunk warning recorded cleanly
    expect(res.warnings.some((w) => w.includes('0xfe'))).toBe(true);
  });
});

describe('readVsd — v6 uncompressed binary with direct trailer chunks & stencil/template formats', () => {
  it('decodes v6 codepage text directly from an uncompressed trailer stream', () => {
    const v = 6;
    const directChunks = concatBytes([
      encodeChunk(VSD_CHUNK_PAGE, 0, new Uint8Array([0])),
      encodeChunk(VSD_CHUNK_NAME, 0, encodeText('Legacy Page', v)),
      encodeChunk(VSD_CHUNK_SHAPE, 7, new Uint8Array(0), { level: 1 }),
      encodeChunk(VSD_CHUNK_XFORM_DATA, 7, encodeXForm(3.0, 4.0, 2.0, 1.5, 1.0, 0.75, 0), {
        level: 1,
      }),
      encodeChunk(VSD_CHUNK_LINE, 7, encodeLine(0.01, [0, 0, 0, 0], 1, 0, 0, 0), { level: 1 }),
      encodeChunk(VSD_CHUNK_FILL, 7, encodeFill([0xff, 0xcc, 0x00, 0], [0xff, 0xff, 0xff, 0], 1), {
        level: 1,
      }),
      encodeChunk(VSD_CHUNK_TEXT, 7, encodeText('Legacy Café', v), { level: 1 }),
      encodeChunk(VSD_CHUNK_SHAPE_DATA, 7, encodeShapeData(0, 'Note', 'Note', 'v6 ok', v), {
        level: 1,
      }),
    ]);

    const oleBytes = wrapInOleVsd(v, directChunks, { compressTrailer: false });
    const res = readVsd(oleBytes, 'Shapes.vss');

    expect(res.version).toBe(6);
    expect(res.document.metadata.sourceFormat).toBe('vss');
    expect(res.warnings).toEqual([]);
    expect(res.document.pages[0].name).toBe('Legacy Page');
    expect(res.document.pages[0].shapes).toHaveLength(1);
    const shape = res.document.pages[0].shapes[0];
    expect(shape.text).toEqual([{ text: 'Legacy Café', cp: 0, pp: 0 }]);
    expect(shape.sheet.cells.FillForegnd.value).toBe('#FFCC00');
    expect(shape.sheet.sections.Property.rows[0].cells.Value.value).toBe('v6 ok');

    const tplRes = readVsd(oleBytes, 'Flowchart.vst');
    expect(tplRes.document.metadata.sourceFormat).toBe('vst');
  });
});

describe('parseVsdChunkStream — extended geometry & malformed chunk resilience', () => {
  it('decodes Ellipse, EllipticalArcTo, InfiniteLine, PolylineTo, SplineStart, SplineKnot, and NURBSTo rows', () => {
    const polylineData = concatBytes([
      encodeFloats([3, 4]),
      new Uint8Array([2, 0, 0, 0]),
      encodeFloats([1, 1, 2, 3]),
    ]);
    const nurbsData = concatBytes([
      encodeFloats([4, 5, 1, 2, 0, 1]),
      encodeText('NURBS(1,3,0,1)', 11),
    ]);

    const chunks: VsdChunk[] = [
      makeChunk(VSD_CHUNK_PAGE, 0, new Uint8Array(0)),
      makeChunk(VSD_CHUNK_SHAPE, 1, new Uint8Array(0), { level: 1 }),
      makeChunk(VSD_CHUNK_ELLIPSE, 1, encodeFloats([1, 1, 2, 1, 1, 2])),
      makeChunk(VSD_CHUNK_ELLIPTICAL_ARC_TO, 2, encodeFloats([2, 2, 1, 2, 0, 1])),
      makeChunk(VSD_CHUNK_INFINITE_LINE, 3, encodeFloats([0, 0, 1, 1])),
      makeChunk(VSD_CHUNK_POLYLINE_TO, 4, polylineData),
      makeChunk(VSD_CHUNK_SPLINE_START, 5, encodeFloats([0, 0, 1, 0, 1, 1])),
      makeChunk(VSD_CHUNK_SPLINE_KNOT, 6, encodeFloats([2, 2, 0.5])),
      makeChunk(VSD_CHUNK_NURBS_TO, 7, nurbsData),
    ];

    const res = parseVsdChunkStream(chunks, 11);
    expect(res.warnings).toEqual([]);
    const rows = res.document.pages[0].shapes[0].sheet.sections['Geometry:0'].rows;
    expect(rows.map((r) => r.type)).toEqual([
      'Ellipse',
      'EllipticalArcTo',
      'InfiniteLine',
      'PolylineTo',
      'SplineStart',
      'SplineKnot',
      'NURBSTo',
    ]);
    expect(rows[3].cells.A.value).toBe('POLYLINE(0,0,1,1,2,3)');
    expect(rows[6].cells.E.value).toBe('NURBS(1,3,0,1)');
  });

  it('emits structured warnings without throwing on truncated/malformed payloads', () => {
    const short = new Uint8Array([1, 2]);
    const truncatedColors = new Uint8Array([5, 0, 0, 0, 10, 20, 30, 0]);
    const truncatedFont = new Uint8Array([1, 0, 0, 0, 2, 0, 0, 0, 50, 0, 65]);
    const truncatedProp = new Uint8Array([0, 10, 0, 10, 0, 10, 0, 65]);
    const truncatedUser = new Uint8Array([10, 0, 10, 0, 65]);

    const chunks: VsdChunk[] = [
      makeChunk(VSD_CHUNK_COLORS, 1, short),
      makeChunk(VSD_CHUNK_COLORS, 2, truncatedColors),
      makeChunk(VSD_CHUNK_FONTS, 1, truncatedFont),
      makeChunk(VSD_CHUNK_PAGE, 0, new Uint8Array(0)),
      makeChunk(VSD_CHUNK_PAGE_SHEET, 0, short),
      makeChunk(VSD_CHUNK_SHAPE, 1, new Uint8Array(0), { level: 1 }),
      makeChunk(VSD_CHUNK_XFORM_DATA, 1, short),
      makeChunk(VSD_CHUNK_TXT_XFORM, 1, short),
      makeChunk(VSD_CHUNK_XFORM_1D, 1, short),
      makeChunk(VSD_CHUNK_LINE, 1, short),
      makeChunk(VSD_CHUNK_FILL, 1, short),
      makeChunk(VSD_CHUNK_TEXT_BLOCK, 1, short),
      makeChunk(VSD_CHUNK_CONNECTS, 1, short),
      makeChunk(VSD_CHUNK_MOVE_TO, 1, short),
      makeChunk(VSD_CHUNK_ARC_TO, 1, short),
      makeChunk(VSD_CHUNK_ELLIPSE, 1, short),
      makeChunk(VSD_CHUNK_POLYLINE_TO, 1, short),
      makeChunk(VSD_CHUNK_NURBS_TO, 1, short),
      makeChunk(VSD_CHUNK_CHAR_IX, 1, short),
      makeChunk(VSD_CHUNK_PARA_IX, 1, short),
      makeChunk(VSD_CHUNK_SHAPE_DATA, 1, truncatedProp),
      makeChunk(VSD_CHUNK_USER_DATA, 1, truncatedUser),
      makeChunk(0xabcd, 99, short),
    ];

    const res = parseVsdChunkStream(chunks, 11);
    expect(res.document.pages).toHaveLength(1);
    expect(res.warnings.length).toBeGreaterThanOrEqual(20);
    // Partial valid color entry before truncation is preserved
    expect(res.document.colors[0]).toBe('#0A141E');
  });
});
