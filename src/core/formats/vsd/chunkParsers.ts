/**
 * Legacy binary Visio (`.vsd`, `.vss`, `.vst`) chunk parsers and unified reader
 * mapping decoded binary chunks into the canonical `VDocument` model.
 *
 * Pure TypeScript core module: zero React/DOM dependencies.
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP,
 * angles in Radians (RAD), counter-clockwise.
 */

import {
  createCell,
  createDocument,
  createMaster,
  createPage,
  createShape,
} from '@/core/document/factory';
import type {
  VConnect,
  VDocument,
  VDocumentMetadata,
  VMaster,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
  VShapeType,
} from '@/types/visio';
import { readOleVisioDocument, type VsdPointer } from './oleReader';
import {
  extractPointerSlice,
  parseVsdChunks,
  parseVsdPointerList,
  parseVsdV11Chunks,
  parseVsdV11PointerList,
  readF64LE,
  readI32LE,
  readU16LE,
  readU32LE,
  type VsdChunk,
} from './streamDecoder';

// ---------------------------------------------------------------------------
// VSD Chunk Type ID Constants (cross-referenced with docs/VISIO_FILE_FORMATS.md)
// ---------------------------------------------------------------------------

export const VSD_CHUNK_DOCUMENT = 0x0d;
export const VSD_CHUNK_NAME = 0x0e;
export const VSD_CHUNK_PAGE = 0x14;
export const VSD_CHUNK_PAGE_SHEET = 0x15;
export const VSD_CHUNK_COLORS = 0x18;
export const VSD_CHUNK_FONTS = 0x19;

export const VSD_CHUNK_MASTER = 0x46;
export const VSD_CHUNK_SHAPE = 0x47;
export const VSD_CHUNK_GROUP = 0x48;
export const VSD_CHUNK_FOREIGN = 0x4a;
export const VSD_CHUNK_GUIDE = 0x4d;

export const VSD_CHUNK_XFORM_DATA = 0x64;
export const VSD_CHUNK_TXT_XFORM = 0x65;
export const VSD_CHUNK_XFORM_1D = 0x66;
export const VSD_CHUNK_LINE = 0x68;
export const VSD_CHUNK_FILL = 0x69;
export const VSD_CHUNK_TEXT_BLOCK = 0x6a;
export const VSD_CHUNK_CONNECTS = 0x6e;

export const VSD_CHUNK_MOVE_TO = 0x83;
export const VSD_CHUNK_LINE_TO = 0x84;
export const VSD_CHUNK_ARC_TO = 0x85;
export const VSD_CHUNK_TEXT = 0x87;
export const VSD_CHUNK_CHAR_IX = 0x89;
export const VSD_CHUNK_PARA_IX = 0x8a;
export const VSD_CHUNK_INFINITE_LINE = 0x8b;
export const VSD_CHUNK_ELLIPSE = 0x8c;
export const VSD_CHUNK_ELLIPTICAL_ARC_TO = 0x8d;
export const VSD_CHUNK_POLYLINE_TO = 0x91;
export const VSD_CHUNK_SHAPE_DATA = 0x92;
export const VSD_CHUNK_USER_DATA = 0x93;
export const VSD_CHUNK_SPLINE_START = 0x94;
export const VSD_CHUNK_SPLINE_KNOT = 0x95;
export const VSD_CHUNK_NURBS_TO = 0x9c;

/** Result returned by `parseVsdChunkStream` and `readVsd`. */
export interface VsdReadResult {
  document: VDocument;
  version: number;
  warnings: string[];
}

// ---------------------------------------------------------------------------
// Text & Color Decoding Helpers
// ---------------------------------------------------------------------------

/**
 * Decodes raw Visio text bytes into a JavaScript string:
 * - `version >= 11` (Visio 2003–2010): UTF-16LE
 * - `version < 11` (Visio 5–2002): single-byte Latin-1 / codepage
 *
 * Trims trailing NUL (`\0`) characters safely.
 */
export function decodeVsdText(data: Uint8Array, version: number): string {
  if (data.length === 0) {
    return '';
  }

  let result = '';
  if (version >= 11) {
    const pairLen = data.length - (data.length % 2);
    for (let i = 0; i < pairLen; i += 2) {
      const codeUnit = data[i] | (data[i + 1] << 8);
      result += String.fromCharCode(codeUnit);
    }
  } else {
    for (let i = 0; i < data.length; i++) {
      result += String.fromCharCode(data[i]);
    }
  }

  let end = result.length;
  while (end > 0 && result.charCodeAt(end - 1) === 0) {
    end--;
  }
  return end === result.length ? result : result.slice(0, end);
}

function byteToHex(value: number): string {
  return value.toString(16).toUpperCase().padStart(2, '0');
}

function formatRgbHex(r: number, g: number, b: number): string {
  return `#${byteToHex(r)}${byteToHex(g)}${byteToHex(b)}`;
}

/**
 * Reads a 4-byte RGBA color entry.
 * If the 4th byte (`flag`) is `0xFF`, `r` is interpreted as an index into `colors`.
 * Otherwise `(r, g, b)` is formatted directly as `#RRGGBB`.
 */
function readColorRgba(data: Uint8Array, offset: number, colors: Record<number, string>): string {
  const r = data[offset];
  const g = data[offset + 1];
  const b = data[offset + 2];
  const flag = data[offset + 3];
  if (flag === 0xff && colors[r] !== undefined) {
    return colors[r];
  }
  return formatRgbHex(r, g, b);
}

function detectSourceFormat(fileName: string): VDocumentMetadata['sourceFormat'] {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.vss')) {
    return 'vss';
  }
  if (lower.endsWith('.vst')) {
    return 'vst';
  }
  return 'vsd';
}

function stripFileExtension(fileName: string): string {
  const base = fileName.split(/[\\/]/).pop() ?? fileName;
  const dot = base.lastIndexOf('.');
  return dot > 0 ? base.slice(0, dot) : base;
}

function ensureSection(sheet: VShapeSheet, key: string, name: string, index?: number): VSection {
  const existing = sheet.sections[key];
  if (existing) {
    return existing;
  }
  const section: VSection = {
    name,
    cells: {},
    rows: [],
  };
  if (index !== undefined) {
    section.index = index;
  }
  sheet.sections[key] = section;
  return section;
}

function ensureGeometrySection(sheet: VShapeSheet): VSection {
  const key = 'Geometry:0';
  const existing = sheet.sections[key];
  if (existing) {
    return existing;
  }
  const section: VSection = {
    name: 'Geometry',
    index: 0,
    cells: {
      NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
    },
    rows: [],
  };
  sheet.sections[key] = section;
  return section;
}

function mapFromPartToCell(fromPart: number): string {
  if (fromPart === 9) {
    return 'BeginX';
  }
  if (fromPart === 12) {
    return 'EndX';
  }
  return '';
}

function mapToPartToCell(toPart: number): string {
  if (toPart === 3) {
    return 'PinX';
  }
  if (toPart >= 100) {
    return `Connections.X${toPart - 99}`;
  }
  return 'PinX';
}

function mapShapeChunkType(chunkType: number): VShapeType {
  switch (chunkType) {
    case VSD_CHUNK_GROUP:
      return 'Group';
    case VSD_CHUNK_FOREIGN:
      return 'Foreign';
    case VSD_CHUNK_GUIDE:
      return 'Guide';
    default:
      return 'Shape';
  }
}

// ---------------------------------------------------------------------------
// Chunk Stream Parser
// ---------------------------------------------------------------------------

/**
 * Parses an ordered stream of framed VSD chunks into a canonical `VDocument`.
 * Never throws on truncated/malformed chunk payloads or unknown chunk IDs;
 * records structured diagnostic messages in `warnings` and continues cleanly.
 */
export function parseVsdChunkStream(
  chunks: readonly VsdChunk[],
  version: number,
  fileName = 'Drawing.vsd',
): VsdReadResult {
  const warnings: string[] = [];
  const sourceFormat = detectSourceFormat(fileName);
  const defaultTitle = stripFileExtension(fileName) || 'Drawing1';

  const pages: VPage[] = [];
  const masters: Record<number, VMaster> = {};
  const colors: Record<number, string> = {};
  const faceNames: Record<number, string> = {};

  const doc = createDocument({
    title: defaultTitle,
    fileName,
    sourceFormat,
    pages,
    masters,
  });

  // Preserve factory defaults as fallbacks while allowing parsed tables to override/extend.
  Object.assign(colors, doc.colors);
  Object.assign(faceNames, doc.faceNames);
  doc.colors = colors;
  doc.faceNames = faceNames;

  let activeContainer: 'page' | 'master' | null = null;
  let currentPage: VPage | null = null;
  let currentMaster: VMaster | null = null;
  let currentShape: VShape | null = null;
  let shapeStack: Array<{ level: number; shape: VShape }> = [];

  const ensureCurrentPage = (): VPage => {
    if (!currentPage) {
      currentPage = createPage({ id: 0, name: 'Page-1' });
      pages.push(currentPage);
    }
    return currentPage;
  };

  const getActiveSheet = (chunkLabel: string, chunkId: number): VShapeSheet | null => {
    if (currentShape) {
      return currentShape.sheet;
    }
    if (activeContainer === 'master' && currentMaster) {
      return currentMaster.pageSheet;
    }
    if (currentPage) {
      return currentPage.sheet;
    }
    warnings.push(
      `VSD chunk ${chunkLabel} (id=${chunkId}) appeared with no active shape, master, or page.`,
    );
    return null;
  };

  const appendGeometryRow = (
    chunk: VsdChunk,
    rowType: string,
    cellNames: readonly string[],
    label: string,
  ): void => {
    const requiredBytes = cellNames.length * 8;
    if (chunk.data.length < requiredBytes) {
      warnings.push(
        `Truncated VSD ${label} chunk (id=${chunk.id}): need ${requiredBytes} byte(s), got ${chunk.data.length}.`,
      );
      return;
    }

    const sheet = getActiveSheet(label, chunk.id);
    if (!sheet) {
      return;
    }

    const section = ensureGeometrySection(sheet);
    const cells: VRow['cells'] = {};
    for (let i = 0; i < cellNames.length; i++) {
      const name = cellNames[i];
      cells[name] = createCell(name, readF64LE(chunk.data, i * 8), { unit: 'IN' });
    }

    section.rows.push({
      index: section.rows.length + 1,
      type: rowType,
      cells,
    });
  };

  for (const chunk of chunks) {
    const { type, id, level, data } = chunk;

    switch (type) {
      case VSD_CHUNK_DOCUMENT: {
        activeContainer = null;
        currentShape = null;
        shapeStack = [];
        break;
      }

      case VSD_CHUNK_NAME: {
        const text = decodeVsdText(data, version);
        if (currentShape) {
          currentShape.name = text;
          currentShape.nameU = text;
        } else if (activeContainer === 'master' && currentMaster) {
          currentMaster.name = text;
          currentMaster.nameU = text;
        } else if (currentPage) {
          currentPage.name = text;
          currentPage.nameU = text;
        } else if (text.length > 0) {
          doc.metadata.title = text;
        }
        break;
      }

      case VSD_CHUNK_COLORS: {
        if (data.length < 4) {
          warnings.push(`Truncated VSD COLORS chunk (id=${id}): need >= 4 bytes, got ${data.length}.`);
          break;
        }
        const declaredCount = readU32LE(data, 0);
        const availableCount = Math.floor((data.length - 4) / 4);
        if (declaredCount > availableCount) {
          warnings.push(
            `Truncated VSD COLORS chunk (id=${id}): declares ${declaredCount} color(s), only ${availableCount} fit in ${data.length} bytes.`,
          );
        }
        const count = Math.min(declaredCount, availableCount);
        for (let i = 0; i < count; i++) {
          const offset = 4 + i * 4;
          colors[i] = formatRgbHex(data[offset], data[offset + 1], data[offset + 2]);
        }
        break;
      }

      case VSD_CHUNK_FONTS: {
        if (data.length < 4) {
          warnings.push(`Truncated VSD FONTS chunk (id=${id}): need >= 4 bytes, got ${data.length}.`);
          break;
        }
        const count = readU32LE(data, 0);
        let offset = 4;
        for (let i = 0; i < count; i++) {
          if (offset + 6 > data.length) {
            warnings.push(
              `Truncated VSD FONTS entry #${i} (id=${id}) at offset ${offset}: buffer length ${data.length}.`,
            );
            break;
          }
          const fontId = readU32LE(data, offset);
          const nameByteLen = readU16LE(data, offset + 4);
          offset += 6;
          if (offset + nameByteLen > data.length) {
            warnings.push(
              `Truncated VSD FONTS name for fontId=${fontId} (id=${id}): declares ${nameByteLen} byte(s), only ${data.length - offset} remain.`,
            );
            break;
          }
          faceNames[fontId] = decodeVsdText(data.subarray(offset, offset + nameByteLen), version);
          offset += nameByteLen;
        }
        break;
      }

      case VSD_CHUNK_PAGE: {
        const isBackground = data.length >= 1 ? data[0] !== 0 : false;
        let backPageId: number | undefined;
        if (data.length >= 5) {
          const rawBackPageId = readU32LE(data, 1);
          if (rawBackPageId !== 0xffffffff) {
            backPageId = rawBackPageId;
          }
        }
        const page = createPage({
          id,
          name: `Page-${id + 1}`,
          isBackground,
          backPageId,
        });
        pages.push(page);
        currentPage = page;
        currentMaster = null;
        activeContainer = 'page';
        currentShape = null;
        shapeStack = [];
        break;
      }

      case VSD_CHUNK_PAGE_SHEET: {
        const sheet =
          activeContainer === 'master' && currentMaster
            ? currentMaster.pageSheet
            : ensureCurrentPage().sheet;

        if (data.length === 0) {
          break;
        }
        if (data.length < 16) {
          warnings.push(
            `Truncated VSD PAGE_SHEET chunk (id=${id}): need >= 16 bytes for PageWidth/PageHeight, got ${data.length}.`,
          );
          break;
        }
        sheet.cells.PageWidth = createCell('PageWidth', readF64LE(data, 0), { unit: 'IN' });
        sheet.cells.PageHeight = createCell('PageHeight', readF64LE(data, 8), { unit: 'IN' });
        if (data.length >= 24) {
          sheet.cells.PageScale = createCell('PageScale', readF64LE(data, 16), { unit: 'IN' });
        }
        if (data.length >= 32) {
          sheet.cells.DrawingScale = createCell('DrawingScale', readF64LE(data, 24), { unit: 'IN' });
        }
        break;
      }

      case VSD_CHUNK_MASTER: {
        const master = createMaster({
          id,
          name: `Master.${id}`,
        });
        masters[id] = master;
        currentMaster = master;
        activeContainer = 'master';
        currentShape = null;
        shapeStack = [];
        break;
      }

      case VSD_CHUNK_SHAPE:
      case VSD_CHUNK_GROUP:
      case VSD_CHUNK_FOREIGN:
      case VSD_CHUNK_GUIDE: {
        const shapeType = mapShapeChunkType(type);
        let masterId: number | undefined;
        if (data.length >= 4) {
          const rawMasterId = readU32LE(data, 0);
          if (rawMasterId !== 0 && rawMasterId !== 0xffffffff) {
            masterId = rawMasterId;
          }
        }

        const shape = createShape({
          id,
          name: `Sheet.${id}`,
          type: shapeType,
          geometry: 'none',
          masterId,
        });

        while (shapeStack.length > 0 && shapeStack[shapeStack.length - 1].level >= level) {
          shapeStack.pop();
        }

        const parentEntry = shapeStack.length > 0 ? shapeStack[shapeStack.length - 1] : null;
        if (parentEntry && parentEntry.shape.type === 'Group') {
          parentEntry.shape.shapes.push(shape);
        } else if (activeContainer === 'master' && currentMaster) {
          currentMaster.shapes.push(shape);
        } else {
          ensureCurrentPage().shapes.push(shape);
        }

        shapeStack.push({ level, shape });
        currentShape = shape;
        break;
      }

      case VSD_CHUNK_XFORM_DATA: {
        if (data.length < 32) {
          warnings.push(
            `Truncated VSD XFORM_DATA chunk (id=${id}): need >= 32 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('XFORM_DATA', id);
        if (!sheet) {
          break;
        }

        const pinX = readF64LE(data, 0);
        const pinY = readF64LE(data, 8);
        const width = readF64LE(data, 16);
        const height = readF64LE(data, 24);
        sheet.cells.PinX = createCell('PinX', pinX, { unit: 'IN' });
        sheet.cells.PinY = createCell('PinY', pinY, { unit: 'IN' });
        sheet.cells.Width = createCell('Width', width, { unit: 'IN' });
        sheet.cells.Height = createCell('Height', height, { unit: 'IN' });

        if (data.length >= 48) {
          sheet.cells.LocPinX = createCell('LocPinX', readF64LE(data, 32), { unit: 'IN' });
          sheet.cells.LocPinY = createCell('LocPinY', readF64LE(data, 40), { unit: 'IN' });
        } else {
          sheet.cells.LocPinX = createCell('LocPinX', width * 0.5, { unit: 'IN', formula: 'Width*0.5' });
          sheet.cells.LocPinY = createCell('LocPinY', height * 0.5, { unit: 'IN', formula: 'Height*0.5' });
        }

        if (data.length >= 56) {
          sheet.cells.Angle = createCell('Angle', readF64LE(data, 48), { unit: 'RAD' });
        } else {
          warnings.push(
            `Partial VSD XFORM_DATA chunk (id=${id}): missing Angle/Flip fields (${data.length} bytes).`,
          );
        }

        if (data.length >= 57) {
          sheet.cells.FlipX = createCell('FlipX', data[56] !== 0 ? 1 : 0, { unit: 'BOOL' });
        }
        if (data.length >= 58) {
          sheet.cells.FlipY = createCell('FlipY', data[57] !== 0 ? 1 : 0, { unit: 'BOOL' });
        }
        break;
      }

      case VSD_CHUNK_TXT_XFORM: {
        if (data.length < 32) {
          warnings.push(
            `Truncated VSD TXT_XFORM chunk (id=${id}): need >= 32 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('TXT_XFORM', id);
        if (!sheet) {
          break;
        }

        const txtPinX = readF64LE(data, 0);
        const txtPinY = readF64LE(data, 8);
        const txtWidth = readF64LE(data, 16);
        const txtHeight = readF64LE(data, 24);
        sheet.cells.TxtPinX = createCell('TxtPinX', txtPinX, { unit: 'IN' });
        sheet.cells.TxtPinY = createCell('TxtPinY', txtPinY, { unit: 'IN' });
        sheet.cells.TxtWidth = createCell('TxtWidth', txtWidth, { unit: 'IN' });
        sheet.cells.TxtHeight = createCell('TxtHeight', txtHeight, { unit: 'IN' });

        if (data.length >= 48) {
          sheet.cells.TxtLocPinX = createCell('TxtLocPinX', readF64LE(data, 32), { unit: 'IN' });
          sheet.cells.TxtLocPinY = createCell('TxtLocPinY', readF64LE(data, 40), { unit: 'IN' });
        }
        if (data.length >= 56) {
          sheet.cells.TxtAngle = createCell('TxtAngle', readF64LE(data, 48), { unit: 'RAD' });
        }
        break;
      }

      case VSD_CHUNK_XFORM_1D: {
        if (data.length < 32) {
          warnings.push(
            `Truncated VSD XFORM_1D chunk (id=${id}): need 32 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('XFORM_1D', id);
        if (!sheet) {
          break;
        }

        sheet.cells.BeginX = createCell('BeginX', readF64LE(data, 0), { unit: 'IN' });
        sheet.cells.BeginY = createCell('BeginY', readF64LE(data, 8), { unit: 'IN' });
        sheet.cells.EndX = createCell('EndX', readF64LE(data, 16), { unit: 'IN' });
        sheet.cells.EndY = createCell('EndY', readF64LE(data, 24), { unit: 'IN' });
        if (!sheet.cells.ObjType) {
          sheet.cells.ObjType = createCell('ObjType', 2, { unit: 'NUM' });
        }
        break;
      }

      case VSD_CHUNK_LINE: {
        if (data.length < 13) {
          warnings.push(
            `Truncated VSD LINE chunk (id=${id}): need >= 13 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('LINE', id);
        if (!sheet) {
          break;
        }

        sheet.cells.LineWeight = createCell('LineWeight', readF64LE(data, 0), { unit: 'IN' });
        sheet.cells.LineColor = createCell('LineColor', readColorRgba(data, 8, colors), {
          unit: 'COLOR',
        });
        sheet.cells.LinePattern = createCell('LinePattern', data[12], { unit: 'NUM' });
        if (data.length >= 21) {
          sheet.cells.Rounding = createCell('Rounding', readF64LE(data, 13), { unit: 'IN' });
        }
        if (data.length >= 22) {
          sheet.cells.BeginArrow = createCell('BeginArrow', data[21], { unit: 'NUM' });
        }
        if (data.length >= 23) {
          sheet.cells.EndArrow = createCell('EndArrow', data[22], { unit: 'NUM' });
        }
        break;
      }

      case VSD_CHUNK_FILL: {
        if (data.length < 9) {
          warnings.push(
            `Truncated VSD FILL chunk (id=${id}): need 9 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('FILL', id);
        if (!sheet) {
          break;
        }

        sheet.cells.FillForegnd = createCell('FillForegnd', readColorRgba(data, 0, colors), {
          unit: 'COLOR',
        });
        sheet.cells.FillBkgnd = createCell('FillBkgnd', readColorRgba(data, 4, colors), {
          unit: 'COLOR',
        });
        sheet.cells.FillPattern = createCell('FillPattern', data[8], { unit: 'NUM' });
        break;
      }

      case VSD_CHUNK_TEXT_BLOCK: {
        if (data.length < 33) {
          warnings.push(
            `Truncated VSD TEXT_BLOCK chunk (id=${id}): need 33 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('TEXT_BLOCK', id);
        if (!sheet) {
          break;
        }

        sheet.cells.LeftMargin = createCell('LeftMargin', readF64LE(data, 0), { unit: 'IN' });
        sheet.cells.RightMargin = createCell('RightMargin', readF64LE(data, 8), { unit: 'IN' });
        sheet.cells.TopMargin = createCell('TopMargin', readF64LE(data, 16), { unit: 'IN' });
        sheet.cells.BottomMargin = createCell('BottomMargin', readF64LE(data, 24), { unit: 'IN' });
        sheet.cells.VerticalAlign = createCell('VerticalAlign', data[32], { unit: 'NUM' });
        break;
      }

      case VSD_CHUNK_CONNECTS: {
        if (data.length < 16) {
          warnings.push(
            `Truncated VSD CONNECTS chunk (id=${id}): need >= 16 bytes, got ${data.length}.`,
          );
          break;
        }
        const page = ensureCurrentPage();
        const count = Math.floor(data.length / 16);
        if (data.length % 16 !== 0) {
          warnings.push(
            `Trailing bytes in VSD CONNECTS chunk (id=${id}): length ${data.length} is not a multiple of 16.`,
          );
        }
        for (let i = 0; i < count; i++) {
          const offset = i * 16;
          const fromSheet = readU32LE(data, offset);
          const toSheet = readU32LE(data, offset + 4);
          const fromPart = readI32LE(data, offset + 8);
          const toPart = readI32LE(data, offset + 12);
          const connect: VConnect = {
            fromSheet,
            fromCell: mapFromPartToCell(fromPart),
            fromPart,
            toSheet,
            toCell: mapToPartToCell(toPart),
            toPart,
          };
          page.connects.push(connect);
        }
        break;
      }

      case VSD_CHUNK_MOVE_TO:
        appendGeometryRow(chunk, 'MoveTo', ['X', 'Y'], 'MOVE_TO');
        break;

      case VSD_CHUNK_LINE_TO:
        appendGeometryRow(chunk, 'LineTo', ['X', 'Y'], 'LINE_TO');
        break;

      case VSD_CHUNK_ARC_TO:
        appendGeometryRow(chunk, 'ArcTo', ['X', 'Y', 'A'], 'ARC_TO');
        break;

      case VSD_CHUNK_INFINITE_LINE:
        appendGeometryRow(chunk, 'InfiniteLine', ['X', 'Y', 'A', 'B'], 'INFINITE_LINE');
        break;

      case VSD_CHUNK_ELLIPSE:
        appendGeometryRow(chunk, 'Ellipse', ['X', 'Y', 'A', 'B', 'C', 'D'], 'ELLIPSE');
        break;

      case VSD_CHUNK_ELLIPTICAL_ARC_TO:
        appendGeometryRow(
          chunk,
          'EllipticalArcTo',
          ['X', 'Y', 'A', 'B', 'C', 'D'],
          'ELLIPTICAL_ARC_TO',
        );
        break;

      case VSD_CHUNK_POLYLINE_TO: {
        if (data.length < 16) {
          warnings.push(
            `Truncated VSD POLYLINE_TO chunk (id=${id}): need >= 16 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('POLYLINE_TO', id);
        if (!sheet) {
          break;
        }
        const section = ensureGeometrySection(sheet);
        const cells: VRow['cells'] = {
          X: createCell('X', readF64LE(data, 0), { unit: 'IN' }),
          Y: createCell('Y', readF64LE(data, 8), { unit: 'IN' }),
        };
        if (data.length >= 20) {
          const pointCount = readU32LE(data, 16);
          const needed = 20 + pointCount * 16;
          if (needed > data.length) {
            warnings.push(
              `Truncated VSD POLYLINE_TO vertex list (id=${id}): declares ${pointCount} point(s), need ${needed} bytes, got ${data.length}.`,
            );
          } else if (pointCount > 0) {
            const coords: string[] = [];
            for (let i = 0; i < pointCount; i++) {
              const px = readF64LE(data, 20 + i * 16);
              const py = readF64LE(data, 28 + i * 16);
              coords.push(`${px},${py}`);
            }
            cells.A = createCell('A', `POLYLINE(0,0,${coords.join(',')})`, { unit: 'STR' });
          }
        }
        section.rows.push({
          index: section.rows.length + 1,
          type: 'PolylineTo',
          cells,
        });
        break;
      }

      case VSD_CHUNK_SPLINE_START:
        appendGeometryRow(chunk, 'SplineStart', ['X', 'Y', 'A', 'B', 'C', 'D'], 'SPLINE_START');
        break;

      case VSD_CHUNK_SPLINE_KNOT:
        appendGeometryRow(chunk, 'SplineKnot', ['X', 'Y', 'A'], 'SPLINE_KNOT');
        break;

      case VSD_CHUNK_NURBS_TO: {
        if (data.length < 48) {
          warnings.push(
            `Truncated VSD NURBS_TO chunk (id=${id}): need >= 48 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('NURBS_TO', id);
        if (!sheet) {
          break;
        }
        const section = ensureGeometrySection(sheet);
        const cells: VRow['cells'] = {
          X: createCell('X', readF64LE(data, 0), { unit: 'IN' }),
          Y: createCell('Y', readF64LE(data, 8), { unit: 'IN' }),
          A: createCell('A', readF64LE(data, 16), { unit: 'IN' }),
          B: createCell('B', readF64LE(data, 24), { unit: 'IN' }),
          C: createCell('C', readF64LE(data, 32), { unit: 'IN' }),
          D: createCell('D', readF64LE(data, 40), { unit: 'IN' }),
        };
        if (data.length > 48) {
          cells.E = createCell('E', decodeVsdText(data.subarray(48), version), { unit: 'STR' });
        }
        section.rows.push({
          index: section.rows.length + 1,
          type: 'NURBSTo',
          cells,
        });
        break;
      }

      case VSD_CHUNK_TEXT: {
        if (!currentShape) {
          warnings.push(`VSD TEXT chunk (id=${id}) appeared with no active shape.`);
          break;
        }
        const text = decodeVsdText(data, version);
        if (!currentShape.text) {
          currentShape.text = [{ text, cp: 0, pp: 0 }];
        } else {
          currentShape.text.push({ text, cp: 0, pp: 0 });
        }
        break;
      }

      case VSD_CHUNK_CHAR_IX: {
        if (data.length < 15) {
          warnings.push(
            `Truncated VSD CHAR_IX chunk (id=${id}): need >= 15 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('CHAR_IX', id);
        if (!sheet) {
          break;
        }
        const section = ensureSection(sheet, 'Character', 'Character');
        section.rows.push({
          index: section.rows.length,
          cells: {
            Font: createCell('Font', readU16LE(data, 0), { unit: 'NUM' }),
            Color: createCell('Color', readColorRgba(data, 2, colors), { unit: 'COLOR' }),
            Style: createCell('Style', data[6], { unit: 'NUM' }),
            Size: createCell('Size', readF64LE(data, 7), { unit: 'IN' }),
          },
        });
        break;
      }

      case VSD_CHUNK_PARA_IX: {
        if (data.length < 25) {
          warnings.push(
            `Truncated VSD PARA_IX chunk (id=${id}): need 25 bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('PARA_IX', id);
        if (!sheet) {
          break;
        }
        const section = ensureSection(sheet, 'Paragraph', 'Paragraph');
        section.rows.push({
          index: section.rows.length,
          cells: {
            HorzAlign: createCell('HorzAlign', data[0], { unit: 'NUM' }),
            IndFirst: createCell('IndFirst', readF64LE(data, 1), { unit: 'IN' }),
            IndLeft: createCell('IndLeft', readF64LE(data, 9), { unit: 'IN' }),
            IndRight: createCell('IndRight', readF64LE(data, 17), { unit: 'IN' }),
          },
        });
        break;
      }

      case VSD_CHUNK_SHAPE_DATA: {
        if (data.length < 7) {
          warnings.push(
            `Truncated VSD SHAPE_DATA chunk (id=${id}): need >= 7 bytes header, got ${data.length}.`,
          );
          break;
        }
        const propType = data[0];
        const nameByteLen = readU16LE(data, 1);
        const labelByteLen = readU16LE(data, 3);
        const valueByteLen = readU16LE(data, 5);
        const required = 7 + nameByteLen + labelByteLen + valueByteLen;
        if (data.length < required) {
          warnings.push(
            `Truncated VSD SHAPE_DATA chunk (id=${id}): declares ${required} bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('SHAPE_DATA', id);
        if (!sheet) {
          break;
        }

        let offset = 7;
        const propName = decodeVsdText(data.subarray(offset, offset + nameByteLen), version);
        offset += nameByteLen;
        const propLabel = decodeVsdText(data.subarray(offset, offset + labelByteLen), version);
        offset += labelByteLen;
        const propValue = decodeVsdText(data.subarray(offset, offset + valueByteLen), version);

        const section = ensureSection(sheet, 'Property', 'Property');
        section.rows.push({
          name: propName || `Row_${section.rows.length + 1}`,
          type: 'Row',
          cells: {
            Label: createCell('Label', propLabel, { unit: 'STR' }),
            Value: createCell('Value', propValue, { unit: 'STR' }),
            Type: createCell('Type', propType, { unit: 'NUM' }),
          },
        });
        break;
      }

      case VSD_CHUNK_USER_DATA: {
        if (data.length < 4) {
          warnings.push(
            `Truncated VSD USER_DATA chunk (id=${id}): need >= 4 bytes header, got ${data.length}.`,
          );
          break;
        }
        const nameByteLen = readU16LE(data, 0);
        const valueByteLen = readU16LE(data, 2);
        const required = 4 + nameByteLen + valueByteLen;
        if (data.length < required) {
          warnings.push(
            `Truncated VSD USER_DATA chunk (id=${id}): declares ${required} bytes, got ${data.length}.`,
          );
          break;
        }
        const sheet = getActiveSheet('USER_DATA', id);
        if (!sheet) {
          break;
        }

        let offset = 4;
        const userName = decodeVsdText(data.subarray(offset, offset + nameByteLen), version);
        offset += nameByteLen;
        const userValue = decodeVsdText(data.subarray(offset, offset + valueByteLen), version);

        const section = ensureSection(sheet, 'User', 'User');
        section.rows.push({
          name: userName || `Row_${section.rows.length + 1}`,
          type: 'Row',
          cells: {
            Value: createCell('Value', userValue, { unit: 'STR' }),
          },
        });
        break;
      }

      default: {
        warnings.push(
          `Unknown VSD chunk type 0x${type.toString(16)} (id=${id}, dataLength=${chunk.dataLength}).`,
        );
        break;
      }
    }
  }

  // Ensure every opened document contains at least one page so editors have an active canvas.
  if (pages.length === 0) {
    pages.push(createPage({ id: 0, name: 'Page-1' }));
  }

  return {
    document: doc,
    version,
    warnings,
  };
}

// ---------------------------------------------------------------------------
// Top-Level OLE2 .vsd / .vss / .vst Reader
// ---------------------------------------------------------------------------

function pointerKey(ptr: VsdPointer): string {
  return `${ptr.offset}:${ptr.length}:${ptr.format}`;
}

function isFiniteNumber(value: number): boolean {
  return Number.isFinite(value);
}

/**
 * Reads a tagged IEEE-754 double (`1-byte unit tag + 8-byte f64le`) safely.
 * Returns `null` if out of bounds or non-finite.
 */
function readTaggedF64(data: Uint8Array, offset: number): number | null {
  if (offset < 0 || offset + 9 > data.length) {
    return null;
  }
  const val = readF64LE(data, offset + 1);
  return isFiniteNumber(val) ? val : null;
}

/**
 * Maps a VSD11 color slot (`index`, `r`, `g`, `b` or `r`, `g`, `b`, `flag`) to `#RRGGBB`.
 */
function resolveVsd11Color(
  index: number,
  r: number,
  g: number,
  b: number,
  colors: Record<number, string>,
): string {
  if (index !== 0xff && colors[index] !== undefined) {
    return colors[index];
  }
  return formatRgbHex(r, g, b);
}

/**
 * Parses the VSD11 `0x16` Color Table stream (8-byte header + N 4-byte RGBA entries).
 */
function parseVsd11Colors(stream: Uint8Array, colors: Record<number, string>): void {
  if (stream.length < 12) {
    return;
  }
  const declaredCount = stream[6];
  const availableCount = Math.floor((stream.length - 8) / 4);
  const count = declaredCount > 0 ? Math.min(declaredCount, availableCount) : availableCount;
  for (let i = 0; i < count; i++) {
    const off = 8 + i * 4;
    colors[i] = formatRgbHex(stream[off], stream[off + 1], stream[off + 2]);
  }
}

/**
 * Reads the explicit child ordering of a VSD11 list chunk (`0x65` ShapeList, `0x6c` GeometryList, ...).
 *
 * Layout: `u32 subHeaderLength`, `u32 childrenListLength`, then `subHeaderLength` bytes of sub-header
 * followed by `childrenListLength / 4` little-endian `u32` chunk ids giving the visual order of the
 * child chunks (z-order for shapes, path order for geometry rows). The id array deliberately spills
 * past the chunk's declared `dataLength` (into the chunk trailer), so it is read from the raw stream.
 * Returns `null` when the list is absent or out of bounds.
 */
function readVsd11ListOrder(stream: Uint8Array, chunk: VsdChunk): number[] | null {
  if (chunk.data.length < 8) {
    return null;
  }
  const subHeaderLength = readU32LE(chunk.data, 0);
  const childrenBytes = readU32LE(chunk.data, 4);
  const start = chunk.dataOffset + 8 + subHeaderLength;
  const count = Math.floor(childrenBytes / 4);
  if (count === 0 || count > 1_000_000 || start + count * 4 > stream.length) {
    return null;
  }
  const order: number[] = [];
  for (let i = 0; i < count; i++) {
    order.push(readU32LE(stream, start + i * 4));
  }
  return order;
}

/** Stable-sorts `items` by the position of their chunk id inside `order` (unlisted items keep trailing order). */
function sortByListOrder<T>(items: T[], idOf: (item: T) => number, order: number[] | null | undefined): T[] {
  if (!order || order.length === 0 || items.length < 2) {
    return items;
  }
  const rank = new Map<number, number>();
  order.forEach((id, i) => {
    if (!rank.has(id)) {
      rank.set(id, i);
    }
  });
  return items
    .map((item, i) => ({ item, i, r: rank.get(idOf(item)) ?? Number.MAX_SAFE_INTEGER }))
    .sort((a, b) => a.r - b.r || a.i - b.i)
    .map((x) => x.item);
}

/**
 * Parses a single VSD11 `0x15` page stream into a `VPage`.
 *
 * Verified against real Visio 2003–2010 (v11) binary streams:
 * - `0x46` PageSheet (`0x68 -> 0x92` PageProps for PageWidth/PageHeight/Scale; `0x65 -> 0x83` top-level shape IDs)
 * - `0x47` Group shape, `0x48` Shape, `0x4a` Foreign, `0x4d` Guide (stored flat at `level === 1`)
 * - `0x9b` XFormData (`tag+f64` PinX, PinY, Width, Height, LocPinX, LocPinY, Angle, u8 FlipX, u8 FlipY)
 * - `0x9c` TxtXForm (`tag+f64` TxtPinX, TxtPinY, TxtWidth, TxtHeight, TxtLocPinX, TxtLocPinY, TxtAngle)
 * - `0x9d` XForm1D (`tag+f64` BeginX, BeginY, EndX, EndY)
 * - `0x85` Line, `0x86` Fill, `0x87` TextBlock
 * - `0x6c` Geometry list (`0x89` GeomHeader, `0x8a` MoveTo, `0x8b` LineTo, `0x8c` ArcTo,
 *   `0x8f` Ellipse, `0x90` EllipticalArcTo, `0xc3` NURBSTo)
 * - `0x2c` Data list (`0xd1` NURBSData attaching control points/knots to preceding `0xc3` NURBSTo)
 * - `0x99` Connection point
 * - `0x94` Character row, `0x95` Paragraph row
 * - `0x0e` Text (8-byte header + UTF-16LE string)
 */
function parseVsd11PageStream(
  pageBytes: Uint8Array,
  pageIndex: number,
  version: number,
  colors: Record<number, string>,
  warnings: string[],
): VPage {
  const page = createPage({
    id: pageIndex,
    name: `Page-${pageIndex + 1}`,
  });

  const { chunks, warnings: walkWarnings } = parseVsdV11Chunks(pageBytes, version);
  for (const w of walkWarnings) {
    warnings.push(`Page-${pageIndex + 1}: ${w}`);
  }

  const shapeMap = new Map<number, VShape>();
  const shapeOrder: number[] = [];
  const topLevelIds: number[] = [];
  const groupChildIds = new Map<number, number[]>();
  const groupChildChunkIds = new Map<number, number[]>();
  const listOrders = new Map<number, number[] | null>();
  const topLevelChunkIds: number[] = [];
  const geomOrders = new Map<VSection, number[]>();
  const rowChunkIds = new WeakMap<VRow, number>();
  let currentGeomOrder: number[] | null = null;
  const unknownCounts = new Map<number, number>();

  let inPageSheet = false;
  let currentShape: VShape | null = null;
  let currentShapeIsGroup = false;
  let currentListType = 0;
  let currentGeomIndex = -1;
  let currentGeomSection = null as VSection | null;
  let lastNurbsRow: VRow | null = null;

  const ensureCurrentGeom = (sheet: VShapeSheet): VSection => {
    if (currentGeomSection) {
      return currentGeomSection;
    }
    if (currentGeomIndex < 0) {
      currentGeomIndex = 0;
    }
    const key = `Geometry:${currentGeomIndex}`;
    let section = sheet.sections[key];
    if (!section) {
      section = {
        name: 'Geometry',
        index: currentGeomIndex,
        cells: {
          NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
          NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
          NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
          NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
        },
        rows: [],
      };
      if (currentGeomOrder) {
        geomOrders.set(section, currentGeomOrder);
      }
      sheet.sections[key] = section;
    }
    currentGeomSection = section;
    return section;
  };

  const trackUnknown = (chunkType: number): void => {
    unknownCounts.set(chunkType, (unknownCounts.get(chunkType) ?? 0) + 1);
  };

  for (const chunk of chunks) {
    const { type, id, level, data } = chunk;

    // Top-level stream header chunk
    if (level === 0) {
      continue;
    }

    // Level 1: PageSheet (0x46) or Shape containers (0x47 / 0x48 / 0x4a / 0x4d)
    if (level === 1) {
      currentListType = 0;
      currentGeomIndex = -1;
      currentGeomSection = null;
      lastNurbsRow = null;
      currentGeomOrder = null;

      if (type === 0x46) {
        inPageSheet = true;
        currentShape = null;
        currentShapeIsGroup = false;
        continue;
      }

      if (type === 0x47 || type === 0x48 || type === 0x4a || type === 0x4d) {
        inPageSheet = false;
        const shapeType: VShapeType =
          type === 0x47
            ? 'Group'
            : type === 0x4a
              ? 'Foreign'
              : type === 0x4d
                ? 'Guide'
                : 'Shape';
        const shape = createShape({
          id,
          name: `Sheet.${id}`,
          type: shapeType,
          geometry: 'none',
        });
        // Legacy shapes without a local FillAndShadow chunk inherit from style sheets
        // (not parsed yet); treat the default as "no fill" rather than a solid white fill.
        shape.sheet.cells.FillPattern = createCell('FillPattern', 0, { unit: 'NUM' });
        shapeMap.set(id, shape);
        shapeOrder.push(id);
        currentShape = shape;
        currentShapeIsGroup = type === 0x47;
        continue;
      }

      inPageSheet = false;
      currentShape = null;
      currentShapeIsGroup = false;
      trackUnknown(type);
      continue;
    }

    // Level 2: Section list headers or direct shape text (0x0e)
    if (level === 2) {
      if (type === 0x0e && currentShape) {
        if (data.length > 8) {
          let text = decodeVsdText(data.subarray(8), version);
          // Trim trailing line terminator Visio appends to shape text blocks.
          if (text.endsWith('\r\n')) {
            text = text.slice(0, -2);
          } else if (text.endsWith('\n') || text.endsWith('\r')) {
            text = text.slice(0, -1);
          }
          if (text.length > 0) {
            if (!currentShape.text) {
              currentShape.text = [{ text, cp: 0, pp: 0 }];
            } else {
              currentShape.text.push({ text, cp: 0, pp: 0 });
            }
          }
        }
        continue;
      }

      currentListType = type;
      if (type === 0x6c) {
        currentGeomIndex += 1;
        currentGeomSection = null;
        currentGeomOrder = readVsd11ListOrder(pageBytes, chunk);
      } else if (type === 0x65) {
        listOrders.set(inPageSheet ? -1 : (currentShape?.id ?? -2), readVsd11ListOrder(pageBytes, chunk));
      }
      continue;
    }

    // Level 3+: Property/section entries inside PageSheet or active Shape
    if (inPageSheet) {
      if (currentListType === 0x68 && type === 0x92) {
        const pw = readTaggedF64(data, 0);
        const ph = readTaggedF64(data, 9);
        const shdwX = readTaggedF64(data, 18);
        const shdwY = readTaggedF64(data, 27);
        const pageScale = readTaggedF64(data, 36);
        const drawingScale = readTaggedF64(data, 45);
        if (pw !== null && pw > 0) {
          page.sheet.cells.PageWidth = createCell('PageWidth', pw, { unit: 'IN' });
        }
        if (ph !== null && ph > 0) {
          page.sheet.cells.PageHeight = createCell('PageHeight', ph, { unit: 'IN' });
        }
        if (shdwX !== null) {
          page.sheet.cells.ShdwOffsetX = createCell('ShdwOffsetX', shdwX, { unit: 'IN' });
        }
        if (shdwY !== null) {
          page.sheet.cells.ShdwOffsetY = createCell('ShdwOffsetY', shdwY, { unit: 'IN' });
        }
        if (pageScale !== null && pageScale > 0) {
          page.sheet.cells.PageScale = createCell('PageScale', pageScale, { unit: 'IN' });
        }
        if (drawingScale !== null && drawingScale > 0) {
          page.sheet.cells.DrawingScale = createCell('DrawingScale', drawingScale, { unit: 'IN' });
        }
      } else if (currentListType === 0x65 && type === 0x83 && data.length >= 4) {
        topLevelIds.push(readU32LE(data, 0));
        topLevelChunkIds.push(id);
      }
      continue;
    }

    if (!currentShape) {
      continue;
    }

    const sheet = currentShape.sheet;
    const rowsBefore = currentGeomSection ? currentGeomSection.rows.length : 0;

    switch (type) {
      case 0x83: {
        if (currentShapeIsGroup && currentListType === 0x65 && data.length >= 4) {
          const childId = readU32LE(data, 0);
          let list = groupChildIds.get(currentShape.id);
          if (!list) {
            list = [];
            groupChildIds.set(currentShape.id, list);
          }
          list.push(childId);
          let chunkIds = groupChildChunkIds.get(currentShape.id);
          if (!chunkIds) {
            chunkIds = [];
            groupChildChunkIds.set(currentShape.id, chunkIds);
          }
          chunkIds.push(id);
        }
        break;
      }

      case 0x9b: {
        // VSD11 XFormData: 7 tagged f64le fields (PinX, PinY, Width, Height, LocPinX, LocPinY, Angle)
        const pinX = readTaggedF64(data, 0);
        const pinY = readTaggedF64(data, 9);
        const width = readTaggedF64(data, 18);
        const height = readTaggedF64(data, 27);
        const locPinX = readTaggedF64(data, 36);
        const locPinY = readTaggedF64(data, 45);
        const angle = readTaggedF64(data, 54);

        if (pinX !== null) {
          sheet.cells.PinX = createCell('PinX', pinX, { unit: 'IN' });
        }
        if (pinY !== null) {
          sheet.cells.PinY = createCell('PinY', pinY, { unit: 'IN' });
        }
        if (width !== null) {
          sheet.cells.Width = createCell('Width', width, { unit: 'IN' });
          sheet.cells.TxtWidth = createCell('TxtWidth', width, { unit: 'IN', formula: 'Width*1' });
          sheet.cells.TxtPinX = createCell('TxtPinX', width * 0.5, { unit: 'IN', formula: 'Width*0.5' });
          sheet.cells.TxtLocPinX = createCell('TxtLocPinX', width * 0.5, { unit: 'IN', formula: 'TxtWidth*0.5' });
        }
        if (height !== null) {
          sheet.cells.Height = createCell('Height', height, { unit: 'IN' });
          sheet.cells.TxtHeight = createCell('TxtHeight', height, { unit: 'IN', formula: 'Height*1' });
          sheet.cells.TxtPinY = createCell('TxtPinY', height * 0.5, { unit: 'IN', formula: 'Height*0.5' });
          sheet.cells.TxtLocPinY = createCell('TxtLocPinY', height * 0.5, { unit: 'IN', formula: 'TxtHeight*0.5' });
        }
        if (locPinX !== null) {
          sheet.cells.LocPinX = createCell('LocPinX', locPinX, { unit: 'IN' });
        }
        if (locPinY !== null) {
          sheet.cells.LocPinY = createCell('LocPinY', locPinY, { unit: 'IN' });
        }
        if (angle !== null) {
          sheet.cells.Angle = createCell('Angle', angle, { unit: 'RAD' });
        }
        if (data.length >= 64) {
          sheet.cells.FlipX = createCell('FlipX', data[63] !== 0 ? 1 : 0, { unit: 'BOOL' });
        }
        if (data.length >= 65) {
          sheet.cells.FlipY = createCell('FlipY', data[64] !== 0 ? 1 : 0, { unit: 'BOOL' });
        }
        break;
      }

      case 0x9c: {
        // VSD11 TxtXForm: 6 tagged f64le lengths + 1 tagged f64le angle
        const txtPinX = readTaggedF64(data, 0);
        const txtPinY = readTaggedF64(data, 9);
        const txtWidth = readTaggedF64(data, 18);
        const txtHeight = readTaggedF64(data, 27);
        const txtLocPinX = readTaggedF64(data, 36);
        const txtLocPinY = readTaggedF64(data, 45);
        const txtAngle = readTaggedF64(data, 54);
        if (txtPinX !== null) {
          sheet.cells.TxtPinX = createCell('TxtPinX', txtPinX, { unit: 'IN' });
        }
        if (txtPinY !== null) {
          sheet.cells.TxtPinY = createCell('TxtPinY', txtPinY, { unit: 'IN' });
        }
        if (txtWidth !== null) {
          sheet.cells.TxtWidth = createCell('TxtWidth', txtWidth, { unit: 'IN' });
        }
        if (txtHeight !== null) {
          sheet.cells.TxtHeight = createCell('TxtHeight', txtHeight, { unit: 'IN' });
        }
        if (txtLocPinX !== null) {
          sheet.cells.TxtLocPinX = createCell('TxtLocPinX', txtLocPinX, { unit: 'IN' });
        }
        if (txtLocPinY !== null) {
          sheet.cells.TxtLocPinY = createCell('TxtLocPinY', txtLocPinY, { unit: 'IN' });
        }
        if (txtAngle !== null) {
          sheet.cells.TxtAngle = createCell('TxtAngle', txtAngle, { unit: 'RAD' });
        }
        break;
      }

      case 0x9d: {
        // VSD11 XForm1D: 4 tagged f64le fields (BeginX, BeginY, EndX, EndY).
        // Do not force ObjType=2 here so pre-drawn VSD geometry stays intact.
        const bx = readTaggedF64(data, 0);
        const by = readTaggedF64(data, 9);
        const ex = readTaggedF64(data, 18);
        const ey = readTaggedF64(data, 27);
        if (bx !== null) {
          sheet.cells.BeginX = createCell('BeginX', bx, { unit: 'IN' });
        }
        if (by !== null) {
          sheet.cells.BeginY = createCell('BeginY', by, { unit: 'IN' });
        }
        if (ex !== null) {
          sheet.cells.EndX = createCell('EndX', ex, { unit: 'IN' });
        }
        if (ey !== null) {
          sheet.cells.EndY = createCell('EndY', ey, { unit: 'IN' });
        }
        break;
      }

      case 0x85: {
        // VSD11 Line: @1 f64le weight, @9 colorIndex, @10..12 RGB, @14 linePattern, @16 f64le rounding, @24..28 arrows
        const weight = readTaggedF64(data, 0);
        if (weight !== null && weight >= 0) {
          sheet.cells.LineWeight = createCell('LineWeight', weight, { unit: 'IN' });
        }
        if (data.length >= 14) {
          const lineColor = resolveVsd11Color(data[9], data[10], data[11], data[12], colors);
          sheet.cells.LineColor = createCell('LineColor', lineColor, { unit: 'COLOR' });
        }
        if (data.length >= 15) {
          sheet.cells.LinePattern = createCell('LinePattern', data[14], { unit: 'NUM' });
        }
        const rounding = readTaggedF64(data, 15);
        if (rounding !== null && rounding >= 0) {
          sheet.cells.Rounding = createCell('Rounding', rounding, { unit: 'IN' });
        }
        if (data.length >= 29) {
          sheet.cells.BeginArrowSize = createCell('BeginArrowSize', data[24], { unit: 'NUM' });
          sheet.cells.BeginArrow = createCell('BeginArrow', data[25], { unit: 'NUM' });
          sheet.cells.EndArrow = createCell('EndArrow', data[26], { unit: 'NUM' });
          sheet.cells.EndArrowSize = createCell('EndArrowSize', data[28], { unit: 'NUM' });
        }
        break;
      }

      case 0x86: {
        // VSD11 FillAndShadow (61B):
        // @0..3 FillForegnd (idx/RGB), @4 FillForegndTrans (u8/255),
        // @5..8 FillBkgnd (idx/RGB), @9 FillBkgndTrans (u8/255), @10 FillPattern
        // (@11..14 ShdwForegnd, @15 ShdwForegndTrans, @16..19 ShdwBkgnd, @20 ShdwPattern)
        if (data.length >= 4) {
          const fg = resolveVsd11Color(data[0], data[1], data[2], data[3], colors);
          sheet.cells.FillForegnd = createCell('FillForegnd', fg, { unit: 'COLOR' });
        }
        if (data.length >= 5) {
          sheet.cells.FillForegndTrans = createCell('FillForegndTrans', data[4] / 255, {
            unit: 'NUM',
          });
        }
        if (data.length >= 9) {
          const bg = resolveVsd11Color(data[5], data[6], data[7], data[8], colors);
          sheet.cells.FillBkgnd = createCell('FillBkgnd', bg, { unit: 'COLOR' });
        }
        if (data.length >= 10) {
          sheet.cells.FillBkgndTrans = createCell('FillBkgndTrans', data[9] / 255, {
            unit: 'NUM',
          });
        }
        if (data.length >= 11) {
          sheet.cells.FillPattern = createCell('FillPattern', data[10], { unit: 'NUM' });
        }
        break;
      }

      case 0x87: {
        // VSD11 TextBlock: 4 tagged f64le margins + VerticalAlign at offset 36
        const left = readTaggedF64(data, 0);
        const right = readTaggedF64(data, 9);
        const top = readTaggedF64(data, 18);
        const bottom = readTaggedF64(data, 27);
        if (left !== null) {
          sheet.cells.LeftMargin = createCell('LeftMargin', left, { unit: 'IN' });
        }
        if (right !== null) {
          sheet.cells.RightMargin = createCell('RightMargin', right, { unit: 'IN' });
        }
        if (top !== null) {
          sheet.cells.TopMargin = createCell('TopMargin', top, { unit: 'IN' });
        }
        if (bottom !== null) {
          sheet.cells.BottomMargin = createCell('BottomMargin', bottom, { unit: 'IN' });
        }
        if (data.length >= 37) {
          sheet.cells.VerticalAlign = createCell('VerticalAlign', data[36], { unit: 'NUM' });
        }
        break;
      }

      case 0x89: {
        // VSD11 Geometry header flags byte
        const section = ensureCurrentGeom(sheet);
        if (data.length >= 1) {
          const flags = data[0];
          section.cells.NoFill = createCell('NoFill', (flags & 0x01) !== 0 ? 1 : 0, { unit: 'BOOL' });
          section.cells.NoLine = createCell('NoLine', (flags & 0x02) !== 0 ? 1 : 0, { unit: 'BOOL' });
          section.cells.NoShow = createCell('NoShow', (flags & 0x04) !== 0 ? 1 : 0, { unit: 'BOOL' });
          section.cells.NoSnap = createCell('NoSnap', (flags & 0x08) !== 0 ? 1 : 0, { unit: 'BOOL' });
        }
        break;
      }

      case 0x8a: {
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        if (x !== null && y !== null) {
          const section = ensureCurrentGeom(sheet);
          section.rows.push({
            index: section.rows.length + 1,
            type: 'MoveTo',
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
            },
          });
        }
        break;
      }

      case 0x8b: {
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        if (x !== null && y !== null) {
          const section = ensureCurrentGeom(sheet);
          section.rows.push({
            index: section.rows.length + 1,
            type: 'LineTo',
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
            },
          });
        }
        break;
      }

      case 0x8c: {
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        const a = readTaggedF64(data, 18);
        if (x !== null && y !== null && a !== null) {
          const section = ensureCurrentGeom(sheet);
          section.rows.push({
            index: section.rows.length + 1,
            type: 'ArcTo',
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
              A: createCell('A', a, { unit: 'IN' }),
            },
          });
        }
        break;
      }

      case 0x8f: {
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        const a = readTaggedF64(data, 18);
        const b = readTaggedF64(data, 27);
        const c = readTaggedF64(data, 36);
        const d = readTaggedF64(data, 45);
        if (x !== null && y !== null && a !== null && b !== null && c !== null && d !== null) {
          const section = ensureCurrentGeom(sheet);
          section.rows.push({
            index: section.rows.length + 1,
            type: 'Ellipse',
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
              A: createCell('A', a, { unit: 'IN' }),
              B: createCell('B', b, { unit: 'IN' }),
              C: createCell('C', c, { unit: 'IN' }),
              D: createCell('D', d, { unit: 'IN' }),
            },
          });
        }
        break;
      }

      case 0x90: {
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        const a = readTaggedF64(data, 18);
        const b = readTaggedF64(data, 27);
        const c = readTaggedF64(data, 36);
        const d = readTaggedF64(data, 45);
        if (x !== null && y !== null && a !== null && b !== null && c !== null && d !== null) {
          const section = ensureCurrentGeom(sheet);
          section.rows.push({
            index: section.rows.length + 1,
            type: 'EllipticalArcTo',
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
              A: createCell('A', a, { unit: 'IN' }),
              B: createCell('B', b, { unit: 'IN' }),
              C: createCell('C', c, { unit: 'RAD' }),
              D: createCell('D', d, { unit: 'NUM' }),
            },
          });
        }
        break;
      }

      case 0xc3: {
        // VSD11 NURBSTo: tagged f64 X (@0), Y (@9), followed by raw f64 A (@18), B (@26), C (@34), D (@42).
        // Extended NURBS(knotLast, degree, xType, yType, ...) control points arrive in the following 0xd1 chunk.
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        const a = data.length >= 26 ? readF64LE(data, 18) : null;
        const b = data.length >= 34 ? readF64LE(data, 26) : null;
        const c = data.length >= 42 ? readF64LE(data, 34) : null;
        const d = data.length >= 50 ? readF64LE(data, 42) : null;
        if (
          x !== null &&
          y !== null &&
          a !== null &&
          b !== null &&
          c !== null &&
          d !== null &&
          isFiniteNumber(a) &&
          isFiniteNumber(b) &&
          isFiniteNumber(c) &&
          isFiniteNumber(d)
        ) {
          const section = ensureCurrentGeom(sheet);
          const row: VRow = {
            index: section.rows.length + 1,
            type: 'NURBSTo',
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
              A: createCell('A', a, { unit: 'IN' }),
              B: createCell('B', b, { unit: 'NUM' }),
              C: createCell('C', c, { unit: 'IN' }),
              D: createCell('D', d, { unit: 'NUM' }),
            },
          };
          section.rows.push(row);
          lastNurbsRow = row;
        }
        break;
      }

      case 0xd1: {
        // VSD11 NURBSData: 16B header, f64 knotLast (@16), u32 degree (@24), u32 numPts (@28),
        // followed by numPts records of 4×f64 (x, y, knot, weight) starting at offset 32.
        if (lastNurbsRow && data.length >= 32) {
          const knotLast = readF64LE(data, 16);
          const degree = readU32LE(data, 24);
          const numPts = readU32LE(data, 28);
          const needed = 32 + numPts * 32;
          if (
            isFiniteNumber(knotLast) &&
            degree >= 1 &&
            numPts >= 1 &&
            needed <= data.length
          ) {
            const parts: string[] = [String(knotLast), String(degree), '1', '1'];
            let valid = true;
            for (let i = 0; i < numPts; i++) {
              const off = 32 + i * 32;
              const px = readF64LE(data, off);
              const py = readF64LE(data, off + 8);
              const pk = readF64LE(data, off + 16);
              const pw = readF64LE(data, off + 24);
              if (
                !isFiniteNumber(px) ||
                !isFiniteNumber(py) ||
                !isFiniteNumber(pk) ||
                !isFiniteNumber(pw)
              ) {
                valid = false;
                break;
              }
              parts.push(String(px), String(py), String(pk), String(pw));
            }
            if (valid) {
              lastNurbsRow.cells.E = createCell('E', `NURBS(${parts.join(',')})`, {
                unit: 'STR',
              });
            }
          }
        }
        lastNurbsRow = null;
        break;
      }

      case 0x99: {
        // VSD11 Connection point: @1 f64le X, @10 f64le Y
        const x = readTaggedF64(data, 0);
        const y = readTaggedF64(data, 9);
        if (x !== null && y !== null) {
          const section = ensureSection(sheet, 'Connection', 'Connection');
          section.rows.push({
            index: section.rows.length + 1,
            cells: {
              X: createCell('X', x, { unit: 'IN' }),
              Y: createCell('Y', y, { unit: 'IN' }),
              DirX: createCell('DirX', 0, { unit: 'NUM' }),
              DirY: createCell('DirY', 0, { unit: 'NUM' }),
            },
          });
        }
        break;
      }

      case 0x94: {
        // VSD11 CharIX: @4 u16le Font, @7 colorIdx, @11 style, @17 tag+f64le Size (IN)
        if (data.length >= 26) {
          const fontId = readU16LE(data, 4);
          const color = resolveVsd11Color(data[7], data[8], data[9], data[10], colors);
          const style = data[11];
          const size = readTaggedF64(data, 17);
          const section = ensureSection(sheet, 'Character', 'Character');
          const rowCells: VRow['cells'] = {
            Font: createCell('Font', fontId, { unit: 'NUM' }),
            Color: createCell('Color', color, { unit: 'COLOR' }),
            Style: createCell('Style', style, { unit: 'NUM' }),
          };
          if (size !== null && size > 0) {
            rowCells.Size = createCell('Size', size, { unit: 'IN' });
          }
          section.rows.push({
            index: section.rows.length,
            cells: rowCells,
          });
        }
        break;
      }

      case 0x95: {
        // VSD11 ParaIX: tagged f64s for indents/spacing, u8 HorzAlign at offset 58
        if (data.length >= 59) {
          const indFirst = readTaggedF64(data, 4);
          const indLeft = readTaggedF64(data, 13);
          const indRight = readTaggedF64(data, 22);
          const horzAlign = data[58];
          const section = ensureSection(sheet, 'Paragraph', 'Paragraph');
          const rowCells: VRow['cells'] = {
            HorzAlign: createCell('HorzAlign', horzAlign, { unit: 'NUM' }),
          };
          if (indFirst !== null) {
            rowCells.IndFirst = createCell('IndFirst', indFirst, { unit: 'IN' });
          }
          if (indLeft !== null) {
            rowCells.IndLeft = createCell('IndLeft', indLeft, { unit: 'IN' });
          }
          if (indRight !== null) {
            rowCells.IndRight = createCell('IndRight', indRight, { unit: 'IN' });
          }
          section.rows.push({
            index: section.rows.length,
            cells: rowCells,
          });
        }
        break;
      }

      case 0x84:
      case 0x88:
      case 0x92:
      case 0x65:
      case 0x68:
      case 0x69:
      case 0x6a:
      case 0x6b:
      case 0x6c:
      case 0x71:
      case 0xa0:
      case 0xa3:
        // Known metadata/list chunks not yet mapped into VShapeSheet
        break;

      default:
        trackUnknown(type);
        break;
    }

    // Remember each geometry row's chunk id so rows can be re-ordered by the GeometryList child order.
    if (currentGeomSection && currentGeomSection.rows.length > rowsBefore) {
      rowChunkIds.set(currentGeomSection.rows[currentGeomSection.rows.length - 1], id);
    }
  }

  // Apply GeometryList child ordering (MoveTo is frequently *not* the first row in chunk order;
  // reading rows in storage order produced stray diagonal lines and missing segments).
  for (const shape of shapeMap.values()) {
    for (const section of Object.values(shape.sheet.sections)) {
      const order = geomOrders.get(section);
      if (!order || section.rows.length < 2) {
        continue;
      }
      section.rows = sortByListOrder(section.rows, (row) => rowChunkIds.get(row) ?? -1, order);
      section.rows.forEach((row, i) => {
        row.index = i + 1;
      });
    }
  }

  // Assemble group hierarchies using 0x47 -> 0x65 -> 0x83 child ID references.
  const childIdSet = new Set<number>();
  for (const [groupId, childIds] of groupChildIds.entries()) {
    const group = shapeMap.get(groupId);
    if (!group || group.type !== 'Group') {
      continue;
    }
    const chunkIds = groupChildChunkIds.get(groupId) ?? [];
    const pairs = childIds.map((shapeId, i) => ({ shapeId, chunkId: chunkIds[i] ?? -1 }));
    const orderedChildIds = sortByListOrder(pairs, (p) => p.chunkId, listOrders.get(groupId)).map(
      (p) => p.shapeId,
    );
    for (const childId of orderedChildIds) {
      const child = shapeMap.get(childId);
      if (child && child.id !== groupId) {
        group.shapes.push(child);
        childIdSet.add(childId);
      }
    }
  }

  // Place top-level shapes in exact PageSheet z-order (0x46 -> 0x65 -> 0x83).
  const placedIds = new Set<number>();
  const topPairs = topLevelIds.map((shapeId, i) => ({ shapeId, chunkId: topLevelChunkIds[i] ?? -1 }));
  const orderedTopIds = sortByListOrder(topPairs, (p) => p.chunkId, listOrders.get(-1)).map(
    (p) => p.shapeId,
  );
  for (const topId of orderedTopIds) {
    if (childIdSet.has(topId) || placedIds.has(topId)) {
      continue;
    }
    const shape = shapeMap.get(topId);
    if (shape) {
      page.shapes.push(shape);
      placedIds.add(topId);
    }
  }

  // Append any unreferenced non-child shapes so nothing is silently dropped.
  for (const shapeId of shapeOrder) {
    if (!childIdSet.has(shapeId) && !placedIds.has(shapeId)) {
      const shape = shapeMap.get(shapeId);
      if (shape) {
        page.shapes.push(shape);
        placedIds.add(shapeId);
      }
    }
  }

  if (unknownCounts.size > 0) {
    const summary = [...unknownCounts.entries()]
      .sort((a, b) => b[1] - a[1])
      .map(([t, n]) => `0x${t.toString(16)}(${n})`)
      .join(', ');
    warnings.push(`Page-${pageIndex + 1}: ignored unhandled VSD11 chunk type(s): ${summary}.`);
  }

  return page;
}

/**
 * Reads a real Visio 2003–2010 (v11) pointer-tree `.vsd`/`.vss`/`.vst` document.
 */
function readVsdV11PointerTree(
  docStream: Uint8Array,
  version: number,
  trailerEntries: readonly VsdPointer[],
  fileName: string,
  warnings: string[],
): VsdReadResult {
  const sourceFormat = detectSourceFormat(fileName);
  const title = stripFileExtension(fileName) || 'Drawing1';

  const pages: VPage[] = [];
  const doc = createDocument({
    title,
    fileName,
    sourceFormat,
    pages,
  });

  // 1. Color palette (trailer entry type 0x16)
  const colorsPtr = trailerEntries.find((e) => e.type === 0x16 && e.length > 0);
  if (colorsPtr) {
    try {
      const colorsBytes = extractPointerSlice(docStream, colorsPtr);
      parseVsd11Colors(colorsBytes, doc.colors);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      warnings.push(`Failed to extract VSD11 color table (0x16): ${message}`);
    }
  }

  // 1b. Font face table (trailer entry 0xd8 -> list of 0xd7 entries). The Character `Font`
  // value is the zero-based index in this list. Each entry: u32 flags, u32 charset/pitch,
  // then a NUL-terminated UTF-16LE face name.
  const fontsPtr = trailerEntries.find((e) => e.type === 0xd8 && e.length > 0);
  if (fontsPtr) {
    try {
      const fontList = parseVsdV11PointerList(extractPointerSlice(docStream, fontsPtr), version, {
        isTrailer: false,
        maxDocLength: docStream.length,
      });
      fontList.forEach((entry, index) => {
        if (entry.type !== 0xd7 || entry.length <= 8) return;
        const bytes = extractPointerSlice(docStream, entry);
        let name = '';
        for (let o = 8; o + 1 < bytes.length; o += 2) {
          const code = bytes[o] | (bytes[o + 1] << 8);
          if (code === 0) break;
          name += String.fromCharCode(code);
        }
        if (name.trim()) doc.faceNames[index] = name.trim();
      });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      warnings.push(`Failed to extract VSD11 font table (0xd8): ${message}`);
    }
  }

  // 2. PagesList (trailer entry type 0x27) -> Page streams (type 0x15)
  const pagesListPtr = trailerEntries.find((e) => e.type === 0x27 && e.length > 0);
  if (pagesListPtr) {
    try {
      const pagesListBytes = extractPointerSlice(docStream, pagesListPtr);
      const pageListEntries = parseVsdV11PointerList(pagesListBytes, version, {
        maxDocLength: docStream.length,
      });

      let pageIndex = 0;
      for (const entry of pageListEntries) {
        if (entry.type !== 0x15 || entry.length === 0) {
          continue;
        }
        try {
          const pageBytes = extractPointerSlice(docStream, entry);
          pages.push(parseVsd11PageStream(pageBytes, pageIndex, version, doc.colors, warnings));
          pageIndex += 1;
        } catch (err) {
          const message = err instanceof Error ? err.message : String(err);
          warnings.push(`Failed to decode VSD11 page #${pageIndex + 1} stream: ${message}`);
        }
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      warnings.push(`Failed to extract VSD11 PagesList (0x27): ${message}`);
    }
  }

  if (pages.length === 0) {
    pages.push(createPage({ id: 0, name: 'Page-1' }));
  }

  return {
    document: doc,
    version,
    warnings,
  };
}

/**
 * Reads a legacy OLE2 binary Visio file (`.vsd`, `.vss`, `.vst`) from raw bytes
 * and returns a unified `VDocument` together with detected format version and warnings.
 */
export function readVsd(bytes: Uint8Array, fileName = 'Drawing.vsd'): VsdReadResult {
  const ole = readOleVisioDocument(bytes);
  const warnings: string[] = [];
  const allChunks: VsdChunk[] = [];

  let trailerStream: Uint8Array = new Uint8Array(0);
  try {
    trailerStream = extractPointerSlice(ole.stream, ole.trailerPointer);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    warnings.push(`Failed to extract trailer stream: ${message}`);
    const empty = parseVsdChunkStream([], ole.version, fileName);
    return {
      document: empty.document,
      version: empty.version,
      warnings: [...warnings, ...empty.warnings],
    };
  }

  // Real Visio 2003–2010 (v11) pointer-tree container:
  // trailer pointer has type 0x14 and format 0x50/0x52 pointing to a valid v11 trailer table.
  if (
    ole.version >= 11 &&
    ole.trailerPointer.type === 0x14 &&
    (ole.trailerPointer.format & 0xf0) === 0x50
  ) {
    const v11Entries = parseVsdV11PointerList(trailerStream, ole.version, {
      isTrailer: true,
      maxDocLength: ole.stream.length,
    });
    if (v11Entries.some((e) => e.type === 0x27 && e.length > 0)) {
      return readVsdV11PointerTree(ole.stream, ole.version, v11Entries, fileName, warnings);
    }
  }

  const visited = new Set<string>([pointerKey(ole.trailerPointer)]);

  // Guard against misinterpreting a direct chunk stream as a pointer list.
  let plausiblePointerList = false;
  if (trailerStream.length >= 12) {
    const listOffset = readU32LE(trailerStream, 0);
    if (listOffset >= 4 && listOffset + 8 <= trailerStream.length) {
      const declaredCount = readU32LE(trailerStream, listOffset);
      const expectedEnd = listOffset + 8 + declaredCount * 18;
      if (declaredCount > 0 && expectedEnd <= trailerStream.length) {
        const candidatePointers = parseVsdPointerList(trailerStream, ole.version);
        const exactLengthMatch = expectedEnd === trailerStream.length;
        const allPointersInBounds = candidatePointers.every(
          (ptr) =>
            ptr.length === 0 || (ptr.offset >= 0x36 && ptr.offset + ptr.length <= ole.stream.length),
        );
        const hasNonEmptyPointer = candidatePointers.some((ptr) => ptr.length > 0);
        plausiblePointerList =
          hasNonEmptyPointer && (allPointersInBounds || (exactLengthMatch && candidatePointers.some((ptr) => ptr.length > 0 && ptr.offset >= 0x36 && ptr.offset + ptr.length <= ole.stream.length)));
      }
    }
  }

  const pointers = plausiblePointerList ? parseVsdPointerList(trailerStream, ole.version) : [];

  let childChunksFound = 0;
  for (const ptr of pointers) {
    if (ptr.length === 0) {
      continue;
    }
    const key = pointerKey(ptr);
    if (visited.has(key)) {
      continue;
    }
    visited.add(key);

    let childStream: Uint8Array;
    try {
      childStream = extractPointerSlice(ole.stream, ptr);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      warnings.push(
        `Failed to extract child stream for pointer type 0x${ptr.type.toString(16)} at offset ${ptr.offset}: ${message}`,
      );
      continue;
    }

    const parsed = parseVsdChunks(childStream, ole.version);
    warnings.push(...parsed.warnings);
    if (parsed.chunks.length > 0) {
      childChunksFound += parsed.chunks.length;
      allChunks.push(...parsed.chunks);
    }
  }

  // Graceful fallback: if trailer did not reference chunk-bearing child streams,
  // attempt to parse framed chunks directly from the trailer stream itself.
  if (childChunksFound === 0 && trailerStream.length > 0) {
    const parsedTrailer = parseVsdChunks(trailerStream, ole.version);
    warnings.push(...parsedTrailer.warnings);
    allChunks.push(...parsedTrailer.chunks);
  }

  const result = parseVsdChunkStream(allChunks, ole.version, fileName);
  return {
    document: result.document,
    version: result.version,
    warnings: [...warnings, ...result.warnings],
  };
}
