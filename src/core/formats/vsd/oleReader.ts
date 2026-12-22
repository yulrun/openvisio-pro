/**
 * OLE2 Compound File Binary (CFB) extractor for legacy Visio binary files
 * (`.vsd`, `.vss`, `.vst` — Visio 2000/2002 v6 and Visio 2003–2010 v11).
 *
 * Pure TypeScript core module: zero React/DOM dependencies.
 */

import * as CFB from 'cfb';

/** Exact 20-byte ASCII magic signature at offset 0x00 of the `VisioDocument` stream. */
export const VISIO_MAGIC = 'Visio (TM) Drawing\r\n';

/** Magic prefix without line terminator (18 bytes) to allow `\r\n` or `\n`. */
const VISIO_MAGIC_PREFIX = 'Visio (TM) Drawing';

/** Byte offset of the 1-byte format version field (e.g. 6 or 11). */
export const VSD_HEADER_VERSION_OFFSET = 0x1a;

/** Byte offset of the uint32le total file/stream length field. */
export const VSD_HEADER_FILE_LENGTH_OFFSET = 0x1c;

/** Byte offset of the 18-byte trailer pointer record. */
export const VSD_HEADER_TRAILER_PTR_OFFSET = 0x24;

/** Size in bytes of a Visio v6/v11 pointer record. */
export const VSD_POINTER_SIZE = 18;

/** Minimum `VisioDocument` stream length required to read the fixed header + trailer pointer. */
const VSD_MIN_HEADER_LENGTH = VSD_HEADER_TRAILER_PTR_OFFSET + VSD_POINTER_SIZE;

/**
 * Decoded 18-byte Visio binary pointer record pointing to a sub-stream
 * inside the `VisioDocument` stream.
 */
export interface VsdPointer {
  type: number;
  address: number;
  offset: number;
  length: number;
  format: number;
  isCompressed: boolean;
}

/**
 * Extracted OLE2 `VisioDocument` stream and parsed header metadata.
 */
export interface OleVisioDocument {
  stream: Uint8Array;
  version: number;
  fileLength: number;
  trailerPointer: VsdPointer;
  isLegacyBinary: boolean;
  streamNames: string[];
}

/**
 * Structured error thrown when an input is not a valid legacy OLE2 Visio file
 * or a binary header/pointer record is truncated or malformed.
 */
export class VsdFormatError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'VsdFormatError';
    Object.setPrototypeOf(this, VsdFormatError.prototype);
  }
}

/**
 * Reads an 18-byte Visio binary pointer record from `bytes` at `offset`.
 *
 * Layout (v6 and v11):
 * - `+0x00` `type`    (`u32le`)
 * - `+0x04` `address` (`u32le`)
 * - `+0x08` `offset`  (`u32le`)
 * - `+0x0C` `length`  (`u32le`)
 * - `+0x10` `format`  (`u16le`); bit 1 (`format & 2`) indicates LZSS compression.
 */
export function readVsdPointer(bytes: Uint8Array, offset: number, version: number): VsdPointer {
  if (!Number.isInteger(offset) || offset < 0 || offset + VSD_POINTER_SIZE > bytes.length) {
    throw new VsdFormatError(
      `Truncated VSD v${version} pointer at offset ${offset} (stream length ${bytes.length}, need ${VSD_POINTER_SIZE} bytes).`,
    );
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const type = view.getUint32(offset, true);
  const address = view.getUint32(offset + 4, true);
  const ptrOffset = view.getUint32(offset + 8, true);
  const length = view.getUint32(offset + 12, true);
  const format = view.getUint16(offset + 16, true);

  return {
    type,
    address,
    offset: ptrOffset,
    length,
    format,
    isCompressed: (format & 2) !== 0,
  };
}

function toUint8Array(content: CFB.CFB$Blob | undefined): Uint8Array {
  if (!content) {
    throw new VsdFormatError('OLE2 entry "VisioDocument" has no stream content.');
  }
  if (content instanceof Uint8Array) {
    // Copy to avoid sharing an oversized backing buffer from Node Buffer pools or CFB internals.
    return Uint8Array.from(content);
  }
  return Uint8Array.from(content);
}

function validateMagicHeader(stream: Uint8Array): void {
  const prefixLen = VISIO_MAGIC_PREFIX.length; // 18 bytes
  if (stream.length < prefixLen + 1) {
    throw new VsdFormatError(
      `VisioDocument stream is too short to contain magic header (${stream.length} bytes).`,
    );
  }

  for (let i = 0; i < prefixLen; i++) {
    if (stream[i] !== VISIO_MAGIC_PREFIX.charCodeAt(i)) {
      throw new VsdFormatError(
        `Invalid VisioDocument magic header: expected "${VISIO_MAGIC_PREFIX}".`,
      );
    }
  }

  const b18 = stream[prefixLen];
  const b19 = stream.length > prefixLen + 1 ? stream[prefixLen + 1] : -1;
  const hasCrLf = b18 === 0x0d && b19 === 0x0a;
  const hasLf = b18 === 0x0a;

  if (!hasCrLf && !hasLf) {
    throw new VsdFormatError(
      'Invalid VisioDocument magic header terminator: expected CRLF (\\r\\n) or LF (\\n).',
    );
  }
}

function findVisioDocumentEntry(container: CFB.CFB$Container): CFB.CFB$Entry | null {
  const direct = CFB.find(container, '/VisioDocument');
  if (direct) {
    return direct;
  }

  const target = 'visiodocument';
  for (let i = 0; i < container.FullPaths.length; i++) {
    const fullPath = container.FullPaths[i];
    const normalized = fullPath.toLowerCase();
    const lastSegment = normalized.split('/').pop() ?? '';
    if (normalized === `/${target}` || lastSegment === target) {
      return container.FileIndex[i] ?? null;
    }
  }

  return null;
}

/**
 * Parses an OLE2 Compound File Binary container (`.vsd`, `.vss`, `.vst`)
 * and extracts the `VisioDocument` stream plus its fixed binary header.
 */
export function readOleVisioDocument(bytes: Uint8Array): OleVisioDocument {
  if (!(bytes instanceof Uint8Array) || bytes.length < 8) {
    throw new VsdFormatError(
      `Invalid OLE2 Visio file: input is too short (${bytes?.length ?? 0} bytes).`,
    );
  }

  // Check OLE2 magic signature D0 CF 11 E0 A1 B1 1A E1 before delegating to CFB.
  const isOle2 =
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 &&
    bytes[5] === 0xb1 &&
    bytes[6] === 0x1a &&
    bytes[7] === 0xe1;

  if (!isOle2) {
    throw new VsdFormatError(
      'Invalid OLE2 container: missing Compound File Binary signature (D0 CF 11 E0 A1 B1 1A E1).',
    );
  }

  let container: CFB.CFB$Container;
  try {
    container = CFB.read(bytes, { type: 'array' });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    throw new VsdFormatError(`Failed to parse OLE2 container: ${message}`);
  }

  const entry = findVisioDocumentEntry(container);
  if (!entry) {
    throw new VsdFormatError(
      `OLE2 container is missing required "VisioDocument" stream (found: ${container.FullPaths.join(', ')}).`,
    );
  }

  const stream = toUint8Array(entry.content);
  if (stream.length < VSD_MIN_HEADER_LENGTH) {
    throw new VsdFormatError(
      `VisioDocument stream is truncated (${stream.length} bytes, minimum ${VSD_MIN_HEADER_LENGTH}).`,
    );
  }

  validateMagicHeader(stream);

  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  const version = stream[VSD_HEADER_VERSION_OFFSET];
  const fileLength = view.getUint32(VSD_HEADER_FILE_LENGTH_OFFSET, true);
  const trailerPointer = readVsdPointer(stream, VSD_HEADER_TRAILER_PTR_OFFSET, version);

  return {
    stream,
    version,
    fileLength,
    trailerPointer,
    isLegacyBinary: true,
    streamNames: container.FullPaths.slice(),
  };
}
