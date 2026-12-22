/**
 * Native OPC XML Reader for Microsoft Visio modern formats:
 * .vsdx, .vssx, .vstx, .vsdm, .vssm, .vstm
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * All spatial coordinates remain in Visio Inches (IN), bottom-left Y-up,
 * and angles in Radians (RAD), counter-clockwise.
 */

import type {
  VCell,
  VConnect,
  VDocument,
  VDocumentMetadata,
  VForeignData,
  VMaster,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
  VShapeType,
  VStyleSheet,
  VTextRun,
} from '@/types/visio';
import { VISIO_DEFAULT_FACES, VISIO_STANDARD_COLORS } from '@/core/document/factory';
import {
  CONTENT_TYPE_VSSM,
  CONTENT_TYPE_VSSX,
  CONTENT_TYPE_VSTM,
  CONTENT_TYPE_VSTX,
  OFFICE_REL_NS,
  OpcPackage,
  REL_TYPE_APP_PROPS,
  REL_TYPE_CORE_PROPS,
  REL_TYPE_DOCUMENT,
  REL_TYPE_MASTERS,
  REL_TYPE_PAGES,
  type XmlDocument,
  type XmlElement,
} from './opcPackage';

const REL_TYPE_CUSTOM_PROPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties';

export interface VsdxReadOptions {
  fileName?: string;
  sourceFormat?: VDocumentMetadata['sourceFormat'];
}

export interface VsdxReadResult {
  document: VDocument;
  warnings: string[];
}

const DEFAULT_DOCUMENT_PATH = 'visio/document.xml';
const DEFAULT_CORE_PROPS_PATH = 'docProps/core.xml';
const DEFAULT_APP_PROPS_PATH = 'docProps/app.xml';
const DEFAULT_CUSTOM_PROPS_PATH = 'docProps/custom.xml';
const DEFAULT_MASTERS_PATH = 'visio/masters/masters.xml';
const DEFAULT_PAGES_PATH = 'visio/pages/pages.xml';

const NUMERIC_VALUE_RE = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
const BASE64_CHARS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  emf: 'image/emf',
  wmf: 'image/wmf',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  ico: 'image/x-icon',
};

const MIME_BY_COMPRESSION: Record<string, string> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  jpg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  emf: 'image/emf',
  wmf: 'image/wmf',
  tiff: 'image/tiff',
  tif: 'image/tiff',
  webp: 'image/webp',
};

const VALID_SHAPE_TYPES = new Set<VShapeType>(['Shape', 'Group', 'Guide', 'Foreign']);
const VALID_FOREIGN_TYPES = new Set<VForeignData['foreignType']>([
  'Bitmap',
  'Metafile',
  'Object',
  'SVG',
]);

// ---------------------------------------------------------------------------
// Pure Helpers
// ---------------------------------------------------------------------------

function uint8ToBase64(bytes: Uint8Array): string {
  let result = '';
  const len = bytes.length;
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i];
    const b1 = i + 1 < len ? bytes[i + 1] : 0;
    const b2 = i + 2 < len ? bytes[i + 2] : 0;

    result += BASE64_CHARS[b0 >> 2];
    result += BASE64_CHARS[((b0 & 0x03) << 4) | (b1 >> 4)];
    result += i + 1 < len ? BASE64_CHARS[((b1 & 0x0f) << 2) | (b2 >> 6)] : '=';
    result += i + 2 < len ? BASE64_CHARS[b2 & 0x3f] : '=';
  }
  return result;
}

function base64ToUint8Prefix(base64: string, maxBytes = 64): Uint8Array {
  const clean = base64.replace(/\s+/g, '');
  const maxChars = Math.min(clean.length, Math.ceil(maxBytes / 3) * 4);
  const out: number[] = [];

  for (let i = 0; i + 3 < maxChars && out.length < maxBytes; i += 4) {
    const c0 = BASE64_CHARS.indexOf(clean[i]);
    const c1 = BASE64_CHARS.indexOf(clean[i + 1]);
    const c2 = clean[i + 2] === '=' ? -1 : BASE64_CHARS.indexOf(clean[i + 2]);
    const c3 = clean[i + 3] === '=' ? -1 : BASE64_CHARS.indexOf(clean[i + 3]);
    if (c0 < 0 || c1 < 0) break;

    out.push((c0 << 2) | (c1 >> 4));
    if (c2 >= 0 && out.length < maxBytes) {
      out.push(((c1 & 0x0f) << 4) | (c2 >> 2));
    }
    if (c3 >= 0 && out.length < maxBytes) {
      out.push(((c2 & 0x03) << 6) | c3);
    }
  }

  return new Uint8Array(out);
}

function detectSupportedIconMime(cleanBase64: string): string | undefined {
  const head = base64ToUint8Prefix(cleanBase64, 64);
  if (head.length < 4) {
    return undefined;
  }
  // PNG: 89 50 4E 47
  if (head[0] === 0x89 && head[1] === 0x50 && head[2] === 0x4e && head[3] === 0x47) {
    return 'image/png';
  }
  // JPEG: FF D8 FF
  if (head[0] === 0xff && head[1] === 0xd8 && head[2] === 0xff) {
    return 'image/jpeg';
  }
  // GIF: 47 49 46
  if (head[0] === 0x47 && head[1] === 0x49 && head[2] === 0x46) {
    return 'image/gif';
  }
  // SVG: starts with "<svg" or "<?xml" (after optional BOM/whitespace)
  let offset = 0;
  if (head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf) {
    offset = 3;
  }
  const textPrefix = Array.from(head.subarray(offset))
    .map((b) => String.fromCharCode(b))
    .join('')
    .trimStart()
    .toLowerCase();
  if (textPrefix.startsWith('<svg') || textPrefix.startsWith('<?xml')) {
    return 'image/svg+xml';
  }
  // Legacy Visio DIB / ICO / unsupported formats -> let vector MasterThumbnail render
  return undefined;
}

function getFileExtension(path: string): string {
  const lastSlash = path.lastIndexOf('/');
  const base = lastSlash === -1 ? path : path.slice(lastSlash + 1);
  const lastDot = base.lastIndexOf('.');
  if (lastDot === -1 || lastDot === base.length - 1) {
    return '';
  }
  return base.slice(lastDot + 1).toLowerCase();
}

function detectSourceFormat(
  fileName: string | undefined,
  explicit: VDocumentMetadata['sourceFormat'] | undefined,
  documentContentType: string | undefined,
): VDocumentMetadata['sourceFormat'] {
  if (explicit) {
    return explicit;
  }
  if (fileName) {
    const ext = getFileExtension(fileName);
    if (ext === 'vssx' || ext === 'vssm') {
      return 'vssx';
    }
    if (ext === 'vstx' || ext === 'vstm') {
      return 'vstx';
    }
    if (ext === 'vsdx' || ext === 'vsdm') {
      return 'vsdx';
    }
  }
  if (documentContentType === CONTENT_TYPE_VSSX || documentContentType === CONTENT_TYPE_VSSM) {
    return 'vssx';
  }
  if (documentContentType === CONTENT_TYPE_VSTX || documentContentType === CONTENT_TYPE_VSTM) {
    return 'vstx';
  }
  return 'vsdx';
}

function isElement(node: { nodeType: number } | null): node is XmlElement {
  return node !== null && node.nodeType === 1;
}

function getChildElements(parent: XmlElement, localName?: string): XmlElement[] {
  const out: XmlElement[] = [];
  const children = parent.childNodes;
  for (let i = 0; i < children.length; i++) {
    const child = children.item(i);
    if (isElement(child) && (localName === undefined || child.localName === localName)) {
      out.push(child);
    }
  }
  return out;
}

function getFirstChildElement(parent: XmlElement, localName: string): XmlElement | undefined {
  const children = parent.childNodes;
  for (let i = 0; i < children.length; i++) {
    const child = children.item(i);
    if (isElement(child) && child.localName === localName) {
      return child;
    }
  }
  return undefined;
}

function getOptionalAttr(el: XmlElement, name: string): string | undefined {
  if (!el.hasAttribute(name)) {
    return undefined;
  }
  return el.getAttribute(name) ?? undefined;
}

function getIntAttr(el: XmlElement, name: string): number | undefined {
  const raw = getOptionalAttr(el, name);
  if (raw === undefined || raw.trim() === '') {
    return undefined;
  }
  const parsed = Number.parseInt(raw, 10);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function getRelId(el: XmlElement): string | undefined {
  const nsVal = el.getAttributeNS(OFFICE_REL_NS, 'id');
  if (nsVal) {
    return nsVal;
  }
  const prefixedVal = getOptionalAttr(el, 'r:id');
  if (prefixedVal) {
    return prefixedVal;
  }
  return getOptionalAttr(el, 'id');
}

function findPartByRelType(
  pkg: OpcPackage,
  sourcePartPath: string,
  relType: string,
  fallbackPath: string,
): string | undefined {
  const rel = pkg.getRelationships(sourcePartPath).find((r) => r.type === relType);
  if (rel) {
    const resolved = pkg.resolveRelationshipTarget(sourcePartPath, rel.id);
    if (resolved && pkg.hasPart(resolved)) {
      return resolved;
    }
  }
  return pkg.hasPart(fallbackPath) ? fallbackPath : undefined;
}

function tryGetXml(
  pkg: OpcPackage,
  path: string,
  warnings: string[],
): XmlDocument | undefined {
  if (!pkg.hasPart(path)) {
    return undefined;
  }
  try {
    return pkg.getXml(path);
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    warnings.push(`Failed to parse XML part "${path}": ${detail}`);
    return undefined;
  }
}

function getSectionKey(name: string, index: number | undefined): string {
  return index !== undefined ? `${name}:${index}` : name;
}

// ---------------------------------------------------------------------------
// Core Metadata Parser
// ---------------------------------------------------------------------------

function parseCoreProps(
  pkg: OpcPackage,
  defaultTitle: string,
  warnings: string[],
): Omit<VDocumentMetadata, 'sourceFormat' | 'fileName'> {
  const now = new Date().toISOString();
  const meta: Omit<VDocumentMetadata, 'sourceFormat' | 'fileName'> = {
    title: defaultTitle,
    creator: '',
    createdAt: now,
    modifiedAt: now,
  };

  const corePath = findPartByRelType(pkg, '', REL_TYPE_CORE_PROPS, DEFAULT_CORE_PROPS_PATH);
  if (corePath) {
    const doc = tryGetXml(pkg, corePath, warnings);
    const root = doc?.documentElement;
    if (root) {
      for (const child of getChildElements(root)) {
        const value = (child.textContent ?? '').trim();
        if (value === '') {
          continue;
        }
        switch (child.localName) {
          case 'title':
            meta.title = value;
            break;
          case 'creator':
            meta.creator = value;
            break;
          case 'subject':
            meta.subject = value;
            break;
          case 'keywords':
            meta.keywords = value;
            break;
          case 'description':
            meta.description = value;
            break;
          case 'category':
            meta.category = value;
            break;
          case 'lastModifiedBy':
            meta.lastModifiedBy = value;
            break;
          case 'lastPrinted':
            meta.lastPrintedAt = value;
            break;
          case 'language':
            meta.language = value;
            break;
          case 'created':
            meta.createdAt = value;
            break;
          case 'modified':
            meta.modifiedAt = value;
            break;
          default:
            break;
        }
      }
    }
  }

  const appPath = findPartByRelType(pkg, '', REL_TYPE_APP_PROPS, DEFAULT_APP_PROPS_PATH);
  if (appPath) {
    const doc = tryGetXml(pkg, appPath, warnings);
    const root = doc?.documentElement;
    if (root) {
      for (const child of getChildElements(root)) {
        const value = (child.textContent ?? '').trim();
        if (value === '') {
          continue;
        }
        switch (child.localName) {
          case 'Template':
            meta.template = value;
            break;
          case 'Manager':
            meta.manager = value;
            break;
          case 'Company':
            meta.company = value;
            break;
          case 'HyperlinkBase':
            meta.hyperlinkBase = value;
            break;
          default:
            break;
        }
      }
    }
  }

  const customPath = findPartByRelType(pkg, '', REL_TYPE_CUSTOM_PROPS, DEFAULT_CUSTOM_PROPS_PATH);
  if (customPath) {
    const doc = tryGetXml(pkg, customPath, warnings);
    const root = doc?.documentElement;
    if (root) {
      const customProps: Record<string, string> = {};
      for (const child of getChildElements(root, 'property')) {
        const propName = getOptionalAttr(child, 'name');
        if (!propName) {
          continue;
        }
        const valueEl = getChildElements(child)[0];
        const value = ((valueEl ? valueEl.textContent : child.textContent) ?? '').trim();
        customProps[propName] = value;
      }
      if (Object.keys(customProps).length > 0) {
        meta.customProperties = customProps;
      }
    }
  }

  return meta;
}

// ---------------------------------------------------------------------------
// ShapeSheet / Cell / Section / Row Parsers
// ---------------------------------------------------------------------------

function parseCell(el: XmlElement): VCell | undefined {
  const name = getOptionalAttr(el, 'N');
  if (!name) {
    return undefined;
  }

  const value = getOptionalAttr(el, 'V') ?? '';
  const unit = getOptionalAttr(el, 'U');
  const formula = getOptionalAttr(el, 'F');
  const err = getOptionalAttr(el, 'E');

  const cell: VCell = { name, value };

  if (unit !== undefined && unit !== '') {
    cell.unit = unit;
  }
  if (formula !== undefined) {
    cell.formula = formula;
  }
  if (err !== undefined && err !== '') {
    cell.err = err;
  }

  if (
    unit !== 'STR' &&
    unit !== 'COLOR' &&
    unit !== 'DATE' &&
    NUMERIC_VALUE_RE.test(value)
  ) {
    const numeric = Number(value);
    if (Number.isFinite(numeric)) {
      cell.numericValue = Object.is(numeric, -0) ? 0 : numeric;
    }
  }

  return cell;
}

function parseRow(el: XmlElement): VRow {
  const row: VRow = { cells: {} };

  const index = getIntAttr(el, 'IX');
  if (index !== undefined) {
    row.index = index;
  }
  const name = getOptionalAttr(el, 'N');
  if (name !== undefined) {
    row.name = name;
  }
  const type = getOptionalAttr(el, 'T');
  if (type !== undefined) {
    row.type = type;
  }
  const delAttr = getOptionalAttr(el, 'Del');
  if (delAttr === '1' || delAttr === 'true') {
    row.del = true;
  }

  for (const child of getChildElements(el, 'Cell')) {
    const cell = parseCell(child);
    if (cell) {
      row.cells[cell.name] = cell;
    }
  }

  return row;
}

function parseSection(el: XmlElement): VSection | undefined {
  const name = getOptionalAttr(el, 'N');
  if (!name) {
    return undefined;
  }

  const section: VSection = {
    name,
    cells: {},
    rows: [],
  };

  const index = getIntAttr(el, 'IX');
  if (index !== undefined) {
    section.index = index;
  }

  for (const child of getChildElements(el)) {
    if (child.localName === 'Cell') {
      const cell = parseCell(child);
      if (cell) {
        section.cells[cell.name] = cell;
      }
    } else if (child.localName === 'Row') {
      section.rows.push(parseRow(child));
    }
  }

  return section;
}

function parseShapeSheet(el: XmlElement): VShapeSheet {
  const sheet: VShapeSheet = {
    cells: {},
    sections: {},
  };

  for (const child of getChildElements(el)) {
    if (child.localName === 'Cell') {
      const cell = parseCell(child);
      if (cell) {
        sheet.cells[cell.name] = cell;
      }
    } else if (child.localName === 'Section') {
      const section = parseSection(child);
      if (section) {
        const key = getSectionKey(section.name, section.index);
        sheet.sections[key] = section;
      }
    }
  }

  return sheet;
}

function mergeShapeSheets(base: VShapeSheet, override: VShapeSheet): VShapeSheet {
  return {
    cells: { ...base.cells, ...override.cells },
    sections: { ...base.sections, ...override.sections },
  };
}

// ---------------------------------------------------------------------------
// Text Runs & ForeignData Parsers
// ---------------------------------------------------------------------------

function parseTextRuns(textEl: XmlElement): VTextRun[] {
  const runs: VTextRun[] = [];
  let currentCp: number | undefined;
  let currentPp: number | undefined;
  let currentTp: number | undefined;

  const applyFormat = (run: VTextRun): VTextRun => {
    if (currentCp !== undefined) {
      run.cp = currentCp;
    }
    if (currentPp !== undefined) {
      run.pp = currentPp;
    }
    if (currentTp !== undefined) {
      run.tp = currentTp;
    }
    return run;
  };

  const children = textEl.childNodes;
  for (let i = 0; i < children.length; i++) {
    const node = children.item(i);
    if (!node) {
      continue;
    }
    if (node.nodeType === 3 || node.nodeType === 4) {
      const value = node.nodeValue ?? '';
      if (value.length > 0) {
        runs.push(applyFormat({ text: value }));
      }
    } else if (isElement(node)) {
      switch (node.localName) {
        case 'cp':
          currentCp = getIntAttr(node, 'IX');
          break;
        case 'pp':
          currentPp = getIntAttr(node, 'IX');
          break;
        case 'tp':
          currentTp = getIntAttr(node, 'IX');
          break;
        case 'fld': {
          const fldIndex = getIntAttr(node, 'IX');
          const fldRun: VTextRun = { text: node.textContent ?? '' };
          if (fldIndex !== undefined) {
            fldRun.fld = fldIndex;
          }
          runs.push(applyFormat(fldRun));
          break;
        }
        default: {
          const fallbackText = node.textContent ?? '';
          if (fallbackText.length > 0) {
            runs.push(applyFormat({ text: fallbackText }));
          }
          break;
        }
      }
    }
  }

  return runs;
}

function guessMediaMimeType(
  pkg: OpcPackage,
  targetPath: string,
  compressionType?: string,
): string {
  const ct = pkg.getContentTypes();
  if (ct.overrides[targetPath]) {
    return ct.overrides[targetPath];
  }
  const ext = getFileExtension(targetPath);
  if (ext && ct.defaults[ext]) {
    return ct.defaults[ext];
  }
  if (ext && MIME_BY_EXT[ext]) {
    return MIME_BY_EXT[ext];
  }
  if (compressionType) {
    const compKey = compressionType.toLowerCase();
    if (MIME_BY_COMPRESSION[compKey]) {
      return MIME_BY_COMPRESSION[compKey];
    }
  }
  return 'application/octet-stream';
}

function parseForeignData(
  pkg: OpcPackage,
  sourcePartPath: string,
  el: XmlElement,
  warnings: string[],
): VForeignData {
  const rawType = getOptionalAttr(el, 'ForeignType') ?? 'Object';
  const foreignType: VForeignData['foreignType'] = VALID_FOREIGN_TYPES.has(
    rawType as VForeignData['foreignType'],
  )
    ? (rawType as VForeignData['foreignType'])
    : 'Object';

  const foreignData: VForeignData = { foreignType };

  const compressionType = getOptionalAttr(el, 'CompressionType');
  if (compressionType !== undefined && compressionType !== '') {
    foreignData.compressionType = compressionType;
  }

  const relEl = getFirstChildElement(el, 'Rel');
  if (relEl) {
    const relId = getRelId(relEl);
    if (relId) {
      foreignData.mediaRelId = relId;
      const targetPath = pkg.resolveRelationshipTarget(sourcePartPath, relId);
      if (targetPath && pkg.hasPart(targetPath)) {
        const bytes = pkg.getBinary(targetPath);
        if (bytes) {
          const mime = guessMediaMimeType(pkg, targetPath, compressionType);
          foreignData.dataUrl = `data:${mime};base64,${uint8ToBase64(bytes)}`;
        }
      } else {
        warnings.push(
          `ForeignData relationship "${relId}" in "${sourcePartPath}" did not resolve to an embedded part.`,
        );
      }
    }
  } else {
    const inlineText = (el.textContent ?? '').replace(/\s+/g, '');
    if (inlineText.length > 0) {
      const mime =
        compressionType && MIME_BY_COMPRESSION[compressionType.toLowerCase()]
          ? MIME_BY_COMPRESSION[compressionType.toLowerCase()]
          : foreignType === 'SVG'
            ? 'image/svg+xml'
            : 'application/octet-stream';
      foreignData.dataUrl = `data:${mime};base64,${inlineText}`;
    }
  }

  return foreignData;
}

// ---------------------------------------------------------------------------
// Shape & Connects Parsers
// ---------------------------------------------------------------------------

function parseShape(
  pkg: OpcPackage,
  sourcePartPath: string,
  el: XmlElement,
  warnings: string[],
  inheritedMasterId?: number,
): VShape {
  const id = getIntAttr(el, 'ID') ?? 0;
  const rawNameU = getOptionalAttr(el, 'NameU');
  const rawName = getOptionalAttr(el, 'Name');
  const name = rawName ?? rawNameU ?? `Sheet.${id}`;
  const nameU = rawNameU ?? rawName ?? name;

  const rawType = getOptionalAttr(el, 'Type') ?? 'Shape';
  const type: VShapeType = VALID_SHAPE_TYPES.has(rawType as VShapeType)
    ? (rawType as VShapeType)
    : 'Shape';

  const shape: VShape = {
    id,
    name,
    nameU,
    type,
    sheet: parseShapeSheet(el),
    shapes: [],
  };

  const masterId = getIntAttr(el, 'Master');
  if (masterId !== undefined) {
    shape.masterId = masterId;
  }
  const masterShapeId = getIntAttr(el, 'MasterShape');
  if (masterShapeId !== undefined) {
    shape.masterShapeId = masterShapeId;
  }
  if (shape.masterShapeId !== undefined && shape.masterId === undefined && inheritedMasterId !== undefined) {
    shape.masterId = inheritedMasterId;
  }
  const effectiveMasterId = shape.masterId ?? inheritedMasterId;

  const lineStyle = getIntAttr(el, 'LineStyle');
  if (lineStyle !== undefined) {
    shape.lineStyle = lineStyle;
  }
  const fillStyle = getIntAttr(el, 'FillStyle');
  if (fillStyle !== undefined) {
    shape.fillStyle = fillStyle;
  }
  const textStyle = getIntAttr(el, 'TextStyle');
  if (textStyle !== undefined) {
    shape.textStyle = textStyle;
  }

  const textEl = getFirstChildElement(el, 'Text');
  if (textEl) {
    const runs = parseTextRuns(textEl);
    if (runs.length > 0) {
      shape.text = runs;
    }
  }

  const foreignEl = getFirstChildElement(el, 'ForeignData');
  if (foreignEl) {
    shape.foreignData = parseForeignData(pkg, sourcePartPath, foreignEl, warnings);
  }

  const subShapesEl = getFirstChildElement(el, 'Shapes');
  if (subShapesEl) {
    for (const subShapeEl of getChildElements(subShapesEl, 'Shape')) {
      shape.shapes.push(parseShape(pkg, sourcePartPath, subShapeEl, warnings, effectiveMasterId));
    }
  }

  return shape;
}

function parseConnects(connectsEl: XmlElement): VConnect[] {
  const connects: VConnect[] = [];
  for (const el of getChildElements(connectsEl, 'Connect')) {
    const fromSheet = getIntAttr(el, 'FromSheet');
    const toSheet = getIntAttr(el, 'ToSheet');
    if (fromSheet === undefined || toSheet === undefined) {
      continue;
    }
    connects.push({
      fromSheet,
      fromCell: getOptionalAttr(el, 'FromCell') ?? '',
      fromPart: getIntAttr(el, 'FromPart') ?? 0,
      toSheet,
      toCell: getOptionalAttr(el, 'ToCell') ?? '',
      toPart: getIntAttr(el, 'ToPart') ?? 0,
    });
  }
  return connects;
}

// ---------------------------------------------------------------------------
// Document, Masters, and Pages Parsers
// ---------------------------------------------------------------------------

function parseDocumentPart(docXml: XmlDocument): {
  colors: Record<number, string>;
  faceNames: Record<number, string>;
  styleSheets: Record<number, VStyleSheet>;
  documentSheet: VShapeSheet;
} {
  const root = docXml.documentElement;
  let colors: Record<number, string> = {};
  let faceNames: Record<number, string> = {};
  const styleSheets: Record<number, VStyleSheet> = {};
  let documentSheet: VShapeSheet = { cells: {}, sections: {} };

  if (!root) {
    return {
      colors: { ...VISIO_STANDARD_COLORS },
      faceNames: { ...VISIO_DEFAULT_FACES },
      styleSheets,
      documentSheet,
    };
  }

  const colorsEl = getFirstChildElement(root, 'Colors');
  if (colorsEl) {
    for (const entry of getChildElements(colorsEl, 'ColorEntry')) {
      const ix = getIntAttr(entry, 'IX');
      const rgb = getOptionalAttr(entry, 'RGB');
      if (ix !== undefined && rgb !== undefined) {
        colors[ix] = rgb;
      }
    }
  }
  if (Object.keys(colors).length === 0) {
    colors = { ...VISIO_STANDARD_COLORS };
  }

  const faceNamesEl = getFirstChildElement(root, 'FaceNames');
  if (faceNamesEl) {
    for (const entry of getChildElements(faceNamesEl, 'FaceName')) {
      const id = getIntAttr(entry, 'ID');
      const name = getOptionalAttr(entry, 'Name') ?? getOptionalAttr(entry, 'NameU');
      if (id !== undefined && name !== undefined) {
        faceNames[id] = name;
      }
    }
  }
  if (Object.keys(faceNames).length === 0) {
    faceNames = { ...VISIO_DEFAULT_FACES };
  }

  const styleSheetsEl = getFirstChildElement(root, 'StyleSheets');
  if (styleSheetsEl) {
    for (const el of getChildElements(styleSheetsEl, 'StyleSheet')) {
      const id = getIntAttr(el, 'ID');
      if (id === undefined) {
        continue;
      }
      const rawNameU = getOptionalAttr(el, 'NameU');
      const rawName = getOptionalAttr(el, 'Name');
      const name = rawName ?? rawNameU ?? `Style.${id}`;
      const nameU = rawNameU ?? rawName ?? name;

      const styleSheet: VStyleSheet = {
        id,
        name,
        nameU,
        sheet: parseShapeSheet(el),
      };

      const lineStyle = getIntAttr(el, 'LineStyle');
      if (lineStyle !== undefined) {
        styleSheet.lineStyle = lineStyle;
      }
      const fillStyle = getIntAttr(el, 'FillStyle');
      if (fillStyle !== undefined) {
        styleSheet.fillStyle = fillStyle;
      }
      const textStyle = getIntAttr(el, 'TextStyle');
      if (textStyle !== undefined) {
        styleSheet.textStyle = textStyle;
      }

      styleSheets[id] = styleSheet;
    }
  }

  const documentSheetEl = getFirstChildElement(root, 'DocumentSheet');
  if (documentSheetEl) {
    documentSheet = parseShapeSheet(documentSheetEl);
  }

  return { colors, faceNames, styleSheets, documentSheet };
}

function parseMasters(
  pkg: OpcPackage,
  documentPartPath: string,
  warnings: string[],
): { masters: Record<number, VMaster>; masterOrder: number[] } {
  const masters: Record<number, VMaster> = {};
  const masterOrder: number[] = [];
  const mastersPath = findPartByRelType(
    pkg,
    documentPartPath,
    REL_TYPE_MASTERS,
    DEFAULT_MASTERS_PATH,
  );
  if (!mastersPath) {
    return { masters, masterOrder };
  }

  const mastersDoc = tryGetXml(pkg, mastersPath, warnings);
  const root = mastersDoc?.documentElement;
  if (!root) {
    return { masters, masterOrder };
  }

  for (const masterEl of getChildElements(root, 'Master')) {
    const id = getIntAttr(masterEl, 'ID');
    if (id === undefined) {
      warnings.push(`Skipping <Master> without numeric ID in "${mastersPath}".`);
      continue;
    }

    const rawNameU = getOptionalAttr(masterEl, 'NameU');
    const rawName = getOptionalAttr(masterEl, 'Name');
    const name = rawName ?? rawNameU ?? `Master.${id}`;
    const nameU = rawNameU ?? rawName ?? name;

    const master: VMaster = {
      id,
      name,
      nameU,
      pageSheet: { cells: {}, sections: {} },
      shapes: [],
    };

    const masterType = getIntAttr(masterEl, 'MasterType');
    if (masterType !== undefined) {
      master.masterType = masterType;
    }
    const uniqueId = getOptionalAttr(masterEl, 'UniqueID');
    if (uniqueId !== undefined) {
      master.uniqueId = uniqueId;
    }
    const baseId = getOptionalAttr(masterEl, 'BaseID');
    if (baseId !== undefined) {
      master.baseId = baseId;
    }
    const prompt = getOptionalAttr(masterEl, 'Prompt');
    if (prompt !== undefined) {
      master.prompt = prompt;
    }

    const iconEl = getFirstChildElement(masterEl, 'Icon');
    if (iconEl) {
      const cleanIconB64 = (iconEl.textContent ?? '').replace(/\s+/g, '');
      if (cleanIconB64.length > 0) {
        const mime = detectSupportedIconMime(cleanIconB64);
        if (mime) {
          master.iconDataUrl = `data:${mime};base64,${cleanIconB64}`;
        }
      }
    }

    const inlinePageSheet = getFirstChildElement(masterEl, 'PageSheet');
    if (inlinePageSheet) {
      master.pageSheet = parseShapeSheet(inlinePageSheet);
    }

    const relEl = getFirstChildElement(masterEl, 'Rel');
    if (relEl) {
      const relId = getRelId(relEl);
      if (relId) {
        const masterContentPath = pkg.resolveRelationshipTarget(mastersPath, relId);
        if (masterContentPath && pkg.hasPart(masterContentPath)) {
          const masterContentDoc = tryGetXml(pkg, masterContentPath, warnings);
          const contentRoot = masterContentDoc?.documentElement;
          if (contentRoot) {
            const contentPageSheet = getFirstChildElement(contentRoot, 'PageSheet');
            if (contentPageSheet) {
              master.pageSheet = mergeShapeSheets(
                master.pageSheet,
                parseShapeSheet(contentPageSheet),
              );
            }
            const shapesEl = getFirstChildElement(contentRoot, 'Shapes');
            if (shapesEl) {
              for (const shapeEl of getChildElements(shapesEl, 'Shape')) {
                master.shapes.push(parseShape(pkg, masterContentPath, shapeEl, warnings));
              }
            }
          }
        } else {
          warnings.push(
            `Master ID=${id} relationship "${relId}" in "${mastersPath}" did not resolve to a valid part.`,
          );
        }
      }
    }

    masters[id] = master;
    masterOrder.push(id);
  }

  return { masters, masterOrder };
}

function parsePages(
  pkg: OpcPackage,
  documentPartPath: string,
  sourceFormat: VDocumentMetadata['sourceFormat'],
  warnings: string[],
): VPage[] {
  const pages: VPage[] = [];
  const pagesPath = findPartByRelType(
    pkg,
    documentPartPath,
    REL_TYPE_PAGES,
    DEFAULT_PAGES_PATH,
  );
  if (!pagesPath) {
    return pages;
  }

  const pagesDoc = tryGetXml(pkg, pagesPath, warnings);
  const root = pagesDoc?.documentElement;
  if (!root) {
    return pages;
  }

  for (const pageEl of getChildElements(root, 'Page')) {
    const id = getIntAttr(pageEl, 'ID') ?? pages.length;
    const rawNameU = getOptionalAttr(pageEl, 'NameU');
    const rawName = getOptionalAttr(pageEl, 'Name');
    const name = rawName ?? rawNameU ?? `Page-${id + 1}`;
    const nameU = rawNameU ?? rawName ?? name;
    const bgAttr = getOptionalAttr(pageEl, 'Background');
    const isBackground = bgAttr === '1' || bgAttr === 'true';
    const backPageId = getIntAttr(pageEl, 'BackPage');

    const page: VPage = {
      id,
      name,
      nameU,
      isBackground,
      sheet: { cells: {}, sections: {} },
      shapes: [],
      connects: [],
    };

    if (backPageId !== undefined) {
      page.backPageId = backPageId;
    }

    const inlinePageSheet = getFirstChildElement(pageEl, 'PageSheet');
    if (inlinePageSheet) {
      page.sheet = parseShapeSheet(inlinePageSheet);
    }

    const relEl = getFirstChildElement(pageEl, 'Rel');
    if (relEl) {
      const relId = getRelId(relEl);
      if (relId) {
        const pageContentPath = pkg.resolveRelationshipTarget(pagesPath, relId);
        if (pageContentPath && pkg.hasPart(pageContentPath)) {
          const pageContentDoc = tryGetXml(pkg, pageContentPath, warnings);
          const contentRoot = pageContentDoc?.documentElement;
          if (contentRoot) {
            const contentPageSheet = getFirstChildElement(contentRoot, 'PageSheet');
            if (contentPageSheet) {
              page.sheet = mergeShapeSheets(page.sheet, parseShapeSheet(contentPageSheet));
            }
            const shapesEl = getFirstChildElement(contentRoot, 'Shapes');
            if (shapesEl) {
              for (const shapeEl of getChildElements(shapesEl, 'Shape')) {
                page.shapes.push(parseShape(pkg, pageContentPath, shapeEl, warnings));
              }
            }
            const connectsEl = getFirstChildElement(contentRoot, 'Connects');
            if (connectsEl) {
              page.connects = parseConnects(connectsEl);
            }
          }
        } else {
          warnings.push(
            `Page ID=${id} relationship "${relId}" in "${pagesPath}" did not resolve to a valid part.`,
          );
        }
      }
    } else if (sourceFormat !== 'vssx') {
      warnings.push(`Page ID=${id} in "${pagesPath}" has no <Rel> reference.`);
    }

    pages.push(page);
  }

  return pages;
}

// ---------------------------------------------------------------------------
// Public Reader Entrypoint
// ---------------------------------------------------------------------------

/**
 * Reads a Visio OPC XML archive (`.vsdx`, `.vssx`, `.vstx`, `.vsdm`, `.vssm`, `.vstm`)
 * into a canonical `VDocument`, preserving a defensive copy of the raw ZIP bytes in
 * `document.rawOpcArchive` for lossless round-tripping.
 */
export async function readVsdx(
  bytes: Uint8Array,
  options?: VsdxReadOptions,
): Promise<VsdxReadResult> {
  const warnings: string[] = [];
  const rawCopy = new Uint8Array(bytes);
  const pkg = await OpcPackage.fromBytes(rawCopy);

  const documentPartPath =
    findPartByRelType(pkg, '', REL_TYPE_DOCUMENT, DEFAULT_DOCUMENT_PATH) ??
    DEFAULT_DOCUMENT_PATH;

  const contentTypes = pkg.getContentTypes();
  const documentContentType = contentTypes.overrides[documentPartPath];
  const sourceFormat = detectSourceFormat(
    options?.fileName,
    options?.sourceFormat,
    documentContentType,
  );

  const defaultExt = sourceFormat === 'vssx' ? 'vssx' : sourceFormat === 'vstx' ? 'vstx' : 'vsdx';
  const fileName = options?.fileName ?? `Drawing1.${defaultExt}`;
  const defaultTitle = fileName.replace(/\.[^.]+$/, '') || 'Drawing1';

  const coreMeta = parseCoreProps(pkg, defaultTitle, warnings);

  const docXml = tryGetXml(pkg, documentPartPath, warnings);
  if (!docXml) {
    warnings.push(`Missing or unreadable main document part "${documentPartPath}".`);
  }

  const { colors, faceNames, styleSheets, documentSheet } = docXml
    ? parseDocumentPart(docXml)
    : {
        colors: { ...VISIO_STANDARD_COLORS },
        faceNames: { ...VISIO_DEFAULT_FACES },
        styleSheets: {},
        documentSheet: { cells: {}, sections: {} },
      };

  const { masters, masterOrder } = parseMasters(pkg, documentPartPath, warnings);
  const pages = parsePages(pkg, documentPartPath, sourceFormat, warnings);

  const document: VDocument = {
    metadata: {
      ...coreMeta,
      sourceFormat,
      fileName,
    },
    documentSheet,
    colors,
    faceNames,
    styleSheets,
    masters,
    masterOrder,
    pages,
    rawOpcArchive: rawCopy,
  };

  return { document, warnings };
}
