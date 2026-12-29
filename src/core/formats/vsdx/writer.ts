/**
 * Native Lossless OPC XML Writer for Microsoft Visio modern formats:
 * .vsdx, .vssx, .vstx, .vsdm, .vssm, .vstm
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * When `doc.rawOpcArchive` is present (and `preserveRawArchive !== false`),
 * all untouched archive parts (themes, vbaProject.bin, customXml, media,
 * windows.xml, docProps/app.xml, etc.) survive byte-for-byte intact.
 */

import type {
  VCell,
  VConnect,
  VDocument,
  VForeignData,
  VMaster,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
  VStyleSheet,
  VTextRun,
} from '@/types/visio';
import {
  CONTENT_TYPE_APP_PROPS,
  CONTENT_TYPE_CORE_PROPS,
  CONTENT_TYPE_MASTER,
  CONTENT_TYPE_MASTERS,
  CONTENT_TYPE_PAGE,
  CONTENT_TYPE_PAGES,
  CONTENT_TYPE_VSDM,
  CONTENT_TYPE_VSDX,
  CONTENT_TYPE_VSSM,
  CONTENT_TYPE_VSSX,
  CONTENT_TYPE_VSTM,
  CONTENT_TYPE_VSTX,
  OFFICE_REL_NS,
  OpcPackage,
  REL_TYPE_APP_PROPS,
  REL_TYPE_CORE_PROPS,
  REL_TYPE_DOCUMENT,
  REL_TYPE_IMAGE,
  REL_TYPE_MASTER,
  REL_TYPE_MASTERS,
  REL_TYPE_PAGE,
  REL_TYPE_PAGES,
  REL_TYPE_VBA,
  VISIO_MAIN_NS,
  getRelsPath,
  normalizePartPath,
  parseXml,
  resolveRelTarget,
  type OpcRelationship,
  type XmlDocument,
  type XmlElement,
} from './opcPackage';

export type VsdxOutputFormat = 'vsdx' | 'vssx' | 'vstx' | 'vsdm' | 'vssm' | 'vstm';

export interface VsdxWriteOptions {
  format?: VsdxOutputFormat;
  preserveRawArchive?: boolean;
}

const CORE_PROPS_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const APP_PROPS_NS =
  'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const CUSTOM_PROPS_NS =
  'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const VT_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const DC_NS = 'http://purl.org/dc/elements/1.1/';
const DCTERMS_NS = 'http://purl.org/dc/terms/';
const XSI_NS = 'http://www.w3.org/2001/XMLSchema-instance';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const REL_TYPE_CUSTOM_PROPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties';
const CONTENT_TYPE_CUSTOM_PROPS =
  'application/vnd.openxmlformats-officedocument.custom-properties+xml';
const CUSTOM_PROP_FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';

const DEFAULT_DOCUMENT_PATH = 'visio/document.xml';
const DEFAULT_CORE_PROPS_PATH = 'docProps/core.xml';
const DEFAULT_APP_PROPS_PATH = 'docProps/app.xml';
const DEFAULT_CUSTOM_PROPS_PATH = 'docProps/custom.xml';
const DEFAULT_MASTERS_PATH = 'visio/masters/masters.xml';
const DEFAULT_PAGES_PATH = 'visio/pages/pages.xml';

const BASE64_CHARS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

const EXT_BY_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpeg',
  'image/jpg': 'jpg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/svg+xml': 'svg',
  'image/emf': 'emf',
  'image/wmf': 'wmf',
  'image/webp': 'webp',
  'image/tiff': 'tiff',
};

const VALID_OUTPUT_FORMATS = new Set<VsdxOutputFormat>([
  'vsdx',
  'vssx',
  'vstx',
  'vsdm',
  'vssm',
  'vstm',
]);

// ---------------------------------------------------------------------------
// Pure Helpers
// ---------------------------------------------------------------------------

function base64ToUint8(base64: string): Uint8Array {
  const clean = base64.replace(/[^A-Za-z0-9+/=]/g, '');
  const len = clean.length;
  const padding = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const outLen = Math.max(0, Math.floor((len * 3) / 4) - padding);
  const out = new Uint8Array(outLen);

  let outIdx = 0;
  for (let i = 0; i < len; i += 4) {
    const c0 = BASE64_CHARS.indexOf(clean[i]);
    const c1 = BASE64_CHARS.indexOf(clean[i + 1]);
    const c2 = clean[i + 2] === '=' ? 0 : BASE64_CHARS.indexOf(clean[i + 2]);
    const c3 = clean[i + 3] === '=' ? 0 : BASE64_CHARS.indexOf(clean[i + 3]);

    if (outIdx < outLen) {
      out[outIdx++] = (c0 << 2) | (c1 >> 4);
    }
    if (outIdx < outLen) {
      out[outIdx++] = ((c1 & 0x0f) << 4) | (c2 >> 2);
    }
    if (outIdx < outLen) {
      out[outIdx++] = ((c2 & 0x03) << 6) | c3;
    }
  }

  return out;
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

function getDirectory(partPath: string): string {
  const normalized = normalizePartPath(partPath);
  const lastSlash = normalized.lastIndexOf('/');
  return lastSlash === -1 ? '' : normalized.slice(0, lastSlash);
}

function getRelativePath(fromPartPath: string, toPartPath: string): string {
  const fromDir = getDirectory(fromPartPath);
  const fromParts = fromDir ? fromDir.split('/') : [];
  const toParts = normalizePartPath(toPartPath).split('/');

  let common = 0;
  while (
    common < fromParts.length &&
    common < toParts.length &&
    fromParts[common] === toParts[common]
  ) {
    common++;
  }

  const up = fromParts.slice(common).map(() => '..');
  const down = toParts.slice(common);
  return [...up, ...down].join('/');
}

function resolveOutputFormat(doc: VDocument, explicit?: VsdxOutputFormat): VsdxOutputFormat {
  if (explicit) {
    return explicit;
  }
  const fileExt = getFileExtension(doc.metadata.fileName);
  if (VALID_OUTPUT_FORMATS.has(fileExt as VsdxOutputFormat)) {
    return fileExt as VsdxOutputFormat;
  }
  switch (doc.metadata.sourceFormat) {
    case 'vssx':
    case 'vss':
      return 'vssx';
    case 'vstx':
    case 'vst':
      return 'vstx';
    default:
      return 'vsdx';
  }
}

function hasVbaProject(pkg: OpcPackage, documentPartPath: string): boolean {
  if (pkg.hasPart('visio/vbaProject.bin')) {
    return true;
  }
  for (const rel of pkg.getRelationships(documentPartPath)) {
    if (rel.type === REL_TYPE_VBA) {
      const target = pkg.resolveRelationshipTarget(documentPartPath, rel.id);
      if (target && pkg.hasPart(target)) {
        return true;
      }
    }
  }
  return false;
}

function getDocumentContentType(format: VsdxOutputFormat, preserveMacroType: boolean): string {
  if (format === 'vsdm' || (preserveMacroType && format === 'vsdx')) {
    return CONTENT_TYPE_VSDM;
  }
  if (format === 'vssm' || (preserveMacroType && format === 'vssx')) {
    return CONTENT_TYPE_VSSM;
  }
  if (format === 'vstm' || (preserveMacroType && format === 'vstx')) {
    return CONTENT_TYPE_VSTM;
  }
  if (format === 'vssx') {
    return CONTENT_TYPE_VSSX;
  }
  if (format === 'vstx') {
    return CONTENT_TYPE_VSTX;
  }
  return CONTENT_TYPE_VSDX;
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

function getRelId(el: XmlElement): string | undefined {
  const nsVal = el.getAttributeNS(OFFICE_REL_NS, 'id');
  if (nsVal) {
    return nsVal;
  }
  if (el.hasAttribute('r:id')) {
    return el.getAttribute('r:id') ?? undefined;
  }
  return el.hasAttribute('id') ? (el.getAttribute('id') ?? undefined) : undefined;
}

function findPartByRelType(
  pkg: OpcPackage,
  sourcePartPath: string,
  relType: string,
  fallbackPath: string,
): string {
  const rel = pkg.getRelationships(sourcePartPath).find((r) => r.type === relType);
  if (rel) {
    const resolved = pkg.resolveRelationshipTarget(sourcePartPath, rel.id);
    if (resolved) {
      return resolved;
    }
  }
  return fallbackPath;
}

function ensureRelationship(
  pkg: OpcPackage,
  sourcePartPath: string,
  relType: string,
  targetPartPath: string,
): OpcRelationship {
  const rels = pkg.getRelationships(sourcePartPath);
  const existing = rels.find(
    (r) =>
      r.type === relType &&
      resolveRelTarget(sourcePartPath, r.target) === normalizePartPath(targetPartPath),
  );
  if (existing) {
    return existing;
  }
  const relTarget = getRelativePath(sourcePartPath, targetPartPath);
  return pkg.addRelationship(sourcePartPath, relType, relTarget);
}

function allocateRelId(usedIds: Set<string>): string {
  let n = 1;
  while (usedIds.has(`rId${n}`)) {
    n++;
  }
  const id = `rId${n}`;
  usedIds.add(id);
  return id;
}

function allocatePartPath(dir: string, prefix: string, usedPaths: Set<string>): string {
  let n = 1;
  while (true) {
    const candidate = normalizePartPath(`${dir}/${prefix}${n}.xml`);
    if (!usedPaths.has(candidate)) {
      usedPaths.add(candidate);
      return candidate;
    }
    n++;
  }
}

function createVisioXmlDoc(rootName: string): XmlDocument {
  return parseXml(
    `<?xml version="1.0" encoding="utf-8" standalone="yes"?>\n` +
      `<${rootName} xmlns="${VISIO_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}"/>`,
  );
}

function sortNumericKeys<T>(record: Record<number, T>): Array<[number, T]> {
  return Object.entries(record)
    .map(([k, v]) => [Number(k), v] as [number, T])
    .filter(([k]) => Number.isFinite(k))
    .sort((a, b) => a[0] - b[0]);
}

function createRelElement(xmlDoc: XmlDocument, relId: string): XmlElement {
  const relEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Rel');
  relEl.setAttributeNS(OFFICE_REL_NS, 'r:id', relId);
  return relEl;
}

// ---------------------------------------------------------------------------
// Core Metadata Writer (docProps/core.xml)
// ---------------------------------------------------------------------------

function writeCoreProps(pkg: OpcPackage, doc: VDocument, corePropsPath: string): void {
  let coreDoc: XmlDocument;
  const existing = pkg.hasPart(corePropsPath) ? pkg.getXml(corePropsPath) : undefined;
  if (existing?.documentElement) {
    coreDoc = existing;
  } else {
    coreDoc = parseXml(
      `<?xml version="1.0" encoding="utf-8" standalone="yes"?>\n` +
        `<cp:coreProperties xmlns:cp="${CORE_PROPS_NS}" xmlns:dc="${DC_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="${XSI_NS}"/>`,
    );
  }

  const root = coreDoc.documentElement;
  if (!root) {
    return;
  }

  const upsert = (
    ns: string,
    qualifiedName: string,
    localName: string,
    text: string,
    xsiType?: string,
  ): void => {
    let el = getFirstChildElement(root, localName);
    if (!el) {
      el = coreDoc.createElementNS(ns, qualifiedName);
      if (xsiType) {
        el.setAttributeNS(XSI_NS, 'xsi:type', xsiType);
      }
      root.appendChild(el);
    }
    while (el.firstChild) {
      el.removeChild(el.firstChild);
    }
    el.appendChild(coreDoc.createTextNode(text));
  };

  upsert(DC_NS, 'dc:title', 'title', doc.metadata.title);
  upsert(DC_NS, 'dc:creator', 'creator', doc.metadata.creator);

  if (doc.metadata.subject !== undefined) {
    upsert(DC_NS, 'dc:subject', 'subject', doc.metadata.subject);
  }
  if (doc.metadata.keywords !== undefined) {
    upsert(CORE_PROPS_NS, 'cp:keywords', 'keywords', doc.metadata.keywords);
  }
  if (doc.metadata.description !== undefined) {
    upsert(DC_NS, 'dc:description', 'description', doc.metadata.description);
  }
  if (doc.metadata.category !== undefined) {
    upsert(CORE_PROPS_NS, 'cp:category', 'category', doc.metadata.category);
  }
  if (doc.metadata.lastModifiedBy !== undefined) {
    upsert(CORE_PROPS_NS, 'cp:lastModifiedBy', 'lastModifiedBy', doc.metadata.lastModifiedBy);
  }
  if (doc.metadata.lastPrintedAt !== undefined) {
    upsert(CORE_PROPS_NS, 'cp:lastPrinted', 'lastPrinted', doc.metadata.lastPrintedAt);
  }
  if (doc.metadata.language !== undefined) {
    upsert(DC_NS, 'dc:language', 'language', doc.metadata.language);
  }

  upsert(DCTERMS_NS, 'dcterms:created', 'created', doc.metadata.createdAt, 'dcterms:W3CDTF');
  upsert(DCTERMS_NS, 'dcterms:modified', 'modified', doc.metadata.modifiedAt, 'dcterms:W3CDTF');

  pkg.setXml(corePropsPath, coreDoc, CONTENT_TYPE_CORE_PROPS);
  ensureRelationship(pkg, '', REL_TYPE_CORE_PROPS, corePropsPath);
}

function writeAppProps(pkg: OpcPackage, doc: VDocument, appPropsPath: string): void {
  const hasAnyField =
    doc.metadata.template !== undefined ||
    doc.metadata.manager !== undefined ||
    doc.metadata.company !== undefined ||
    doc.metadata.hyperlinkBase !== undefined;
  const existing = pkg.hasPart(appPropsPath) ? pkg.getXml(appPropsPath) : undefined;
  if (!existing?.documentElement && !hasAnyField) {
    return;
  }

  const appDoc =
    existing?.documentElement
      ? existing
      : parseXml(
          `<?xml version="1.0" encoding="utf-8" standalone="yes"?>\n` +
            `<Properties xmlns="${APP_PROPS_NS}" xmlns:vt="${VT_NS}"/>`,
        );

  const root = appDoc.documentElement;
  if (!root) {
    return;
  }

  const upsertApp = (localName: string, text: string): void => {
    let el = getFirstChildElement(root, localName);
    if (!el) {
      el = appDoc.createElementNS(APP_PROPS_NS, localName);
      root.appendChild(el);
    }
    while (el.firstChild) {
      el.removeChild(el.firstChild);
    }
    el.appendChild(appDoc.createTextNode(text));
  };

  if (doc.metadata.template !== undefined) {
    upsertApp('Template', doc.metadata.template);
  }
  if (doc.metadata.manager !== undefined) {
    upsertApp('Manager', doc.metadata.manager);
  }
  if (doc.metadata.company !== undefined) {
    upsertApp('Company', doc.metadata.company);
  }
  if (doc.metadata.hyperlinkBase !== undefined) {
    upsertApp('HyperlinkBase', doc.metadata.hyperlinkBase);
  }

  pkg.setXml(appPropsPath, appDoc, CONTENT_TYPE_APP_PROPS);
  ensureRelationship(pkg, '', REL_TYPE_APP_PROPS, appPropsPath);
}

function writeCustomProps(pkg: OpcPackage, doc: VDocument, customPropsPath: string): void {
  const customProps = doc.metadata.customProperties;
  if (!customProps) {
    return;
  }

  const existing = pkg.hasPart(customPropsPath) ? pkg.getXml(customPropsPath) : undefined;
  const customDoc =
    existing?.documentElement
      ? existing
      : parseXml(
          `<?xml version="1.0" encoding="utf-8" standalone="yes"?>\n` +
            `<Properties xmlns="${CUSTOM_PROPS_NS}" xmlns:vt="${VT_NS}"/>`,
        );

  const root = customDoc.documentElement;
  if (!root) {
    return;
  }

  const existingByName = new Map<string, XmlElement>();
  let maxPid = 1;
  for (const el of getChildElements(root, 'property')) {
    const name = el.getAttribute('name');
    if (name) {
      existingByName.set(name, el);
    }
    const pidRaw = el.getAttribute('pid');
    const pid = pidRaw ? Number.parseInt(pidRaw, 10) : Number.NaN;
    if (Number.isFinite(pid) && pid > maxPid) {
      maxPid = pid;
    }
  }

  for (const [name, value] of Object.entries(customProps)) {
    let propEl = existingByName.get(name);
    if (!propEl) {
      maxPid += 1;
      propEl = customDoc.createElementNS(CUSTOM_PROPS_NS, 'property');
      propEl.setAttribute('fmtid', CUSTOM_PROP_FMTID);
      propEl.setAttribute('pid', String(maxPid));
      propEl.setAttribute('name', name);
      const valEl = customDoc.createElementNS(VT_NS, 'vt:lpwstr');
      valEl.appendChild(customDoc.createTextNode(value));
      propEl.appendChild(valEl);
      root.appendChild(propEl);
      existingByName.set(name, propEl);
    } else {
      let valEl = getChildElements(propEl)[0];
      if (!valEl) {
        valEl = customDoc.createElementNS(VT_NS, 'vt:lpwstr');
        propEl.appendChild(valEl);
      }
      while (valEl.firstChild) {
        valEl.removeChild(valEl.firstChild);
      }
      valEl.appendChild(customDoc.createTextNode(value));
    }
  }

  pkg.setXml(customPropsPath, customDoc, CONTENT_TYPE_CUSTOM_PROPS);
  ensureRelationship(pkg, '', REL_TYPE_CUSTOM_PROPS, customPropsPath);
}

// ---------------------------------------------------------------------------
// ShapeSheet / Cell / Section / Row Serializers
// ---------------------------------------------------------------------------

interface VsdxWriteContext {
  hasRawArchive: boolean;
}

const VALID_VISIO_XML_UNITS = new Set<string>([
  'IN',
  'IN_F',
  'PT',
  'DEG',
  'DA',
  'DL',
  'DT',
  'MM',
  'CM',
  'M',
  'FT',
  'F_I',
  'YD',
  'MI',
  'KM',
  'STR',
  'BOOL',
  'DATE',
  'GUID',
  'NURBS',
  '%',
  'CY',
  'P',
  'C',
  'Q',
  'MIN',
  'SEC',
  'ED',
  'EH',
  'EM',
  'ES',
  'EW',
]);

const COLOR_CELL_NAMES = new Set<string>([
  'LineColor',
  'FillForegnd',
  'FillBkgnd',
  'ShdwForegnd',
  'Color',
  'TextBkgnd',
]);

function formatTrimmedNumber(num: number): string {
  const normalized = Object.is(num, -0) ? 0 : num;
  if (Number.isInteger(normalized)) {
    return String(normalized);
  }
  return String(Number(normalized.toPrecision(12)));
}

function hexToVisioRgbFormula(hex: string): string | undefined {
  const trimmed = hex.trim();
  const m6 = /^#([0-9a-fA-F]{6})$/.exec(trimmed);
  if (m6) {
    const v = m6[1];
    return `RGB(${parseInt(v.slice(0, 2), 16)},${parseInt(v.slice(2, 4), 16)},${parseInt(v.slice(4, 6), 16)})`;
  }
  const m3 = /^#([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(trimmed);
  if (m3) {
    return `RGB(${parseInt(m3[1] + m3[1], 16)},${parseInt(m3[2] + m3[2], 16)},${parseInt(m3[3] + m3[3], 16)})`;
  }
  return undefined;
}

function appendCell(
  xmlDoc: XmlDocument,
  parent: XmlElement,
  cell: VCell,
  ctx: VsdxWriteContext,
): void {
  let value = cell.value;
  let unit = cell.unit;
  let formula = cell.formula;

  // Normalize color cells whose formula is a raw hex string into Visio RGB(r,g,b)
  if (formula !== undefined && COLOR_CELL_NAMES.has(cell.name)) {
    const rgbFormula = hexToVisioRgbFormula(formula);
    if (rgbFormula) {
      formula = rgbFormula;
    }
  }

  // Normalize LineWeight: full precision V, uppercase PT formula, replace unbacked THEMEVAL
  if (cell.name === 'LineWeight') {
    const numVal =
      typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)
        ? cell.numericValue
        : undefined;
    if (numVal !== undefined) {
      value = Object.is(numVal, -0) ? '0' : String(numVal);
    }
    if (formula !== undefined) {
      const ptMatch = /^\s*([+-]?(?:\d+\.?\d*|\.\d+))\s*pt\.?\s*$/i.exec(formula);
      if (ptMatch) {
        formula = `${formatTrimmedNumber(Number(ptMatch[1]))}PT`;
        unit = 'PT';
      } else if (!ctx.hasRawArchive && /THEMEVAL\s*\(\s*"LineWeight"/i.test(formula)) {
        const inches = numVal ?? Number(cell.value);
        if (Number.isFinite(inches)) {
          const pt = Math.round(inches * 72 * 10000) / 10000;
          formula = `${formatTrimmedNumber(pt)}PT`;
          unit = 'PT';
        }
      }
    }
  }

  // Normalize LinePattern: clean integer V and integer plain-number F, no U="NUM"
  if (cell.name === 'LinePattern') {
    const numVal =
      typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)
        ? cell.numericValue
        : cell.value.trim() !== '' && Number.isFinite(Number(cell.value))
          ? Number(cell.value)
          : undefined;
    if (numVal !== undefined) {
      value = String(Math.round(numVal));
    }
    if (formula !== undefined && /^\s*[+-]?(?:\d+\.?\d*|\.\d+)\s*$/.test(formula)) {
      formula = String(Math.round(Number(formula)));
    }
    unit = undefined;
  }

  const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Cell');
  el.setAttribute('N', cell.name);
  el.setAttribute('V', value);
  if (unit !== undefined && unit !== '') {
    const upperUnit = unit.toUpperCase();
    if (VALID_VISIO_XML_UNITS.has(upperUnit)) {
      el.setAttribute('U', upperUnit);
    }
  }
  if (formula !== undefined) {
    el.setAttribute('F', formula);
  }
  if (cell.err !== undefined && cell.err !== '') {
    el.setAttribute('E', cell.err);
  }
  parent.appendChild(el);
}

function appendRow(
  xmlDoc: XmlDocument,
  parent: XmlElement,
  row: VRow,
  ctx: VsdxWriteContext,
): void {
  const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Row');
  if (row.type !== undefined) {
    el.setAttribute('T', row.type);
  }
  if (row.name !== undefined) {
    el.setAttribute('N', row.name);
  }
  if (row.index !== undefined) {
    el.setAttribute('IX', String(row.index));
  }
  if (row.del) {
    el.setAttribute('Del', '1');
  }
  for (const cell of Object.values(row.cells)) {
    appendCell(xmlDoc, el, cell, ctx);
  }
  parent.appendChild(el);
}

function appendSection(
  xmlDoc: XmlDocument,
  parent: XmlElement,
  section: VSection,
  ctx: VsdxWriteContext,
): void {
  const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Section');
  el.setAttribute('N', section.name);
  if (section.index !== undefined) {
    el.setAttribute('IX', String(section.index));
  }
  for (const cell of Object.values(section.cells)) {
    appendCell(xmlDoc, el, cell, ctx);
  }
  for (const row of section.rows) {
    appendRow(xmlDoc, el, row, ctx);
  }
  parent.appendChild(el);
}

function appendShapeSheetContents(
  xmlDoc: XmlDocument,
  parent: XmlElement,
  sheet: VShapeSheet,
  ctx: VsdxWriteContext,
): void {
  for (const cell of Object.values(sheet.cells)) {
    appendCell(xmlDoc, parent, cell, ctx);
  }
  for (const section of Object.values(sheet.sections)) {
    appendSection(xmlDoc, parent, section, ctx);
  }
}

// ---------------------------------------------------------------------------
// Text Runs, ForeignData, Shape, Connects Serializers
// ---------------------------------------------------------------------------

function appendTextRuns(xmlDoc: XmlDocument, shapeEl: XmlElement, runs: VTextRun[]): void {
  const textEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Text');
  textEl.setAttributeNS(XML_NS, 'xml:space', 'preserve');

  let lastCp: number | undefined;
  let lastPp: number | undefined;
  let lastTp: number | undefined;

  for (const run of runs) {
    if (run.cp !== undefined && run.cp !== lastCp) {
      const cpEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'cp');
      cpEl.setAttribute('IX', String(run.cp));
      textEl.appendChild(cpEl);
      lastCp = run.cp;
    }
    if (run.pp !== undefined && run.pp !== lastPp) {
      const ppEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'pp');
      ppEl.setAttribute('IX', String(run.pp));
      textEl.appendChild(ppEl);
      lastPp = run.pp;
    }
    if (run.tp !== undefined && run.tp !== lastTp) {
      const tpEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'tp');
      tpEl.setAttribute('IX', String(run.tp));
      textEl.appendChild(tpEl);
      lastTp = run.tp;
    }

    if (run.fld !== undefined) {
      const fldEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'fld');
      fldEl.setAttribute('IX', String(run.fld));
      if (run.text.length > 0) {
        fldEl.appendChild(xmlDoc.createTextNode(run.text));
      }
      textEl.appendChild(fldEl);
    } else if (run.text.length > 0) {
      textEl.appendChild(xmlDoc.createTextNode(run.text));
    }
  }

  shapeEl.appendChild(textEl);
}

function appendForeignData(
  pkg: OpcPackage,
  sourcePartPath: string,
  xmlDoc: XmlDocument,
  shapeEl: XmlElement,
  foreignData: VForeignData,
): void {
  const fdEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'ForeignData');
  fdEl.setAttribute('ForeignType', foreignData.foreignType);
  if (foreignData.compressionType !== undefined && foreignData.compressionType !== '') {
    fdEl.setAttribute('CompressionType', foreignData.compressionType);
  }

  if (foreignData.mediaRelId) {
    fdEl.appendChild(createRelElement(xmlDoc, foreignData.mediaRelId));
  } else if (foreignData.dataUrl) {
    const match = /^data:([^;,]+);base64,(.+)$/s.exec(foreignData.dataUrl);
    if (match) {
      const mime = match[1].toLowerCase();
      const bytes = base64ToUint8(match[2]);
      const ext = EXT_BY_MIME[mime] ?? 'bin';
      const usedParts = new Set(pkg.listParts());
      let idx = 1;
      let mediaPath = `visio/media/image${idx}.${ext}`;
      while (usedParts.has(mediaPath)) {
        idx++;
        mediaPath = `visio/media/image${idx}.${ext}`;
      }
      pkg.setBinary(mediaPath, bytes);
      pkg.setDefaultContentType(ext, mime);
      const rel = pkg.addRelationship(
        sourcePartPath,
        REL_TYPE_IMAGE,
        getRelativePath(sourcePartPath, mediaPath),
      );
      fdEl.appendChild(createRelElement(xmlDoc, rel.id));
    }
  }

  shapeEl.appendChild(fdEl);
}

function appendShape(
  pkg: OpcPackage,
  sourcePartPath: string,
  xmlDoc: XmlDocument,
  parent: XmlElement,
  shape: VShape,
  ctx: VsdxWriteContext,
): void {
  const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Shape');
  el.setAttribute('ID', String(shape.id));
  if (shape.name !== '') {
    el.setAttribute('Name', shape.name);
  }
  if (shape.nameU !== '') {
    el.setAttribute('NameU', shape.nameU);
  }
  el.setAttribute('Type', shape.type);

  if (shape.masterId !== undefined) {
    el.setAttribute('Master', String(shape.masterId));
  }
  if (shape.masterShapeId !== undefined) {
    el.setAttribute('MasterShape', String(shape.masterShapeId));
  }
  if (shape.lineStyle !== undefined) {
    el.setAttribute('LineStyle', String(shape.lineStyle));
  }
  if (shape.fillStyle !== undefined) {
    el.setAttribute('FillStyle', String(shape.fillStyle));
  }
  if (shape.textStyle !== undefined) {
    el.setAttribute('TextStyle', String(shape.textStyle));
  }

  appendShapeSheetContents(xmlDoc, el, shape.sheet, ctx);

  if (shape.text && shape.text.length > 0) {
    appendTextRuns(xmlDoc, el, shape.text);
  }

  if (shape.foreignData) {
    appendForeignData(pkg, sourcePartPath, xmlDoc, el, shape.foreignData);
  }

  if (shape.shapes.length > 0) {
    const subShapesEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Shapes');
    for (const childShape of shape.shapes) {
      appendShape(pkg, sourcePartPath, xmlDoc, subShapesEl, childShape, ctx);
    }
    el.appendChild(subShapesEl);
  }

  parent.appendChild(el);
}

function appendConnects(
  xmlDoc: XmlDocument,
  parent: XmlElement,
  connects: VConnect[],
): void {
  if (connects.length === 0) {
    return;
  }
  const connectsEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Connects');
  for (const conn of connects) {
    const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Connect');
    el.setAttribute('FromSheet', String(conn.fromSheet));
    el.setAttribute('FromCell', conn.fromCell);
    el.setAttribute('FromPart', String(conn.fromPart));
    el.setAttribute('ToSheet', String(conn.toSheet));
    el.setAttribute('ToCell', conn.toCell);
    el.setAttribute('ToPart', String(conn.toPart));
    connectsEl.appendChild(el);
  }
  parent.appendChild(connectsEl);
}

// ---------------------------------------------------------------------------
// Document, Masters, and Pages Writers
// ---------------------------------------------------------------------------

function buildColorsElement(xmlDoc: XmlDocument, colors: Record<number, string>): XmlElement {
  const colorsEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'Colors');
  for (const [ix, rgb] of sortNumericKeys(colors)) {
    const entry = xmlDoc.createElementNS(VISIO_MAIN_NS, 'ColorEntry');
    entry.setAttribute('IX', String(ix));
    entry.setAttribute('RGB', rgb);
    colorsEl.appendChild(entry);
  }
  return colorsEl;
}

function buildFaceNamesElement(
  xmlDoc: XmlDocument,
  faceNames: Record<number, string>,
): XmlElement {
  const faceNamesEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'FaceNames');
  for (const [id, name] of sortNumericKeys(faceNames)) {
    const entry = xmlDoc.createElementNS(VISIO_MAIN_NS, 'FaceName');
    entry.setAttribute('ID', String(id));
    entry.setAttribute('Name', name);
    entry.setAttribute('NameU', name);
    faceNamesEl.appendChild(entry);
  }
  return faceNamesEl;
}

function buildStyleSheetsElement(
  xmlDoc: XmlDocument,
  styleSheets: Record<number, VStyleSheet>,
  ctx: VsdxWriteContext,
): XmlElement {
  const styleSheetsEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'StyleSheets');
  for (const [, style] of sortNumericKeys(styleSheets)) {
    const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'StyleSheet');
    el.setAttribute('ID', String(style.id));
    el.setAttribute('Name', style.name);
    el.setAttribute('NameU', style.nameU);
    if (style.lineStyle !== undefined) {
      el.setAttribute('LineStyle', String(style.lineStyle));
    }
    if (style.fillStyle !== undefined) {
      el.setAttribute('FillStyle', String(style.fillStyle));
    }
    if (style.textStyle !== undefined) {
      el.setAttribute('TextStyle', String(style.textStyle));
    }
    appendShapeSheetContents(xmlDoc, el, style.sheet, ctx);
    styleSheetsEl.appendChild(el);
  }
  return styleSheetsEl;
}

function buildDocumentSheetElement(
  xmlDoc: XmlDocument,
  sheet: VShapeSheet,
  ctx: VsdxWriteContext,
): XmlElement {
  const el = xmlDoc.createElementNS(VISIO_MAIN_NS, 'DocumentSheet');
  el.setAttribute('NameU', 'TheDoc');
  appendShapeSheetContents(xmlDoc, el, sheet, ctx);
  return el;
}

function replaceOrAppend(root: XmlElement, localName: string, newEl: XmlElement): void {
  const existing = getFirstChildElement(root, localName);
  if (existing) {
    root.replaceChild(newEl, existing);
  } else {
    root.appendChild(newEl);
  }
}

function readSheetNumericCell(
  cells: Record<string, VCell>,
  name: string,
): number | undefined {
  const cell = cells[name];
  if (!cell) {
    return undefined;
  }
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (!trimmed) {
    return undefined;
  }
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function matchesDims(w: number, h: number, targetW: number, targetH: number, tol = 0.15): boolean {
  return Math.abs(w - targetW) <= tol && Math.abs(h - targetH) <= tol;
}

function inferPaperKind(pageWidth: number, pageHeight: number): number {
  if (matchesDims(pageWidth, pageHeight, 17, 11)) return 4;
  if (matchesDims(pageWidth, pageHeight, 11, 17)) return 3;
  if (matchesDims(pageWidth, pageHeight, 8.5, 11) || matchesDims(pageWidth, pageHeight, 11, 8.5)) {
    return 1;
  }
  if (matchesDims(pageWidth, pageHeight, 8.5, 14) || matchesDims(pageWidth, pageHeight, 14, 8.5)) {
    return 5;
  }
  if (
    matchesDims(pageWidth, pageHeight, 11.69, 16.54) ||
    matchesDims(pageWidth, pageHeight, 16.54, 11.69)
  ) {
    return 8;
  }
  if (
    matchesDims(pageWidth, pageHeight, 8.27, 11.69) ||
    matchesDims(pageWidth, pageHeight, 11.69, 8.27)
  ) {
    return 9;
  }
  return 0;
}

function normalizePageSheetForWrite(sheet: VShapeSheet): VShapeSheet {
  const cells: Record<string, VCell> = { ...sheet.cells };

  const ensureInF = (name: string, fallback: number): number => {
    const existing = cells[name];
    const parsed = readSheetNumericCell(cells, name);
    const num = parsed !== undefined ? parsed : fallback;
    if (existing) {
      cells[name] = { ...existing, unit: 'IN_F' };
    } else {
      cells[name] = {
        name,
        value: String(num),
        numericValue: num,
        unit: 'IN_F',
      };
    }
    return num;
  };

  const pageWidth = ensureInF('PageWidth', 8.5);
  const pageHeight = ensureInF('PageHeight', 11);
  ensureInF('PageScale', 1);
  ensureInF('DrawingScale', 1);

  const existingOrientation = readSheetNumericCell(cells, 'PrintPageOrientation');
  if (existingOrientation !== 1 && existingOrientation !== 2) {
    const inferred = pageWidth > pageHeight ? 2 : 1;
    cells.PrintPageOrientation = {
      name: 'PrintPageOrientation',
      value: String(inferred),
      numericValue: inferred,
      unit: 'NUM',
    };
  }

  const existingPaperKind = readSheetNumericCell(cells, 'PaperKind');
  let paperKind: number;
  if (existingPaperKind !== undefined) {
    const rounded = Math.round(existingPaperKind);
    if (rounded === 3 && pageWidth > pageHeight) {
      paperKind = 4;
      cells.PaperKind = {
        ...cells.PaperKind,
        name: 'PaperKind',
        value: '4',
        numericValue: 4,
        unit: cells.PaperKind?.unit || 'NUM',
      };
      cells.PrintPageOrientation = {
        name: 'PrintPageOrientation',
        value: '2',
        numericValue: 2,
        unit: 'NUM',
      };
    } else {
      paperKind = rounded;
    }
  } else {
    paperKind = inferPaperKind(pageWidth, pageHeight);
    cells.PaperKind = {
      name: 'PaperKind',
      value: String(paperKind),
      numericValue: paperKind,
      unit: 'NUM',
    };
  }

  const existingSizeType = readSheetNumericCell(cells, 'DrawingSizeType');
  if (existingSizeType === undefined) {
    const sizeType = paperKind > 0 ? 2 : 4;
    cells.DrawingSizeType = {
      name: 'DrawingSizeType',
      value: String(sizeType),
      numericValue: sizeType,
      unit: 'NUM',
    };
  }

  const existingResizeType = readSheetNumericCell(cells, 'DrawingResizeType');
  if (existingResizeType === undefined) {
    cells.DrawingResizeType = {
      name: 'DrawingResizeType',
      value: '2',
      numericValue: 2,
      unit: 'NUM',
    };
  }

  for (const marginName of [
    'PageLeftMargin',
    'PageRightMargin',
    'PageTopMargin',
    'PageBottomMargin',
  ] as const) {
    if (readSheetNumericCell(cells, marginName) === undefined) {
      cells[marginName] = {
        name: marginName,
        value: '0.25',
        numericValue: 0.25,
        unit: 'IN',
      };
    }
  }

  return {
    cells,
    sections: sheet.sections,
  };
}

function appendInlinePageSheet(
  xmlDoc: XmlDocument,
  parent: XmlElement,
  sheet: VShapeSheet,
  ctx: VsdxWriteContext,
): void {
  const pageSheetEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'PageSheet');
  pageSheetEl.setAttribute('LineStyle', '0');
  pageSheetEl.setAttribute('FillStyle', '0');
  pageSheetEl.setAttribute('TextStyle', '0');
  appendShapeSheetContents(xmlDoc, pageSheetEl, sheet, ctx);
  parent.appendChild(pageSheetEl);
}

function writeDocumentPart(
  pkg: OpcPackage,
  doc: VDocument,
  documentPartPath: string,
  documentContentType: string,
  ctx: VsdxWriteContext,
): void {
  let xmlDoc: XmlDocument;
  if (pkg.hasPart(documentPartPath)) {
    try {
      xmlDoc = pkg.getXml(documentPartPath) ?? createVisioXmlDoc('VisioDocument');
    } catch {
      xmlDoc = createVisioXmlDoc('VisioDocument');
    }
  } else {
    xmlDoc = createVisioXmlDoc('VisioDocument');
  }

  const root = xmlDoc.documentElement;
  if (!root) {
    throw new Error('Failed to create VisioDocument root element');
  }
  if (!root.hasAttribute('xmlns:r')) {
    root.setAttribute('xmlns:r', OFFICE_REL_NS);
  }

  replaceOrAppend(root, 'Colors', buildColorsElement(xmlDoc, doc.colors));
  if (!getFirstChildElement(root, 'DocumentSettings')) {
    const docSettingsEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'DocumentSettings');
    docSettingsEl.setAttribute('TopPage', String(doc.pages[0]?.id ?? 0));
    docSettingsEl.setAttribute('DefaultTextStyle', '3');
    docSettingsEl.setAttribute('DefaultLineStyle', '3');
    docSettingsEl.setAttribute('DefaultFillStyle', '3');
    docSettingsEl.setAttribute('DefaultGuideStyle', doc.styleSheets[10] ? '10' : '0');
    const dynGridEl = xmlDoc.createElementNS(VISIO_MAIN_NS, 'DynamicGridEnabled');
    dynGridEl.appendChild(xmlDoc.createTextNode('1'));
    docSettingsEl.appendChild(dynGridEl);

    const colorsEl = getFirstChildElement(root, 'Colors');
    if (colorsEl) {
      root.insertBefore(docSettingsEl, colorsEl);
    } else {
      root.appendChild(docSettingsEl);
    }
  }
  replaceOrAppend(root, 'FaceNames', buildFaceNamesElement(xmlDoc, doc.faceNames));
  replaceOrAppend(root, 'StyleSheets', buildStyleSheetsElement(xmlDoc, doc.styleSheets, ctx));
  replaceOrAppend(root, 'DocumentSheet', buildDocumentSheetElement(xmlDoc, doc.documentSheet, ctx));

  pkg.setXml(documentPartPath, xmlDoc, documentContentType);
  ensureRelationship(pkg, '', REL_TYPE_DOCUMENT, documentPartPath);
}

function collectExistingIndexedRels(
  pkg: OpcPackage,
  indexPartPath: string,
  itemElementName: string,
  relType: string,
): {
  byId: Map<number, { rel: OpcRelationship; targetPath: string }>;
  allOtherRels: OpcRelationship[];
  usedRelIds: Set<string>;
  usedPartPaths: Set<string>;
} {
  const existingRels = pkg.getRelationships(indexPartPath);
  const relById = new Map<string, OpcRelationship>();
  const usedRelIds = new Set<string>();
  const usedPartPaths = new Set<string>();

  for (const rel of existingRels) {
    relById.set(rel.id, rel);
    usedRelIds.add(rel.id);
    if (rel.type === relType) {
      usedPartPaths.add(resolveRelTarget(indexPartPath, rel.target));
    }
  }

  const byId = new Map<number, { rel: OpcRelationship; targetPath: string }>();
  if (pkg.hasPart(indexPartPath)) {
    try {
      const indexDoc = pkg.getXml(indexPartPath);
      const root = indexDoc?.documentElement;
      if (root) {
        for (const itemEl of getChildElements(root, itemElementName)) {
          const idAttr = itemEl.getAttribute('ID');
          const id = idAttr ? Number.parseInt(idAttr, 10) : Number.NaN;
          const relEl = getFirstChildElement(itemEl, 'Rel');
          const relId = relEl ? getRelId(relEl) : undefined;
          if (!Number.isFinite(id) || !relId) {
            continue;
          }
          const rel = relById.get(relId);
          if (rel && rel.type === relType) {
            byId.set(id, {
              rel,
              targetPath: resolveRelTarget(indexPartPath, rel.target),
            });
          }
        }
      }
    } catch {
      // Ignore malformed existing index XML; we regenerate it cleanly.
    }
  }

  const allOtherRels = existingRels.filter((r) => r.type !== relType);
  return { byId, allOtherRels, usedRelIds, usedPartPaths };
}

function writeMasters(
  pkg: OpcPackage,
  documentPartPath: string,
  mastersRecord: Record<number, VMaster>,
  masterOrder: readonly number[] | undefined,
  ctx: VsdxWriteContext,
): void {
  const orderedEntries: Array<[number, VMaster]> = [];
  const seenIds = new Set<number>();
  if (masterOrder && masterOrder.length > 0) {
    for (const id of masterOrder) {
      const m = mastersRecord[id];
      if (m && !seenIds.has(id)) {
        seenIds.add(id);
        orderedEntries.push([id, m]);
      }
    }
  }
  for (const [id, m] of sortNumericKeys(mastersRecord)) {
    if (!seenIds.has(id)) {
      seenIds.add(id);
      orderedEntries.push([id, m]);
    }
  }
  if (orderedEntries.length === 0) {
    const mastersPartPath = findPartByRelType(
      pkg,
      documentPartPath,
      REL_TYPE_MASTERS,
      DEFAULT_MASTERS_PATH,
    );
    const { usedPartPaths } = collectExistingIndexedRels(
      pkg,
      mastersPartPath,
      'Master',
      REL_TYPE_MASTER,
    );
    for (const oldPath of usedPartPaths) {
      pkg.deletePart(oldPath);
      const oldRelsPath = getRelsPath(oldPath);
      if (pkg.hasPart(oldRelsPath)) {
        pkg.deletePart(oldRelsPath);
      }
    }
    if (pkg.hasPart(mastersPartPath)) {
      pkg.deletePart(mastersPartPath);
    }
    const mastersRelsPath = getRelsPath(mastersPartPath);
    if (pkg.hasPart(mastersRelsPath)) {
      pkg.deletePart(mastersRelsPath);
    }
    const existingDocRels = pkg.getRelationships(documentPartPath);
    const filteredDocRels = existingDocRels.filter((r) => r.type !== REL_TYPE_MASTERS);
    if (filteredDocRels.length !== existingDocRels.length) {
      pkg.setRelationships(documentPartPath, filteredDocRels);
    }
    return;
  }

  const mastersPartPath = findPartByRelType(
    pkg,
    documentPartPath,
    REL_TYPE_MASTERS,
    DEFAULT_MASTERS_PATH,
  );
  const mastersDir = getDirectory(mastersPartPath);

  const { byId, allOtherRels, usedRelIds, usedPartPaths } = collectExistingIndexedRels(
    pkg,
    mastersPartPath,
    'Master',
    REL_TYPE_MASTER,
  );

  const mastersDoc = createVisioXmlDoc('Masters');
  const mastersRoot = mastersDoc.documentElement;
  if (!mastersRoot) {
    throw new Error('Failed to create Masters root element');
  }

  const nextRels: OpcRelationship[] = [...allOtherRels];
  const activePartPaths = new Set<string>();

  for (const [, master] of orderedEntries) {
    const isSectionHeader = master.shapes.length === 0;
    const masterEl = mastersDoc.createElementNS(VISIO_MAIN_NS, 'Master');
    masterEl.setAttribute('ID', String(master.id));
    masterEl.setAttribute('Name', master.name);
    masterEl.setAttribute('NameU', master.nameU);
    if (isSectionHeader) {
      masterEl.setAttribute('IsCustomName', '1');
      masterEl.setAttribute('IsCustomNameU', '1');
      masterEl.setAttribute('Hidden', '0');
      masterEl.setAttribute('MasterType', String(master.masterType ?? 2));
    } else if (master.masterType !== undefined) {
      masterEl.setAttribute('MasterType', String(master.masterType));
    }
    if (master.uniqueId !== undefined) {
      masterEl.setAttribute('UniqueID', master.uniqueId);
    }
    if (master.baseId !== undefined) {
      masterEl.setAttribute('BaseID', master.baseId);
    }
    if (master.prompt !== undefined) {
      masterEl.setAttribute('Prompt', master.prompt);
    }
    appendInlinePageSheet(mastersDoc, masterEl, master.pageSheet, ctx);

    if (isSectionHeader) {
      mastersRoot.appendChild(masterEl);
      continue;
    }

    const existing = byId.get(master.id);
    const masterContentPath =
      existing?.targetPath ?? allocatePartPath(mastersDir, 'master', usedPartPaths);
    const relTarget = getRelativePath(mastersPartPath, masterContentPath);
    const relId = existing?.rel.id ?? allocateRelId(usedRelIds);

    activePartPaths.add(masterContentPath);
    nextRels.push({
      id: relId,
      type: REL_TYPE_MASTER,
      target: relTarget,
    });

    masterEl.appendChild(createRelElement(mastersDoc, relId));
    mastersRoot.appendChild(masterEl);

    const contentDoc = createVisioXmlDoc('MasterContents');
    const contentRoot = contentDoc.documentElement;
    if (!contentRoot) {
      throw new Error('Failed to create MasterContents root element');
    }

    if (master.shapes.length > 0) {
      const shapesEl = contentDoc.createElementNS(VISIO_MAIN_NS, 'Shapes');
      for (const shape of master.shapes) {
        appendShape(pkg, masterContentPath, contentDoc, shapesEl, shape, ctx);
      }
      contentRoot.appendChild(shapesEl);
    }

    pkg.setXml(masterContentPath, contentDoc, CONTENT_TYPE_MASTER);
  }

  for (const oldPath of usedPartPaths) {
    if (!activePartPaths.has(oldPath)) {
      pkg.deletePart(oldPath);
    }
  }

  pkg.setXml(mastersPartPath, mastersDoc, CONTENT_TYPE_MASTERS);
  pkg.setRelationships(mastersPartPath, nextRels);
  ensureRelationship(pkg, documentPartPath, REL_TYPE_MASTERS, mastersPartPath);
}

function writePages(
  pkg: OpcPackage,
  documentPartPath: string,
  pages: VPage[],
  ctx: VsdxWriteContext,
): void {
  const pagesPartPath = findPartByRelType(
    pkg,
    documentPartPath,
    REL_TYPE_PAGES,
    DEFAULT_PAGES_PATH,
  );
  const pagesDir = getDirectory(pagesPartPath);

  const { byId, allOtherRels, usedRelIds, usedPartPaths } = collectExistingIndexedRels(
    pkg,
    pagesPartPath,
    'Page',
    REL_TYPE_PAGE,
  );

  const pagesDoc = createVisioXmlDoc('Pages');
  const pagesRoot = pagesDoc.documentElement;
  if (!pagesRoot) {
    throw new Error('Failed to create Pages root element');
  }

  const nextRels: OpcRelationship[] = [...allOtherRels];
  const activePartPaths = new Set<string>();

  for (const page of pages) {
    const existing = byId.get(page.id);
    const pageContentPath =
      existing?.targetPath ?? allocatePartPath(pagesDir, 'page', usedPartPaths);
    const relTarget = getRelativePath(pagesPartPath, pageContentPath);
    const relId = existing?.rel.id ?? allocateRelId(usedRelIds);

    activePartPaths.add(pageContentPath);
    nextRels.push({
      id: relId,
      type: REL_TYPE_PAGE,
      target: relTarget,
    });

    const pageEl = pagesDoc.createElementNS(VISIO_MAIN_NS, 'Page');
    pageEl.setAttribute('ID', String(page.id));
    pageEl.setAttribute('Name', page.name);
    pageEl.setAttribute('NameU', page.nameU);
    if (page.isBackground) {
      pageEl.setAttribute('Background', '1');
    }
    if (page.backPageId !== undefined) {
      pageEl.setAttribute('BackPage', String(page.backPageId));
    }
    appendInlinePageSheet(pagesDoc, pageEl, normalizePageSheetForWrite(page.sheet), ctx);
    pageEl.appendChild(createRelElement(pagesDoc, relId));
    pagesRoot.appendChild(pageEl);

    const contentDoc = createVisioXmlDoc('PageContents');
    const contentRoot = contentDoc.documentElement;
    if (!contentRoot) {
      throw new Error('Failed to create PageContents root element');
    }

    if (page.shapes.length > 0) {
      const shapesEl = contentDoc.createElementNS(VISIO_MAIN_NS, 'Shapes');
      for (const shape of page.shapes) {
        appendShape(pkg, pageContentPath, contentDoc, shapesEl, shape, ctx);
      }
      contentRoot.appendChild(shapesEl);
    }

    appendConnects(contentDoc, contentRoot, page.connects);

    pkg.setXml(pageContentPath, contentDoc, CONTENT_TYPE_PAGE);
  }

  for (const oldPath of usedPartPaths) {
    if (!activePartPaths.has(oldPath)) {
      pkg.deletePart(oldPath);
    }
  }

  pkg.setXml(pagesPartPath, pagesDoc, CONTENT_TYPE_PAGES);
  pkg.setRelationships(pagesPartPath, nextRels);
  ensureRelationship(pkg, documentPartPath, REL_TYPE_PAGES, pagesPartPath);
}

// ---------------------------------------------------------------------------
// Public Writer Entrypoint
// ---------------------------------------------------------------------------

/**
 * Serializes a canonical `VDocument` to a Visio OPC XML archive
 * (`.vsdx`, `.vssx`, `.vstx`, `.vsdm`, `.vssm`, `.vstm`).
 */
export async function writeVsdx(
  doc: VDocument,
  options?: VsdxWriteOptions,
): Promise<Uint8Array> {
  const preserveRaw = options?.preserveRawArchive !== false;
  const hasRawArchive = Boolean(preserveRaw && doc.rawOpcArchive);
  const ctx: VsdxWriteContext = { hasRawArchive };
  const pkg = hasRawArchive && doc.rawOpcArchive
    ? await OpcPackage.fromBytes(doc.rawOpcArchive)
    : OpcPackage.createEmpty();

  const documentPartPath = findPartByRelType(
    pkg,
    '',
    REL_TYPE_DOCUMENT,
    DEFAULT_DOCUMENT_PATH,
  );
  const corePropsPath = findPartByRelType(
    pkg,
    '',
    REL_TYPE_CORE_PROPS,
    DEFAULT_CORE_PROPS_PATH,
  );
  const appPropsPath = findPartByRelType(
    pkg,
    '',
    REL_TYPE_APP_PROPS,
    DEFAULT_APP_PROPS_PATH,
  );
  const customPropsPath = findPartByRelType(
    pkg,
    '',
    REL_TYPE_CUSTOM_PROPS,
    DEFAULT_CUSTOM_PROPS_PATH,
  );

  const format = resolveOutputFormat(doc, options?.format);
  const macroEnabled =
    format === 'vsdm' ||
    format === 'vssm' ||
    format === 'vstm' ||
    hasVbaProject(pkg, documentPartPath);
  const documentContentType = getDocumentContentType(format, macroEnabled);

  writeCoreProps(pkg, doc, corePropsPath);
  writeAppProps(pkg, doc, appPropsPath);
  writeCustomProps(pkg, doc, customPropsPath);
  writeDocumentPart(pkg, doc, documentPartPath, documentContentType, ctx);
  writeMasters(pkg, documentPartPath, doc.masters, doc.masterOrder, ctx);

  const isStencilFormat = format === 'vssx' || format === 'vssm';
  if (!isStencilFormat || doc.pages.length > 0) {
    writePages(pkg, documentPartPath, doc.pages, ctx);
  }

  return pkg.toBytes();
}
