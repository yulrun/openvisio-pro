/**
 * Open Packaging Conventions (OPC / ECMA-376) ZIP & XML Package Layer
 * Supports lossless round-tripping for Visio OPC formats:
 * .vsdx, .vssx, .vstx, .vsdm, .vssm, .vstm
 */

import JSZip from 'jszip';
import {
  DOMParser,
  XMLSerializer,
  type Document,
  type Element,
  type Node,
} from '@xmldom/xmldom';

export type { Document as XmlDocument, Element as XmlElement } from '@xmldom/xmldom';

// ---------------------------------------------------------------------------
// Standard OPC & Visio XML Namespace Constants
// ---------------------------------------------------------------------------

export const VISIO_MAIN_NS = 'http://schemas.microsoft.com/office/visio/2012/main';
export const OFFICE_REL_NS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const PKG_REL_NS =
  'http://schemas.openxmlformats.org/package/2006/relationships';
export const CONTENT_TYPES_NS =
  'http://schemas.openxmlformats.org/package/2006/content-types';

// ---------------------------------------------------------------------------
// Standard OPC & Visio Relationship Type URIs
// ---------------------------------------------------------------------------

export const REL_TYPE_DOCUMENT =
  'http://schemas.microsoft.com/visio/2010/relationships/document';
export const REL_TYPE_PAGES =
  'http://schemas.microsoft.com/visio/2010/relationships/pages';
export const REL_TYPE_PAGE =
  'http://schemas.microsoft.com/visio/2010/relationships/page';
export const REL_TYPE_MASTERS =
  'http://schemas.microsoft.com/visio/2010/relationships/masters';
export const REL_TYPE_MASTER =
  'http://schemas.microsoft.com/visio/2010/relationships/master';
export const REL_TYPE_THEME =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
export const REL_TYPE_WINDOWS =
  'http://schemas.microsoft.com/visio/2010/relationships/windows';
export const REL_TYPE_CORE_PROPS =
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
export const REL_TYPE_APP_PROPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';
export const REL_TYPE_IMAGE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
export const REL_TYPE_VBA =
  'http://schemas.microsoft.com/office/2006/relationships/vbaProject';

// ---------------------------------------------------------------------------
// Standard OPC & Visio Content-Type Constants
// ---------------------------------------------------------------------------

export const CONTENT_TYPE_RELS =
  'application/vnd.openxmlformats-package.relationships+xml';
export const CONTENT_TYPE_XML = 'application/xml';

export const CONTENT_TYPE_VSDX = 'application/vnd.ms-visio.drawing.main+xml';
export const CONTENT_TYPE_VSSX = 'application/vnd.ms-visio.stencil.main+xml';
export const CONTENT_TYPE_VSTX = 'application/vnd.ms-visio.template.main+xml';
export const CONTENT_TYPE_VSDM =
  'application/vnd.ms-visio.drawing.macroEnabled.main+xml';
export const CONTENT_TYPE_VSSM =
  'application/vnd.ms-visio.stencil.macroEnabled.main+xml';
export const CONTENT_TYPE_VSTM =
  'application/vnd.ms-visio.template.macroEnabled.main+xml';

export const CONTENT_TYPE_PAGES = 'application/vnd.ms-visio.pages+xml';
export const CONTENT_TYPE_PAGE = 'application/vnd.ms-visio.page+xml';
export const CONTENT_TYPE_MASTERS = 'application/vnd.ms-visio.masters+xml';
export const CONTENT_TYPE_MASTER = 'application/vnd.ms-visio.master+xml';
export const CONTENT_TYPE_WINDOWS = 'application/vnd.ms-visio.windows+xml';
export const CONTENT_TYPE_THEME =
  'application/vnd.openxmlformats-officedocument.theme+xml';
export const CONTENT_TYPE_CORE_PROPS =
  'application/vnd.openxmlformats-package.core-properties+xml';
export const CONTENT_TYPE_APP_PROPS =
  'application/vnd.openxmlformats-officedocument.extended-properties+xml';
export const CONTENT_TYPE_VBA = 'application/vnd.ms-office.vbaProject';

export const CONTENT_TYPES_PART = '[Content_Types].xml';
export const PACKAGE_RELS_PART = '_rels/.rels';

const XML_DECLARATION = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>';
const XML_DECLARATION_RE = /^\s*<\?xml\b/i;

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder('utf-8');
const xmlSerializer = new XMLSerializer();

// ---------------------------------------------------------------------------
// Public Types
// ---------------------------------------------------------------------------

export interface OpcRelationship {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

export interface OpcContentTypes {
  /** Lowercase file extensions (without leading dot) mapped to MIME content types. */
  defaults: Record<string, string>;
  /** Normalized part paths (without leading slash) mapped to MIME content types. */
  overrides: Record<string, string>;
}

// ---------------------------------------------------------------------------
// Pure Path Helpers
// ---------------------------------------------------------------------------

/**
 * Normalizes an OPC part path: converts backslashes to forward slashes,
 * strips leading/trailing slashes, removes `.` segments, and resolves `..`
 * segments clamped at the package root.
 */
export function normalizePartPath(path: string): string {
  const rawSegments = path.replace(/\\/g, '/').split('/');
  const resolved: string[] = [];

  for (const segment of rawSegments) {
    if (segment === '' || segment === '.') {
      continue;
    }
    if (segment === '..') {
      if (resolved.length > 0) {
        resolved.pop();
      }
      continue;
    }
    resolved.push(segment);
  }

  return resolved.join('/');
}

/**
 * Computes the OPC `.rels` part path for a given source part path.
 * - `''` (package root) -> `'_rels/.rels'`
 * - `'visio/pages/pages.xml'` -> `'visio/pages/_rels/pages.xml.rels'`
 */
export function getRelsPath(partPath: string): string {
  const normalized = normalizePartPath(partPath);
  if (normalized === '') {
    return PACKAGE_RELS_PART;
  }

  const lastSlash = normalized.lastIndexOf('/');
  if (lastSlash === -1) {
    return `_rels/${normalized}.rels`;
  }

  const dir = normalized.slice(0, lastSlash);
  const fileName = normalized.slice(lastSlash + 1);
  return `${dir}/_rels/${fileName}.rels`;
}

/**
 * Resolves a relationship target URI against its source part's directory.
 * Leading-slash targets are treated as package-root-absolute and normalized
 * without the leading slash.
 */
export function resolveRelTarget(sourcePartPath: string, target: string): string {
  const cleanTarget = target.replace(/\\/g, '/');
  if (cleanTarget.startsWith('/')) {
    return normalizePartPath(cleanTarget);
  }

  const normalizedSource = normalizePartPath(sourcePartPath);
  const lastSlash = normalizedSource.lastIndexOf('/');
  if (lastSlash === -1) {
    return normalizePartPath(cleanTarget);
  }

  const sourceDir = normalizedSource.slice(0, lastSlash);
  return normalizePartPath(`${sourceDir}/${cleanTarget}`);
}

// ---------------------------------------------------------------------------
// XML Helpers (@xmldom/xmldom)
// ---------------------------------------------------------------------------

/**
 * Parses an XML string into an `@xmldom/xmldom` `Document`.
 * Throws a descriptive Error if the XML is malformed (error or fatalError).
 */
export function parseXml(xmlText: string): Document {
  const sanitized = xmlText.startsWith('\uFEFF') ? xmlText.slice(1) : xmlText;
  if (sanitized.trim() === '') {
    throw new Error('Failed to parse XML: document is empty');
  }

  const parserErrors: string[] = [];
  const parser = new DOMParser({
    onError: (level, msg) => {
      if (level === 'error' || level === 'fatalError') {
        parserErrors.push(`[${level}] ${msg}`);
        throw new Error(msg);
      }
    },
  });

  let doc: Document;
  try {
    doc = parser.parseFromString(sanitized, 'application/xml');
  } catch (err) {
    const detail =
      parserErrors.length > 0
        ? parserErrors.join('; ')
        : err instanceof Error
          ? err.message
          : String(err);
    throw new Error(`Failed to parse XML: ${detail}`);
  }

  if (parserErrors.length > 0) {
    throw new Error(`Failed to parse XML: ${parserErrors.join('; ')}`);
  }

  if (!doc.documentElement) {
    throw new Error('Failed to parse XML: missing root element');
  }

  return doc;
}

/**
 * Serializes an `@xmldom/xmldom` `Document` to a UTF-8 XML string,
 * prepending `<?xml version="1.0" encoding="utf-8" standalone="yes"?>`
 * when no XML declaration is present.
 */
export function serializeXml(doc: Document): string {
  const serialized = xmlSerializer.serializeToString(doc);
  if (XML_DECLARATION_RE.test(serialized)) {
    return serialized;
  }
  return `${XML_DECLARATION}\n${serialized}`;
}

// ---------------------------------------------------------------------------
// Internal DOM Helpers
// ---------------------------------------------------------------------------

function isElementNode(node: Node): node is Element {
  return node.nodeType === 1;
}

function getChildElementsByLocalName(parent: Element, localName: string): Element[] {
  const result: Element[] = [];
  const children = parent.childNodes;
  for (let i = 0; i < children.length; i++) {
    const child = children.item(i);
    if (child && isElementNode(child) && child.localName === localName) {
      result.push(child);
    }
  }
  return result;
}

function normalizeExtension(extension: string): string {
  return extension.replace(/^\.+/, '').toLowerCase();
}

function getFileExtension(partPath: string): string | undefined {
  const lastSlash = partPath.lastIndexOf('/');
  const fileName = lastSlash === -1 ? partPath : partPath.slice(lastSlash + 1);
  const lastDot = fileName.lastIndexOf('.');
  if (lastDot <= 0 || lastDot === fileName.length - 1) {
    return undefined;
  }
  return fileName.slice(lastDot + 1).toLowerCase();
}

function createEmptyContentTypesXml(): Document {
  return parseXml(
    `${XML_DECLARATION}\n` +
      `<Types xmlns="${CONTENT_TYPES_NS}">` +
      `<Default Extension="rels" ContentType="${CONTENT_TYPE_RELS}"/>` +
      `<Default Extension="xml" ContentType="${CONTENT_TYPE_XML}"/>` +
      `</Types>`,
  );
}

function createEmptyRelationshipsXml(): Document {
  return parseXml(
    `${XML_DECLARATION}\n<Relationships xmlns="${PKG_REL_NS}"/>`,
  );
}

// ---------------------------------------------------------------------------
// OpcPackage
// ---------------------------------------------------------------------------

export class OpcPackage {
  private readonly parts: Map<string, Uint8Array>;

  private constructor(parts: Map<string, Uint8Array>) {
    this.parts = parts;
  }

  /**
   * Loads an OPC ZIP package from raw bytes, preserving every part
   * (XML and binary, including `vbaProject.bin`, `theme1.xml`, `media/*`,
   * `customXml/*`) verbatim unless explicitly modified.
   */
  static async fromBytes(bytes: Uint8Array): Promise<OpcPackage> {
    const zip = await JSZip.loadAsync(bytes);
    const parts = new Map<string, Uint8Array>();

    const entries = Object.values(zip.files);
    for (const entry of entries) {
      if (entry.dir) {
        continue;
      }
      const normalizedPath = normalizePartPath(entry.name);
      if (normalizedPath === '') {
        continue;
      }
      const data = await entry.async('uint8array');
      parts.set(normalizedPath, data);
    }

    return new OpcPackage(parts);
  }

  /**
   * Creates a minimal valid empty OPC package containing `[Content_Types].xml`
   * (with `rels` and `xml` defaults) and an empty `_rels/.rels`.
   */
  static createEmpty(): OpcPackage {
    const pkg = new OpcPackage(new Map());
    pkg.setXml(CONTENT_TYPES_PART, createEmptyContentTypesXml());
    pkg.setXml(PACKAGE_RELS_PART, createEmptyRelationshipsXml());
    return pkg;
  }

  /** Returns true if a part exists at the given normalized path. */
  hasPart(path: string): boolean {
    return this.parts.has(normalizePartPath(path));
  }

  /** Returns all normalized part paths in deterministic sorted order. */
  listParts(): string[] {
    return Array.from(this.parts.keys()).sort();
  }

  /** Returns a copy of the raw bytes for a part, or `undefined` if absent. */
  getBinary(path: string): Uint8Array | undefined {
    const data = this.parts.get(normalizePartPath(path));
    return data ? new Uint8Array(data) : undefined;
  }

  /** Stores binary bytes at the given path and optionally registers its content type. */
  setBinary(path: string, data: Uint8Array, contentType?: string): void {
    const normalized = normalizePartPath(path);
    if (normalized === '') {
      throw new Error('Cannot set OPC part with an empty path');
    }
    this.parts.set(normalized, new Uint8Array(data));
    if (contentType !== undefined) {
      this.ensureContentType(normalized, contentType);
    }
  }

  /** Returns the UTF-8 decoded text of a part, or `undefined` if absent. */
  getText(path: string): string | undefined {
    const data = this.parts.get(normalizePartPath(path));
    return data ? textDecoder.decode(data) : undefined;
  }

  /** Encodes UTF-8 text into a part and optionally registers its content type. */
  setText(path: string, text: string, contentType?: string): void {
    const normalized = normalizePartPath(path);
    if (normalized === '') {
      throw new Error('Cannot set OPC part with an empty path');
    }
    this.parts.set(normalized, textEncoder.encode(text));
    if (contentType !== undefined) {
      this.ensureContentType(normalized, contentType);
    }
  }

  /** Parses and returns the XML `Document` of a part, or `undefined` if absent. */
  getXml(path: string): Document | undefined {
    const text = this.getText(path);
    return text !== undefined ? parseXml(text) : undefined;
  }

  /** Serializes an XML `Document` into a part and optionally registers its content type. */
  setXml(path: string, doc: Document, contentType?: string): void {
    this.setText(path, serializeXml(doc), contentType);
  }

  /**
   * Deletes a part if present and removes any corresponding `<Override>` entry
   * from `[Content_Types].xml`.
   */
  deletePart(path: string): void {
    const normalized = normalizePartPath(path);
    this.parts.delete(normalized);

    if (normalized === CONTENT_TYPES_PART || !this.parts.has(CONTENT_TYPES_PART)) {
      return;
    }

    const doc = this.getXml(CONTENT_TYPES_PART);
    if (!doc?.documentElement) {
      return;
    }

    const overrides = getChildElementsByLocalName(doc.documentElement, 'Override');
    let removed = false;
    for (const el of overrides) {
      const partName = el.getAttribute('PartName');
      if (partName && normalizePartPath(partName) === normalized) {
        doc.documentElement.removeChild(el);
        removed = true;
      }
    }

    if (removed) {
      this.parts.set(CONTENT_TYPES_PART, textEncoder.encode(serializeXml(doc)));
    }
  }

  /** Parses `[Content_Types].xml` into default extension and override part mappings. */
  getContentTypes(): OpcContentTypes {
    const defaults: Record<string, string> = {};
    const overrides: Record<string, string> = {};

    const doc = this.getXml(CONTENT_TYPES_PART);
    if (!doc?.documentElement) {
      return { defaults, overrides };
    }

    for (const el of getChildElementsByLocalName(doc.documentElement, 'Default')) {
      const ext = el.getAttribute('Extension');
      const contentType = el.getAttribute('ContentType');
      if (ext && contentType) {
        defaults[normalizeExtension(ext)] = contentType;
      }
    }

    for (const el of getChildElementsByLocalName(doc.documentElement, 'Override')) {
      const partName = el.getAttribute('PartName');
      const contentType = el.getAttribute('ContentType');
      if (partName && contentType) {
        overrides[normalizePartPath(partName)] = contentType;
      }
    }

    return { defaults, overrides };
  }

  /** Adds or updates a `<Default Extension="..." ContentType="..."/>` entry. */
  setDefaultContentType(extension: string, contentType: string): void {
    const ext = normalizeExtension(extension);
    if (ext === '') {
      throw new Error('Content type extension cannot be empty');
    }

    const doc = this.getOrCreateContentTypesDoc();
    const root = doc.documentElement;
    if (!root) {
      throw new Error('Invalid [Content_Types].xml: missing root element');
    }

    for (const el of getChildElementsByLocalName(root, 'Default')) {
      const existingExt = el.getAttribute('Extension');
      if (existingExt && normalizeExtension(existingExt) === ext) {
        if (el.getAttribute('ContentType') === contentType) {
          return;
        }
        el.setAttribute('ContentType', contentType);
        this.parts.set(CONTENT_TYPES_PART, textEncoder.encode(serializeXml(doc)));
        return;
      }
    }

    const entry = doc.createElementNS(CONTENT_TYPES_NS, 'Default');
    entry.setAttribute('Extension', ext);
    entry.setAttribute('ContentType', contentType);

    // Per ECMA-376, Default elements precede Override elements.
    const firstOverride = getChildElementsByLocalName(root, 'Override')[0];
    if (firstOverride) {
      root.insertBefore(entry, firstOverride);
    } else {
      root.appendChild(entry);
    }

    this.parts.set(CONTENT_TYPES_PART, textEncoder.encode(serializeXml(doc)));
  }

  /** Adds or updates an `<Override PartName="/..." ContentType="..."/>` entry. */
  setOverrideContentType(partPath: string, contentType: string): void {
    const normalized = normalizePartPath(partPath);
    if (normalized === '') {
      throw new Error('Override content type part path cannot be empty');
    }

    const doc = this.getOrCreateContentTypesDoc();
    const root = doc.documentElement;
    if (!root) {
      throw new Error('Invalid [Content_Types].xml: missing root element');
    }

    for (const el of getChildElementsByLocalName(root, 'Override')) {
      const existingPart = el.getAttribute('PartName');
      if (existingPart && normalizePartPath(existingPart) === normalized) {
        if (el.getAttribute('ContentType') === contentType) {
          return;
        }
        el.setAttribute('ContentType', contentType);
        this.parts.set(CONTENT_TYPES_PART, textEncoder.encode(serializeXml(doc)));
        return;
      }
    }

    const entry = doc.createElementNS(CONTENT_TYPES_NS, 'Override');
    entry.setAttribute('PartName', `/${normalized}`);
    entry.setAttribute('ContentType', contentType);
    root.appendChild(entry);

    this.parts.set(CONTENT_TYPES_PART, textEncoder.encode(serializeXml(doc)));
  }

  /** Returns all relationships defined for `sourcePartPath` (default: package root). */
  getRelationships(sourcePartPath = ''): OpcRelationship[] {
    const relsPath = getRelsPath(sourcePartPath);
    const doc = this.getXml(relsPath);
    if (!doc?.documentElement) {
      return [];
    }

    const rels: OpcRelationship[] = [];
    for (const el of getChildElementsByLocalName(doc.documentElement, 'Relationship')) {
      const id = el.getAttribute('Id');
      const type = el.getAttribute('Type');
      const target = el.getAttribute('Target');
      if (!id || !type || target === null) {
        continue;
      }
      const targetMode = el.getAttribute('TargetMode');
      const rel: OpcRelationship = { id, type, target };
      if (targetMode) {
        rel.targetMode = targetMode;
      }
      rels.push(rel);
    }

    return rels;
  }

  /** Replaces the relationships `.rels` part for `sourcePartPath`. */
  setRelationships(sourcePartPath: string, rels: OpcRelationship[]): void {
    const relsPath = getRelsPath(sourcePartPath);
    const doc = createEmptyRelationshipsXml();
    const root = doc.documentElement;
    if (!root) {
      throw new Error('Failed to create Relationships root element');
    }

    for (const rel of rels) {
      const el = doc.createElementNS(PKG_REL_NS, 'Relationship');
      el.setAttribute('Id', rel.id);
      el.setAttribute('Type', rel.type);
      el.setAttribute('Target', rel.target);
      if (rel.targetMode !== undefined) {
        el.setAttribute('TargetMode', rel.targetMode);
      }
      root.appendChild(el);
    }

    this.parts.set(relsPath, textEncoder.encode(serializeXml(doc)));

    if (this.parts.has(CONTENT_TYPES_PART)) {
      const contentTypes = this.getContentTypes();
      if (!contentTypes.defaults.rels) {
        this.setDefaultContentType('rels', CONTENT_TYPE_RELS);
      }
    }
  }

  /**
   * Adds a relationship to `sourcePartPath`'s `.rels` part.
   * - If an identical `type` + `target` (+ `targetMode`) relationship already exists,
   *   returns it without modifying the `.rels` part.
   * - If `id` is omitted, generates the next unused `rIdN`.
   * - If an explicit `id` collides with a different existing relationship, throws an Error.
   */
  addRelationship(
    sourcePartPath: string,
    type: string,
    target: string,
    id?: string,
    targetMode?: string,
  ): OpcRelationship {
    const rels = this.getRelationships(sourcePartPath);

    const existing = rels.find(
      (r) => r.type === type && r.target === target && r.targetMode === targetMode,
    );
    if (existing) {
      return existing;
    }

    let relId: string;
    if (id !== undefined) {
      if (rels.some((r) => r.id === id)) {
        throw new Error(
          `Relationship ID "${id}" already exists in "${getRelsPath(sourcePartPath)}"`,
        );
      }
      relId = id;
    } else {
      const usedIds = new Set(rels.map((r) => r.id));
      let nextNum = 1;
      while (usedIds.has(`rId${nextNum}`)) {
        nextNum++;
      }
      relId = `rId${nextNum}`;
    }

    const newRel: OpcRelationship = { id: relId, type, target };
    if (targetMode !== undefined) {
      newRel.targetMode = targetMode;
    }
    rels.push(newRel);
    this.setRelationships(sourcePartPath, rels);
    return newRel;
  }

  /**
   * Looks up a relationship by `relId` on `sourcePartPath` and returns its
   * resolved normalized target path (or raw URL for `TargetMode="External"`).
   */
  resolveRelationshipTarget(
    sourcePartPath: string,
    relId: string,
  ): string | undefined {
    const rel = this.getRelationships(sourcePartPath).find((r) => r.id === relId);
    if (!rel) {
      return undefined;
    }
    if (rel.targetMode?.toLowerCase() === 'external') {
      return rel.target;
    }
    return resolveRelTarget(sourcePartPath, rel.target);
  }

  /**
   * Packs all preserved and updated parts into a deflated ZIP archive (`Uint8Array`).
   */
  async toBytes(): Promise<Uint8Array> {
    const zip = new JSZip();
    for (const partPath of this.listParts()) {
      const data = this.parts.get(partPath);
      if (data) {
        zip.file(partPath, data);
      }
    }
    return zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  }

  // -------------------------------------------------------------------------
  // Private Helpers
  // -------------------------------------------------------------------------

  private getOrCreateContentTypesDoc(): Document {
    return this.getXml(CONTENT_TYPES_PART) ?? createEmptyContentTypesXml();
  }

  private ensureContentType(normalizedPath: string, contentType: string): void {
    if (normalizedPath === CONTENT_TYPES_PART) {
      return;
    }

    const existing = this.getContentTypes();
    if (existing.overrides[normalizedPath] === contentType) {
      return;
    }

    if (!(normalizedPath in existing.overrides)) {
      const ext = getFileExtension(normalizedPath);
      if (ext && existing.defaults[ext] === contentType) {
        return;
      }
    }

    this.setOverrideContentType(normalizedPath, contentType);
  }
}
