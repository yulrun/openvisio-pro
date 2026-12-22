/**
 * Vector SVG & Multi-Page / Tiled PDF Exporter.
 *
 * Pure TypeScript core module compatible with both Browser and Node/Vitest.
 * Browser-only operations (`svg2pdf.js` DOM rendering and PNG canvas rasterization)
 * are strictly guarded behind runtime environment checks.
 *
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP,
 * angles in Radians (RAD), counter-clockwise.
 */

import { jsPDF } from 'jspdf';
import {
  computeDimensionGeometry,
  isDimensionShape,
  type DimensionRenderGeometry,
} from '@/core/document/dimensions';
import { VISIO_DEFAULT_FACES, VISIO_STANDARD_COLORS } from '@/core/document/factory';
import {
  computePrintTiles,
  type PrintTilingOptions,
  type PrintTilingPlan,
} from '@/core/formats/print/tiling';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import {
  applyMatrix,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
  type Point2D,
  type Rect2D,
} from '@/core/geometry/transforms';
import {
  buildRoutedConnectorSvgPath,
  detectLineJumps,
  parseStoredWaypoints,
  reanchorOrthogonalWaypoints,
  routeConnector,
  type LineJump,
  type RouteStyle,
} from '@/core/routing/connectorRouter';
import {
  findMasterShape,
  resolveEffectiveSections,
  resolvePageCell,
  resolveShapeCell,
} from '@/core/shapesheet/inheritance';
import { formatVisioFieldValue } from '@/core/units/units';
import type { VCell, VDocument, VPage, VRow, VSection, VShape } from '@/types/visio';

/** Options controlling SVG string generation for a single Visio page or print tile. */
export interface SvgRenderOptions {
  /** Composite linked `backPageId` background pages first (default `true`). */
  includeBackground?: boolean;
  /** Output DPI mapping Visio inches to SVG pixels (default `96`). */
  dpi?: number;
  /** Render page grid lines behind shapes (default `false`). */
  showGrid?: boolean;
  /** Optional Visio-inch crop window (bottom-left Y-up) for rendering a single print tile. */
  clipRect?: Rect2D;
  /** Optional header text rendered near the top edge of the SVG viewport. */
  headerText?: string;
  /** Optional footer text rendered near the bottom edge of the SVG viewport. */
  footerText?: string;
  /** When `true`, skip shapes on non-printing layers, `NonPrinting=1` shapes, and guides. */
  forPrint?: boolean;
}

/** Options controlling multi-page / tiled PDF export. */
export interface PdfExportOptions {
  /** Explicit page IDs to export (defaults to all foreground pages). */
  pageIds?: number[];
  /** Optional tiling/paper/orientation/margin overrides forwarded to `computePrintTiles`. */
  tiling?: PrintTilingOptions;
  /** Composite linked `backPageId` background pages first (default `true`). */
  includeBackground?: boolean;
  /** Optional header text placed in the top margin of each PDF sheet. */
  headerText?: string;
  /** Optional footer text placed in the bottom margin of each PDF sheet. */
  footerText?: string;
}

interface LayerState {
  visible: boolean;
  print: boolean;
}

interface ResolvedConnectorInfo {
  shape: VShape;
  chain: VShape[];
  style: RouteStyle;
  waypoints: Point2D[];
  cornerRadius: number;
  jumpCode: number;
  jumpStyle: 'arc' | 'gap';
  jumps: LineJump[];
  beginArrow: number;
  endArrow: number;
  beginArrowSize: number;
  endArrowSize: number;
}

interface ResolvedTextProps {
  text: string;
  lines: string[];
  fontFamily: string;
  fontSizeIn: number;
  color: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  horzAlign: 'left' | 'center' | 'right';
  vertAlign: 'top' | 'middle' | 'bottom';
}

interface MarkerRegistry {
  defs: string[];
  ids: Map<string, string>;
}

const DEFAULT_DPI = 96;
const DEFAULT_PAPER_WIDTH = 8.5;
const DEFAULT_PAPER_HEIGHT = 11;
const PT_PER_IN = 72;
const EPS = 1e-6;

function fmt(value: number, precision = 3): string {
  if (!Number.isFinite(value)) return '0';
  const factor = 10 ** precision;
  let rounded = Math.round(value * factor) / factor;
  if (Object.is(rounded, -0) || rounded === 0) rounded = 0;
  let str = rounded.toFixed(precision);
  if (precision > 0) {
    str = str.replace(/\.?0+$/, '');
  }
  return str === '-0' ? '0' : str;
}

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function readCellRawNumber(cell: VCell | undefined, fallback: number): number {
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) return parsed;
  }
  return fallback;
}

function readCellRawBool(cell: VCell | undefined, fallback = false): boolean {
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue !== 0;
  }
  const normalized = cell.value?.trim().toLowerCase() ?? '';
  if (normalized === '1' || normalized === 'true') return true;
  if (normalized === '0' || normalized === 'false' || normalized === '') return false;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) && parsed !== 0;
}

function readPageNum(page: VPage, name: string, fallback: number): number {
  return readCellRawNumber(resolvePageCell(page, name)?.cell, fallback);
}

function readShapeNum(doc: VDocument, shape: VShape, name: string, fallback: number): number {
  return readCellRawNumber(resolveShapeCell(doc, shape, name)?.cell, fallback);
}

function readNonDefaultShapeNum(
  doc: VDocument,
  shape: VShape,
  name: string,
  fallback: number,
): number {
  const resolved = resolveShapeCell(doc, shape, name);
  if (!resolved || resolved.origin === 'default') return fallback;
  return readCellRawNumber(resolved.cell, fallback);
}

const PDF_FONT_FALLBACK_STACK =
  ', "Segoe UI", -apple-system, BlinkMacSystemFont, Helvetica, Arial, sans-serif';
const PDF_CALIBRI_FONT_FALLBACK_STACK =
  'Calibri, Carlito, "Liberation Sans", "Segoe UI", Arial, sans-serif';

function resolveVisioFontFamily(
  doc: VDocument,
  fontCell: VCell | undefined,
): string {
  const raw = fontCell?.value?.trim() ?? '';
  let base = '';
  if (raw) {
    const lower = raw.toLowerCase();
    if (lower !== 'themed' && lower !== 'inh') {
      if (/^\d+$/.test(raw)) {
        const id = Number(raw);
        base = doc.faceNames[id] ?? VISIO_DEFAULT_FACES[id] ?? '';
      } else {
        base = raw.replace(/^"+|"+$/g, '');
      }
    }
  } else if (typeof fontCell?.numericValue === 'number' && Number.isFinite(fontCell.numericValue)) {
    const id = Math.round(fontCell.numericValue);
    base = doc.faceNames[id] ?? VISIO_DEFAULT_FACES[id] ?? '';
  }
  const lowerBase = base.trim().toLowerCase();
  if (!base.trim() || lowerBase === 'themed' || lowerBase === 'inh') {
    base = 'Calibri';
  }
  const clean = base.trim();
  if (clean.toLowerCase() === 'calibri') {
    return PDF_CALIBRI_FONT_FALLBACK_STACK;
  }
  const quoted =
    /\s/.test(clean) && !clean.startsWith('"') && !clean.startsWith("'")
      ? `"${clean}"`
      : clean;
  return `${quoted}${PDF_FONT_FALLBACK_STACK}`;
}

function readShapeBool(doc: VDocument, shape: VShape, name: string, fallback = false): boolean {
  return readCellRawBool(resolveShapeCell(doc, shape, name)?.cell, fallback);
}

function readShapeStr(doc: VDocument, shape: VShape, name: string, fallback = ''): string {
  const cell = resolveShapeCell(doc, shape, name)?.cell;
  return cell?.value ?? fallback;
}

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function rgbToHex(r: number, g: number, b: number): string {
  const hex = (n: number): string => clampByte(n).toString(16).padStart(2, '0').toUpperCase();
  return `#${hex(r)}${hex(g)}${hex(b)}`;
}

function hexToRgb(hex: string): [number, number, number] | null {
  const cleaned = hex.trim();
  const m6 = /^#([0-9a-fA-F]{6})$/.exec(cleaned);
  if (m6) {
    const v = m6[1];
    return [
      parseInt(v.slice(0, 2), 16),
      parseInt(v.slice(2, 4), 16),
      parseInt(v.slice(4, 6), 16),
    ];
  }
  const m3 = /^#([0-9a-fA-F]{3})$/.exec(cleaned);
  if (m3) {
    const v = m3[1];
    return [
      parseInt(v[0] + v[0], 16),
      parseInt(v[1] + v[1], 16),
      parseInt(v[2] + v[2], 16),
    ];
  }
  return null;
}

function resolveColor(doc: VDocument, raw: string | undefined, fallback: string): string {
  if (!raw) return fallback;
  const trimmed = raw.trim();
  if (!trimmed) return fallback;
  const lower = trimmed.toLowerCase();
  if (lower === 'themed' || lower === 'inh') {
    return fallback;
  }
  if (lower === 'none' || lower === 'transparent') {
    return 'none';
  }

  const m6 = /^#[0-9a-fA-F]{6}$/.exec(trimmed);
  if (m6) return trimmed.toUpperCase();

  const m3 = /^#([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(trimmed);
  if (m3) return `#${m3[1]}${m3[1]}${m3[2]}${m3[2]}${m3[3]}${m3[3]}`.toUpperCase();

  const rgbMatch = /^RGB\s*\(\s*([-\d.]+)\s*,\s*([-\d.]+)\s*,\s*([-\d.]+)\s*\)$/i.exec(trimmed);
  if (rgbMatch) {
    return rgbToHex(Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3]));
  }

  if (/^\d+$/.test(trimmed)) {
    const idx = Number(trimmed);
    const entry = doc.colors[idx] ?? VISIO_STANDARD_COLORS[idx];
    if (entry && entry.toLowerCase() !== 'themed') return resolveColor(doc, entry, fallback);
  }

  return fallback;
}

function getLineDashRatios(patternId: number): number[] | null {
  switch (Math.round(patternId)) {
    case 0:
    case 1:
      return null;
    case 2:
      return [6, 3];
    case 3:
      return [1.5, 2.5];
    case 4:
      return [6, 2.5, 1.5, 2.5];
    case 5:
      return [6, 2, 1.5, 2, 1.5, 2];
    case 6:
      return [10, 3];
    case 7:
      return [10, 2.5, 2, 2.5];
    case 8:
      return [10, 2, 2, 2, 2, 2];
    case 9:
      return [4, 2];
    case 10:
      return [2, 2];
    case 23:
      return [2, 1.5];
    default:
      return patternId > 1 ? [6, 3] : null;
  }
}

function getLineCapString(capId: number): 'round' | 'butt' | 'square' {
  switch (Math.round(capId)) {
    case 0:
      return 'round';
    case 1:
      return 'square';
    case 2:
      return 'butt';
    default:
      return 'round';
  }
}

function findLayerSection(page: VPage): VSection | undefined {
  if (page.sheet.sections.Layer) return page.sheet.sections.Layer;
  return Object.values(page.sheet.sections).find((sec) => sec.name === 'Layer');
}

function buildLayerMap(page: VPage): Map<number, LayerState> {
  const map = new Map<number, LayerState>();
  const section = findLayerSection(page);
  if (!section) return map;

  for (let i = 0; i < section.rows.length; i += 1) {
    const row = section.rows[i];
    if (row.del) continue;
    const idx = typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : i;
    const visible = readCellRawBool(row.cells.Visible, true);
    const print = readCellRawBool(row.cells.Print, true);
    map.set(idx, { visible, print });
  }
  return map;
}

function isShapeVisibleOnPage(
  doc: VDocument,
  shape: VShape,
  layerMap: Map<number, LayerState>,
  forPrint: boolean,
): boolean {
  if (forPrint) {
    if (shape.type === 'Guide') return false;
    if (readShapeBool(doc, shape, 'NonPrinting', false)) return false;
  }

  const rawMember = readShapeStr(doc, shape, 'LayerMember', '').trim();
  if (!rawMember || layerMap.size === 0) {
    return true;
  }

  const indices = rawMember
    .split(';')
    .map((part) => part.trim())
    .filter((part) => part.length > 0 && /^\d+$/.test(part))
    .map(Number);

  if (indices.length === 0) {
    return true;
  }

  const matchedLayers = indices
    .map((idx) => layerMap.get(idx))
    .filter((entry): entry is LayerState => entry !== undefined);

  if (matchedLayers.length === 0) {
    return true;
  }

  if (forPrint) {
    return matchedLayers.some((layer) => layer.visible && layer.print);
  }
  return matchedLayers.some((layer) => layer.visible);
}

function isConnectorShape(doc: VDocument, shape: VShape): boolean {
  return Math.round(readShapeNum(doc, shape, 'ObjType', 0)) === 2;
}

function resolveConnectorRouteStyle(doc: VDocument, shape: VShape): RouteStyle {
  const ext = Math.round(readShapeNum(doc, shape, 'ConLineRouteExt', 0));
  if (ext === 2) return 'curved';

  const routeStyle = Math.round(readShapeNum(doc, shape, 'ShapeRouteStyle', 16));
  if (routeStyle === 2) return 'straight';
  return 'orthogonal';
}

function hasExplicitEndpointCell(doc: VDocument, shape: VShape, name: string): boolean {
  const resolved = resolveShapeCell(doc, shape, name);
  return resolved !== undefined && resolved.origin !== 'default';
}

function resolveConnectorEndpoints(
  doc: VDocument,
  shape: VShape,
  chain: readonly VShape[],
): { begin: Point2D; end: Point2D } | null {
  const hasAny =
    hasExplicitEndpointCell(doc, shape, 'BeginX') ||
    hasExplicitEndpointCell(doc, shape, 'BeginY') ||
    hasExplicitEndpointCell(doc, shape, 'EndX') ||
    hasExplicitEndpointCell(doc, shape, 'EndY');

  if (hasAny) {
    const localBegin: Point2D = {
      x: readShapeNum(doc, shape, 'BeginX', 0),
      y: readShapeNum(doc, shape, 'BeginY', 0),
    };
    const localEnd: Point2D = {
      x: readShapeNum(doc, shape, 'EndX', 0),
      y: readShapeNum(doc, shape, 'EndY', 0),
    };
    if (chain.length > 1) {
      const parentMatrix = getShapeLocalToPageMatrix(chain.slice(0, -1), doc);
      return {
        begin: applyMatrix(parentMatrix, localBegin),
        end: applyMatrix(parentMatrix, localEnd),
      };
    }
    return { begin: localBegin, end: localEnd };
  }

  const { width } = getShapeTransformParams(shape, doc);
  if (width > EPS) {
    const matrix = getShapeLocalToPageMatrix(chain, doc);
    return {
      begin: applyMatrix(matrix, { x: 0, y: 0 }),
      end: applyMatrix(matrix, { x: width, y: 0 }),
    };
  }

  return null;
}

function collectObstacleBoxes(
  doc: VDocument,
  shapes: readonly VShape[],
  layerMap: Map<number, LayerState>,
  forPrint: boolean,
  parentChain: readonly VShape[],
  out: Array<{ id: number; box: Rect2D }>,
): void {
  for (const shape of shapes) {
    if (!isShapeVisibleOnPage(doc, shape, layerMap, forPrint)) continue;
    if (shape.type === 'Guide' || isConnectorShape(doc, shape) || isDimensionShape(shape)) continue;
    const chain = [...parentChain, shape];
    if (shape.shapes.length > 0 && shape.type === 'Group') {
      collectObstacleBoxes(doc, shape.shapes, layerMap, forPrint, chain, out);
    } else {
      const box = getShapeBoundingBoxInPage(chain, doc);
      if (box.width > EPS && box.height > EPS) {
        out.push({ id: shape.id, box });
      }
    }
  }
}

function readStoredWaypoints(shape: VShape): Point2D[] | null {
  const userSec = shape.sheet.sections.User;
  if (!userSec) return null;
  const row = userSec.rows.find((r) => !r.del && r.name === 'RouteWaypoints');
  return parseStoredWaypoints(row?.cells.Value?.value);
}

function buildConnectorRoutesForPage(
  doc: VDocument,
  page: VPage,
  layerMap: Map<number, LayerState>,
  forPrint: boolean,
): Map<number, ResolvedConnectorInfo> {
  const result = new Map<number, ResolvedConnectorInfo>();
  const allConnectors: Array<{ shape: VShape; chain: VShape[] }> = [];

  const gatherConnectors = (shapes: readonly VShape[], parentChain: readonly VShape[]): void => {
    for (const shape of shapes) {
      if (!isShapeVisibleOnPage(doc, shape, layerMap, forPrint)) continue;
      const chain = [...parentChain, shape];
      if (isConnectorShape(doc, shape) && !isDimensionShape(shape)) {
        allConnectors.push({ shape, chain });
      }
      if (shape.shapes.length > 0) {
        gatherConnectors(shape.shapes, chain);
      }
    }
  };
  gatherConnectors(page.shapes, []);

  if (allConnectors.length === 0) return result;

  const obstacleEntries: Array<{ id: number; box: Rect2D }> = [];
  collectObstacleBoxes(doc, page.shapes, layerMap, forPrint, [], obstacleEntries);

  const connectedTargetsBySheet = new Map<number, Set<number>>();
  for (const conn of page.connects) {
    let targets = connectedTargetsBySheet.get(conn.fromSheet);
    if (!targets) {
      targets = new Set<number>();
      connectedTargetsBySheet.set(conn.fromSheet, targets);
    }
    targets.add(conn.toSheet);
  }

  const pageJumpCode = Math.round(readPageNum(page, 'LineJumpCode', 0));
  const pageJumpStyle = Math.round(readPageNum(page, 'LineJumpStyle', 1));
  const orderedInfos: ResolvedConnectorInfo[] = [];

  // Pass 1: Route all connectors (honoring stored orthogonal User.RouteWaypoints).
  for (const entry of allConnectors) {
    const endpoints = resolveConnectorEndpoints(doc, entry.shape, entry.chain);
    if (!endpoints) continue;

    const style = resolveConnectorRouteStyle(doc, entry.shape);
    const storedLocal = style === 'orthogonal' ? readStoredWaypoints(entry.shape) : null;
    const stored =
      storedLocal && entry.chain.length > 1
        ? (() => {
            const parentMatrix = getShapeLocalToPageMatrix(entry.chain.slice(0, -1), doc);
            return storedLocal.map((pt) => applyMatrix(parentMatrix, pt));
          })()
        : storedLocal;

    let waypoints: Point2D[];
    if (stored) {
      waypoints = reanchorOrthogonalWaypoints(stored, endpoints.begin, endpoints.end);
    } else {
      const excluded = connectedTargetsBySheet.get(entry.shape.id);
      const obstacles = obstacleEntries
        .filter((obs) => !excluded?.has(obs.id) && obs.id !== entry.shape.id)
        .map((obs) => obs.box);

      waypoints = routeConnector(endpoints.begin, endpoints.end, {
        style,
        obstacles,
        padding: 0.2,
      });
    }

    const roundingIn = Math.max(0, readShapeNum(doc, entry.shape, 'Rounding', 0));
    const shapeJumpCode = Math.round(readShapeNum(doc, entry.shape, 'ConLineJumpCode', pageJumpCode));
    const shapeJumpStyleNum = Math.round(
      readShapeNum(doc, entry.shape, 'ConLineJumpStyle', pageJumpStyle),
    );
    const jumpStyle: 'arc' | 'gap' = shapeJumpStyleNum === 2 ? 'gap' : 'arc';

    const info: ResolvedConnectorInfo = {
      shape: entry.shape,
      chain: entry.chain,
      style,
      waypoints,
      cornerRadius: style === 'curved' ? 0 : roundingIn,
      jumpCode: shapeJumpCode,
      jumpStyle,
      jumps: [],
      beginArrow: Math.round(readShapeNum(doc, entry.shape, 'BeginArrow', 0)),
      endArrow: Math.round(readShapeNum(doc, entry.shape, 'EndArrow', 0)),
      beginArrowSize: Math.round(readShapeNum(doc, entry.shape, 'BeginArrowSize', 2)),
      endArrowSize: Math.round(readShapeNum(doc, entry.shape, 'EndArrowSize', 2)),
    };

    orderedInfos.push(info);
    result.set(entry.shape.id, info);
  }

  // Pass 2: Detect line jumps so horizontal orthogonal segments jump cleanly
  // over crossing vertical segments regardless of z-order (ConLineJumpCode=1 disables).
  for (const info of orderedInfos) {
    if (info.style !== 'orthogonal' || info.jumpCode === 1) continue;
    const otherPaths = orderedInfos
      .filter((other) => other !== info && other.style !== 'curved')
      .map((other) => other.waypoints);
    if (otherPaths.length === 0) continue;

    info.jumps = detectLineJumps(info.waypoints, otherPaths, 0.075).filter(
      (jp) => jp.orientation === 'horizontal',
    );
  }

  return result;
}

function getArrowScale(sizeCode: number): number {
  switch (sizeCode) {
    case 0:
      return 0.6;
    case 1:
      return 0.8;
    case 2:
      return 1.0;
    case 3:
      return 1.3;
    case 4:
      return 1.7;
    default:
      return 1.0;
  }
}

function getOrRegisterArrowMarker(
  registry: MarkerRegistry,
  arrowType: number,
  sizeCode: number,
  color: string,
  position: 'start' | 'end',
): string | null {
  if (arrowType <= 0 || color === 'none') return null;

  const colorSlug = color.replace(/[^a-zA-Z0-9]/g, '');
  const key = `${position}-${arrowType}-${sizeCode}-${colorSlug}`;
  const existing = registry.ids.get(key);
  if (existing) return existing;

  const id = `ov-arrow-${key}`;
  const scale = getArrowScale(sizeCode);
  const w = 8 * scale;
  const h = 6 * scale;
  const halfH = h * 0.5;

  let body: string;
  let refX: number;
  const refY = halfH;

  if (position === 'end') {
    if (arrowType === 1) {
      // Open chevron arrow
      refX = w - 0.5 * scale;
      body = `<path d="M 0 0 L ${fmt(w)} ${fmt(halfH)} L 0 ${fmt(h)}" fill="none" stroke="${escapeXml(color)}" stroke-width="${fmt(1.1 * scale)}" stroke-linejoin="round" />`;
    } else if (arrowType === 6 || arrowType === 7 || arrowType === 8 || arrowType === 9) {
      // Perpendicular bar / tee
      refX = w * 0.5;
      body = `<line x1="${fmt(w * 0.5)}" y1="0" x2="${fmt(w * 0.5)}" y2="${fmt(h)}" stroke="${escapeXml(color)}" stroke-width="${fmt(1.2 * scale)}" />`;
    } else if (arrowType === 10 || arrowType === 11 || arrowType === 12) {
      // Circle dot
      const r = halfH * 0.85;
      refX = halfH;
      const fill = arrowType === 10 ? color : '#FFFFFF';
      body = `<circle cx="${fmt(halfH)}" cy="${fmt(halfH)}" r="${fmt(r)}" fill="${escapeXml(fill)}" stroke="${escapeXml(color)}" stroke-width="${fmt(0.9 * scale)}" />`;
    } else if (arrowType === 19 || arrowType === 20) {
      // Diamond
      refX = w;
      const fill = arrowType === 19 ? color : '#FFFFFF';
      body = `<path d="M 0 ${fmt(halfH)} L ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(halfH)} L ${fmt(w * 0.5)} ${fmt(h)} Z" fill="${escapeXml(fill)}" stroke="${escapeXml(color)}" stroke-width="${fmt(0.8 * scale)}" />`;
    } else {
      // Filled triangle (Visio default arrows 2, 3, 4, 5, 13, 14, 16, ...)
      refX = w;
      body = `<path d="M 0 0 L ${fmt(w)} ${fmt(halfH)} L 0 ${fmt(h)} Z" fill="${escapeXml(color)}" />`;
    }
  } else {
    if (arrowType === 1) {
      refX = 0.5 * scale;
      body = `<path d="M ${fmt(w)} 0 L 0 ${fmt(halfH)} L ${fmt(w)} ${fmt(h)}" fill="none" stroke="${escapeXml(color)}" stroke-width="${fmt(1.1 * scale)}" stroke-linejoin="round" />`;
    } else if (arrowType === 6 || arrowType === 7 || arrowType === 8 || arrowType === 9) {
      refX = w * 0.5;
      body = `<line x1="${fmt(w * 0.5)}" y1="0" x2="${fmt(w * 0.5)}" y2="${fmt(h)}" stroke="${escapeXml(color)}" stroke-width="${fmt(1.2 * scale)}" />`;
    } else if (arrowType === 10 || arrowType === 11 || arrowType === 12) {
      const r = halfH * 0.85;
      refX = halfH;
      const fill = arrowType === 10 ? color : '#FFFFFF';
      body = `<circle cx="${fmt(halfH)}" cy="${fmt(halfH)}" r="${fmt(r)}" fill="${escapeXml(fill)}" stroke="${escapeXml(color)}" stroke-width="${fmt(0.9 * scale)}" />`;
    } else if (arrowType === 19 || arrowType === 20) {
      refX = 0;
      const fill = arrowType === 19 ? color : '#FFFFFF';
      body = `<path d="M 0 ${fmt(halfH)} L ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(halfH)} L ${fmt(w * 0.5)} ${fmt(h)} Z" fill="${escapeXml(fill)}" stroke="${escapeXml(color)}" stroke-width="${fmt(0.8 * scale)}" />`;
    } else {
      refX = 0;
      body = `<path d="M ${fmt(w)} 0 L 0 ${fmt(halfH)} L ${fmt(w)} ${fmt(h)} Z" fill="${escapeXml(color)}" />`;
    }
  }

  registry.ids.set(key, id);
  registry.defs.push(
    `<marker id="${escapeXml(id)}" viewBox="0 0 ${fmt(w)} ${fmt(h)}" refX="${fmt(refX)}" refY="${fmt(refY)}" markerWidth="${fmt(w)}" markerHeight="${fmt(h)}" markerUnits="strokeWidth" orient="auto">${body}</marker>`,
  );
  return id;
}

function getFirstActiveRow(section: VSection | undefined): VRow | undefined {
  if (!section) return undefined;
  const active = section.rows
    .map((row, pos) => ({
      row,
      pos,
      idx: typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : pos,
    }))
    .filter((entry) => !entry.row.del)
    .sort((a, b) => (a.idx !== b.idx ? a.idx - b.idx : a.pos - b.pos));
  return active[0]?.row;
}

function resolveFieldRunText(
  doc: VDocument,
  shape: VShape,
  effectiveSections: Record<string, { section: VSection }>,
  fldIndex: number,
): string {
  const propSec =
    effectiveSections.Property?.section ??
    Object.values(effectiveSections).find((entry) => entry.section.name === 'Property')?.section;
  const fieldSec =
    effectiveSections.Field?.section ??
    Object.values(effectiveSections).find((entry) => entry.section.name === 'Field')?.section;
  const rowCandidate = fieldSec
    ? (fieldSec.rows.find((r) => !r.del && r.index === fldIndex) ?? fieldSec.rows[fldIndex])
    : undefined;
  const activeFieldRow = rowCandidate && !rowCandidate.del ? rowCandidate : undefined;

  const valCell = resolveShapeCell(doc, shape, 'Value', 'Field', fldIndex)?.cell ?? activeFieldRow?.cells.Value;
  const fmtCell = resolveShapeCell(doc, shape, 'Format', 'Field', fldIndex)?.cell ?? activeFieldRow?.cells.Format;
  const typeCell = resolveShapeCell(doc, shape, 'Type', 'Field', fldIndex)?.cell ?? activeFieldRow?.cells.Type;

  const formatPicture = fmtCell?.value;
  const fieldTypeNum =
    typeof typeCell?.numericValue === 'number' && Number.isFinite(typeCell.numericValue)
      ? typeCell.numericValue
      : typeCell?.value !== undefined &&
          typeCell.value.trim() !== '' &&
          Number.isFinite(Number(typeCell.value))
        ? Number(typeCell.value)
        : undefined;

  const resolvePropRef = (formula: string | undefined): { value: string; unit?: string } | null => {
    const propMatch = /Prop\.([A-Za-z0-9_]+)/i.exec(formula ?? '');
    if (!propMatch || !propSec) return null;
    const lower = propMatch[1].toLowerCase();
    const propRow = propSec.rows.find(
      (r) => !r.del && (r.name?.toLowerCase() === lower || r.cells.Label?.value?.toLowerCase() === lower),
    );
    if (!propRow?.cells.Value?.value) return null;
    return { value: propRow.cells.Value.value, unit: propRow.cells.Value.unit };
  };

  if (valCell) {
    const propVal = resolvePropRef(valCell.formula);
    if (propVal) {
      return formatVisioFieldValue(propVal.value, formatPicture, fieldTypeNum, propVal.unit ?? valCell.unit);
    }
    if (valCell.value) {
      return formatVisioFieldValue(valCell.value, formatPicture, fieldTypeNum, valCell.unit);
    }
  }

  if (propSec) {
    const propRow =
      propSec.rows[fldIndex] ?? propSec.rows.find((r) => !r.del && r.index === fldIndex + 1);
    if (propRow && !propRow.del && propRow.cells.Value?.value) {
      return formatVisioFieldValue(
        propRow.cells.Value.value,
        formatPicture,
        fieldTypeNum,
        propRow.cells.Value.unit,
      );
    }
  }

  return '';
}

interface PdfResolvedTextBkgnd {
  color: string;
  opacity: number;
}

function normalizePdfOpacityFromTrans(rawTrans: number): number {
  if (!Number.isFinite(rawTrans) || rawTrans <= 0) return 1;
  const normalized = rawTrans > 1 ? Math.min(1, rawTrans / 100) : Math.min(1, rawTrans);
  return Math.max(0, 1 - normalized);
}

function resolveTextBkgndColor(
  doc: VDocument,
  shape: VShape,
  defaultTextBkgnd?: string,
): PdfResolvedTextBkgnd | null {
  const bkgndResolved = resolveShapeCell(doc, shape, 'TextBkgnd');
  if (!bkgndResolved || bkgndResolved.origin === 'default') {
    return defaultTextBkgnd ? { color: defaultTextBkgnd, opacity: 1 } : null;
  }

  const raw = bkgndResolved.cell.value?.trim() ?? '';
  if (!raw || raw === '0') return null;
  const lower = raw.toLowerCase();
  if (lower === 'none' || lower === 'transparent') return null;
  if (lower === 'themed' || lower === 'inh') {
    return defaultTextBkgnd ? { color: defaultTextBkgnd, opacity: 1 } : null;
  }

  let color: string | null = null;
  if (/^\d+$/.test(raw)) {
    const idx = Number(raw);
    if (idx <= 0) return null;
    const entry = doc.colors[idx - 1] ?? VISIO_STANDARD_COLORS[idx - 1];
    if (entry && entry.toLowerCase() !== 'themed') {
      color = resolveColor(doc, entry, entry);
    }
  } else {
    const parsed = resolveColor(doc, raw, '');
    if (parsed) color = parsed;
  }

  if (!color || color === 'none') return null;

  const transRaw = readShapeNum(doc, shape, 'TextBkgndTrans', 0);
  const opacity = normalizePdfOpacityFromTrans(transRaw);
  if (opacity <= 0.001) return null;

  return { color, opacity };
}

function isStackedTextShape(doc: VDocument, shape: VShape): boolean {
  return (
    resolveShapeCell(doc, shape, 'Value', 'User', 'TextDirection')?.cell.value?.trim().toLowerCase() ===
    'stacked'
  );
}

function hasExplicitTxtPin(doc: VDocument, shape: VShape): boolean {
  const txtPinX = resolveShapeCell(doc, shape, 'TxtPinX');
  const txtPinY = resolveShapeCell(doc, shape, 'TxtPinY');
  return (
    (txtPinX !== undefined && txtPinX.origin !== 'default') ||
    (txtPinY !== undefined && txtPinY.origin !== 'default')
  );
}

interface PdfCharRunStyle {
  fontFamily: string;
  fontSizePx: number;
  color: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  smallCaps: boolean;
  textCase: number;
}

interface PdfParaLayoutStyle {
  horzAlign: number;
  spLineRaw: number;
  spBeforePx: number;
  spAfterPx: number;
  indLeftPx: number;
  indRightPx: number;
}

interface PdfLaidOutSpan {
  text: string;
  style: PdfCharRunStyle;
}

interface PdfLaidOutLine {
  spans: PdfLaidOutSpan[];
  lineWidthPx: number;
  lineHeightPx: number;
  horzAlign: number;
  indLeftPx: number;
  indRightPx: number;
  yOffsetPx: number;
}

interface PdfRichTextLayout {
  lines: PdfLaidOutLine[];
  totalHeightPx: number;
  boxW: number;
  boxH: number;
  marginLeft: number;
  marginRight: number;
  marginTop: number;
  marginBottom: number;
  vertAlign: number;
}

function findPdfSectionRowByIndex(
  section: VSection | undefined,
  targetIdx: number,
): VRow | undefined {
  if (!section) return undefined;
  const exact = section.rows.find((r) => !r.del && r.index === targetIdx);
  if (exact) return exact;
  const byPos = section.rows[targetIdx];
  if (byPos && !byPos.del) return byPos;
  return getFirstActiveRow(section);
}

function getEffectivePdfRowCell(
  doc: VDocument,
  shape: VShape,
  sectionName: 'Character' | 'Paragraph',
  rowIndex: number,
  cellName: string,
  row: VRow | undefined,
  fallbackRow: VRow | undefined,
): VCell | undefined {
  const resolved = resolveShapeCell(doc, shape, cellName, sectionName, rowIndex);
  if (resolved && resolved.origin !== 'default') return resolved.cell;
  if (row?.cells[cellName]) return row.cells[cellName];
  if (rowIndex !== 0) {
    const baseResolved = resolveShapeCell(doc, shape, cellName, sectionName, 0);
    if (baseResolved && baseResolved.origin !== 'default') return baseResolved.cell;
    if (fallbackRow?.cells[cellName]) return fallbackRow.cells[cellName];
  }
  return resolved?.cell;
}

function resolvePdfCharStyle(
  doc: VDocument,
  shape: VShape,
  charSec: VSection | undefined,
  charIdx: number,
  dpi: number,
): PdfCharRunStyle {
  const baseRow = getFirstActiveRow(charSec);
  const row = findPdfSectionRowByIndex(charSec, charIdx);

  const fontCell = getEffectivePdfRowCell(doc, shape, 'Character', charIdx, 'Font', row, baseRow);
  const fontFamily = resolveVisioFontFamily(doc, fontCell);

  const sizeCell = getEffectivePdfRowCell(doc, shape, 'Character', charIdx, 'Size', row, baseRow);
  const rawSize = readCellRawNumber(sizeCell, 10 / PT_PER_IN);
  const fontSizeIn = rawSize > 0 ? rawSize : 10 / PT_PER_IN;
  const fontSizePx = Math.max(4, fontSizeIn * dpi);

  const colorCell = getEffectivePdfRowCell(doc, shape, 'Character', charIdx, 'Color', row, baseRow);
  const resolvedColor = resolveColor(doc, colorCell?.value, '#1E293B');
  const color = resolvedColor === 'none' ? '#1E293B' : resolvedColor;

  const styleCell = getEffectivePdfRowCell(doc, shape, 'Character', charIdx, 'Style', row, baseRow);
  const styleBits = Math.round(readCellRawNumber(styleCell, 0));

  const caseCell = getEffectivePdfRowCell(doc, shape, 'Character', charIdx, 'Case', row, baseRow);
  const textCase = Math.round(readCellRawNumber(caseCell, 0));

  return {
    fontFamily,
    fontSizePx,
    color,
    bold: (styleBits & 1) !== 0,
    italic: (styleBits & 2) !== 0,
    underline: (styleBits & 4) !== 0,
    smallCaps: (styleBits & 8) !== 0,
    textCase,
  };
}

function resolvePdfParaStyle(
  doc: VDocument,
  shape: VShape,
  paraSec: VSection | undefined,
  paraIdx: number,
  dpi: number,
): PdfParaLayoutStyle {
  const baseRow = getFirstActiveRow(paraSec);
  const row = findPdfSectionRowByIndex(paraSec, paraIdx);

  const horzCell = getEffectivePdfRowCell(doc, shape, 'Paragraph', paraIdx, 'HorzAlign', row, baseRow);
  const horzAlign = Math.round(readCellRawNumber(horzCell, 1));

  const spLineCell = getEffectivePdfRowCell(doc, shape, 'Paragraph', paraIdx, 'SpLine', row, baseRow);
  const spLineRaw = readCellRawNumber(spLineCell, -1.2);

  const spBeforeCell = getEffectivePdfRowCell(doc, shape, 'Paragraph', paraIdx, 'SpBefore', row, baseRow);
  const spBeforePx = Math.max(0, readCellRawNumber(spBeforeCell, 0)) * dpi;

  const spAfterCell = getEffectivePdfRowCell(doc, shape, 'Paragraph', paraIdx, 'SpAfter', row, baseRow);
  const spAfterPx = Math.max(0, readCellRawNumber(spAfterCell, 0)) * dpi;

  const indLeftCell = getEffectivePdfRowCell(doc, shape, 'Paragraph', paraIdx, 'IndLeft', row, baseRow);
  const indLeftPx = Math.max(0, readCellRawNumber(indLeftCell, 0)) * dpi;

  const indRightCell = getEffectivePdfRowCell(doc, shape, 'Paragraph', paraIdx, 'IndRight', row, baseRow);
  const indRightPx = Math.max(0, readCellRawNumber(indRightCell, 0)) * dpi;

  return { horzAlign, spLineRaw, spBeforePx, spAfterPx, indLeftPx, indRightPx };
}

function applyPdfTextCase(text: string, textCase: number): string {
  if (textCase === 1) return text.toUpperCase();
  if (textCase === 2) return text.toLowerCase();
  return text;
}

function estimatePdfSpanWidthPx(
  text: string,
  fontSizePx: number,
  bold: boolean,
  fontFamily?: string,
): number {
  const isCalibri = fontFamily ? /\bcalibri\b/i.test(fontFamily) : false;
  const factor = isCalibri ? (bold ? 0.55 : 0.49) : bold ? 0.62 : 0.56;
  const spaceFactor = 0.28;
  let w = 0;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (ch === ' ') {
      w += fontSizePx * spaceFactor;
    } else if (ch === '\t') {
      w += fontSizePx * spaceFactor * 4;
    } else if (
      ch === 'i' ||
      ch === 'l' ||
      ch === 'I' ||
      ch === '.' ||
      ch === ',' ||
      ch === ':' ||
      ch === ';' ||
      ch === '!' ||
      ch === '|' ||
      ch === 'j' ||
      ch === 'f' ||
      ch === 't'
    ) {
      w += fontSizePx * (factor * 0.55);
    } else if (ch === 'm' || ch === 'M' || ch === 'w' || ch === 'W') {
      w += fontSizePx * (factor * 1.45);
    } else if (ch >= 'A' && ch <= 'Z') {
      w += fontSizePx * (factor * 1.14);
    } else {
      w += fontSizePx * factor;
    }
  }
  return w;
}

function buildExpandedShapeRuns(
  doc: VDocument,
  shape: VShape,
  effectiveSections: Record<string, { section: VSection }>,
): Array<{ text: string; cp: number; pp: number }> | null {
  const rawRuns =
    shape.text && shape.text.length > 0 ? shape.text : findMasterShape(doc, shape)?.text;
  if (!rawRuns || rawRuns.length === 0) return null;

  const expanded: Array<{ text: string; cp: number; pp: number }> = [];
  let activeCp = 0;
  let activePp = 0;
  for (const run of rawRuns) {
    if (run.cp !== undefined) activeCp = run.cp;
    if (run.pp !== undefined) activePp = run.pp;
    let runText = run.text;
    if (run.fld !== undefined) {
      const resolved = resolveFieldRunText(doc, shape, effectiveSections, run.fld);
      if (resolved) {
        runText = resolved;
      } else {
        const direct = resolveShapeCell(doc, shape, 'Value', 'Field', run.fld)?.cell.value;
        if (direct !== undefined && direct !== '') runText = direct;
      }
    }
    if (runText.length > 0) {
      expanded.push({ text: runText, cp: activeCp, pp: activePp });
    }
  }

  if (expanded.length === 0) return null;

  // Trim at most ONE trailing paragraph terminator from the final non-empty run
  const lastIdx = expanded.length - 1;
  expanded[lastIdx] = {
    ...expanded[lastIdx],
    text: expanded[lastIdx].text.replace(/\r?\n$/, ''),
  };

  if (expanded.every((r) => r.text.length === 0)) return null;
  return expanded;
}

export function trimTrailingWhitespaceSpans<T extends { text: string }>(
  spans: readonly T[],
): T[] {
  const result = spans.map((sp) => ({ ...sp }));
  while (result.length > 0) {
    const last = result[result.length - 1];
    const trimmed = last.text.replace(/[ \t]+$/, '');
    if (trimmed.length === 0) {
      result.pop();
      continue;
    }
    if (trimmed !== last.text) {
      last.text = trimmed;
    }
    break;
  }
  return result;
}

export function buildShapeTextLayout(
  doc: VDocument,
  shape: VShape,
  boxW: number,
  boxH: number,
  dpi: number,
): PdfRichTextLayout | null {
  if (readShapeBool(doc, shape, 'HideText', false)) return null;
  const effectiveSections = resolveEffectiveSections(doc, shape);
  const expanded = buildExpandedShapeRuns(doc, shape, effectiveSections);
  if (!expanded) return null;

  const charSec =
    effectiveSections.Character?.section ??
    Object.values(effectiveSections).find((e) => e.section.name === 'Character')?.section;
  const paraSec =
    effectiveSections.Paragraph?.section ??
    Object.values(effectiveSections).find((e) => e.section.name === 'Paragraph')?.section;

  const charCache = new Map<number, PdfCharRunStyle>();
  const getCharStyle = (cp: number): PdfCharRunStyle => {
    let s = charCache.get(cp);
    if (!s) {
      s = resolvePdfCharStyle(doc, shape, charSec, cp, dpi);
      charCache.set(cp, s);
    }
    return s;
  };

  const paraCache = new Map<number, PdfParaLayoutStyle>();
  const getParaStyle = (pp: number): PdfParaLayoutStyle => {
    let s = paraCache.get(pp);
    if (!s) {
      s = resolvePdfParaStyle(doc, shape, paraSec, pp, dpi);
      paraCache.set(pp, s);
    }
    return s;
  };

  const marginLeft = readShapeNum(doc, shape, 'LeftMargin', 4 / PT_PER_IN) * dpi;
  const marginRight = readShapeNum(doc, shape, 'RightMargin', 4 / PT_PER_IN) * dpi;
  const marginTop = readShapeNum(doc, shape, 'TopMargin', 4 / PT_PER_IN) * dpi;
  const marginBottom = readShapeNum(doc, shape, 'BottomMargin', 4 / PT_PER_IN) * dpi;
  const vertAlign = Math.round(readShapeNum(doc, shape, 'VerticalAlign', 1));

  const paragraphs: Array<{ pp: number; spans: PdfLaidOutSpan[] }> = [
    { pp: expanded[0].pp, spans: [] },
  ];
  for (const run of expanded) {
    if (!run.text) continue;
    const style = getCharStyle(run.cp);
    const segments = run.text.split(/\r?\n/);
    for (let i = 0; i < segments.length; i += 1) {
      if (i > 0) {
        paragraphs.push({ pp: run.pp, spans: [] });
      }
      const curPara = paragraphs[paragraphs.length - 1];
      if (curPara.spans.length === 0) {
        curPara.pp = run.pp;
      }
      const seg = segments[i];
      if (seg.length > 0) {
        curPara.spans.push({
          text: applyPdfTextCase(seg, style.textCase),
          style,
        });
      }
    }
  }

  const isStacked = isStackedTextShape(doc, shape);
  const lines: PdfLaidOutLine[] = [];
  let cursorY = 0;

  for (let pIdx = 0; pIdx < paragraphs.length; pIdx += 1) {
    const para = paragraphs[pIdx];
    const pStyle = getParaStyle(para.pp);
    const availW = Math.max(8, boxW - marginLeft - marginRight - pStyle.indLeftPx - pStyle.indRightPx);

    if (pIdx > 0 && pStyle.spBeforePx > 0) {
      cursorY += pStyle.spBeforePx;
    }

    const pushLine = (
      lineSpans: PdfLaidOutSpan[],
      overrideHorzAlign?: number,
      stackedScale = false,
    ): void => {
      const merged: PdfLaidOutSpan[] = [];
      for (const sp of lineSpans) {
        if (!sp.text) continue;
        const prev = merged[merged.length - 1];
        if (prev && prev.style === sp.style) {
          prev.text += sp.text;
        } else {
          merged.push({ text: sp.text, style: sp.style });
        }
      }
      const lineWidthPx = merged.reduce(
        (sum, sp) =>
          sum +
          estimatePdfSpanWidthPx(
            sp.text,
            sp.style.fontSizePx,
            sp.style.bold,
            sp.style.fontFamily,
          ),
        0,
      );
      const maxFontSizePx = merged.reduce(
        (max, sp) => Math.max(max, sp.style.fontSizePx),
        getCharStyle(0).fontSizePx,
      );
      const lineHeightPx =
        pStyle.spLineRaw > 0
          ? pStyle.spLineRaw * dpi
          : maxFontSizePx *
            (stackedScale
              ? pStyle.spLineRaw < 0
                ? Math.min(Math.abs(pStyle.spLineRaw), 1.15)
                : 1.08
              : pStyle.spLineRaw < 0
                ? Math.abs(pStyle.spLineRaw)
                : 1.2);
      lines.push({
        spans: merged,
        lineWidthPx,
        lineHeightPx,
        horzAlign: overrideHorzAlign ?? pStyle.horzAlign,
        indLeftPx: stackedScale ? 0 : pStyle.indLeftPx,
        indRightPx: stackedScale ? 0 : pStyle.indRightPx,
        yOffsetPx: cursorY + lineHeightPx * 0.5,
      });
      cursorY += lineHeightPx;
    };

    if (para.spans.length === 0) {
      pushLine([], isStacked ? 1 : undefined, isStacked);
    } else if (isStacked) {
      let emittedChar = false;
      for (const span of para.spans) {
        for (const ch of Array.from(span.text)) {
          if (ch === '\r' || ch === '\n') continue;
          emittedChar = true;
          if (ch === ' ' || ch === '\t') {
            const gapH = span.style.fontSizePx * 0.6;
            lines.push({
              spans: [],
              lineWidthPx: 0,
              lineHeightPx: gapH,
              horzAlign: 1,
              indLeftPx: 0,
              indRightPx: 0,
              yOffsetPx: cursorY + gapH * 0.5,
            });
            cursorY += gapH;
          } else {
            pushLine([{ text: ch, style: span.style }], 1, true);
          }
        }
      }
      if (!emittedChar) {
        pushLine([], 1, true);
      }
    } else {
      let currentSpans: PdfLaidOutSpan[] = [];
      let currentW = 0;
      let hasWrappedInPara = false;
      const wrapTolerancePx = 1.5 * (dpi / DEFAULT_DPI);

      for (const span of para.spans) {
        // Tokenize preserving exact runs of whitespace (NEVER collapse multiple spaces)
        const tokens = span.text.match(/(\s+|\S+)/g) ?? [];
        for (const token of tokens) {
          const tokenW = estimatePdfSpanWidthPx(
            token,
            span.style.fontSizePx,
            span.style.bold,
            span.style.fontFamily,
          );
          const isSpace = /^\s+$/.test(token);

          // Skip leading whitespace on wrapped continuation lines only
          if (currentSpans.length === 0 && hasWrappedInPara && isSpace) {
            continue;
          }

          if (currentSpans.length > 0 && currentW + tokenW > availW + wrapTolerancePx) {
            const flushed = trimTrailingWhitespaceSpans(currentSpans);
            if (flushed.length > 0) {
              pushLine(flushed);
            }
            currentSpans = [];
            currentW = 0;
            hasWrappedInPara = true;
            if (isSpace) {
              continue;
            }
          }

          if (!isSpace && tokenW > availW + wrapTolerancePx) {
            if (currentSpans.length > 0) {
              const flushed = trimTrailingWhitespaceSpans(currentSpans);
              if (flushed.length > 0) {
                pushLine(flushed);
              }
              currentSpans = [];
              currentW = 0;
              hasWrappedInPara = true;
            }
            let chunk = '';
            let chunkW = 0;
            for (const ch of Array.from(token)) {
              const chW = estimatePdfSpanWidthPx(
                ch,
                span.style.fontSizePx,
                span.style.bold,
                span.style.fontFamily,
              );
              if (chunk.length > 0 && chunkW + chW > availW + wrapTolerancePx) {
                pushLine([{ text: chunk, style: span.style }]);
                hasWrappedInPara = true;
                chunk = ch;
                chunkW = chW;
              } else {
                chunk += ch;
                chunkW += chW;
              }
            }
            if (chunk.length > 0) {
              currentSpans.push({ text: chunk, style: span.style });
              currentW = chunkW;
            }
            continue;
          }

          currentSpans.push({ text: token, style: span.style });
          currentW += tokenW;
        }
      }

      if (currentSpans.length > 0) {
        const finalSpans = hasWrappedInPara
          ? trimTrailingWhitespaceSpans(currentSpans)
          : currentSpans;
        if (finalSpans.length > 0) {
          pushLine(finalSpans);
        }
      }
    }

    if (pIdx < paragraphs.length - 1 && pStyle.spAfterPx > 0) {
      cursorY += pStyle.spAfterPx;
    }
  }

  return {
    lines,
    totalHeightPx: cursorY,
    boxW,
    boxH,
    marginLeft,
    marginRight,
    marginTop,
    marginBottom,
    vertAlign,
  };
}

function resolveTextProps(doc: VDocument, shape: VShape): ResolvedTextProps | null {
  if (readShapeBool(doc, shape, 'HideText', false)) return null;
  const effectiveSections = resolveEffectiveSections(doc, shape);
  const expanded = buildExpandedShapeRuns(doc, shape, effectiveSections);
  if (!expanded) return null;

  const text = expanded.map((r) => r.text).join('');
  if (text.length === 0) return null;

  const charRow = getFirstActiveRow(effectiveSections.Character?.section);
  const paraRow = getFirstActiveRow(effectiveSections.Paragraph?.section);

  const charRowIndex = charRow?.index ?? 0;
  const paraRowIndex = paraRow?.index ?? 0;

  const fontCell =
    resolveShapeCell(doc, shape, 'Font', 'Character', charRowIndex)?.cell ?? charRow?.cells.Font;
  const fontFamily = resolveVisioFontFamily(doc, fontCell);

  const rawFontSize = readCellRawNumber(
    resolveShapeCell(doc, shape, 'Size', 'Character', charRowIndex)?.cell ?? charRow?.cells.Size,
    10 / PT_PER_IN,
  );
  const fontSizeIn = rawFontSize > 0 ? rawFontSize : 10 / PT_PER_IN;

  const rawColor =
    resolveShapeCell(doc, shape, 'Color', 'Character', charRowIndex)?.cell?.value ??
    charRow?.cells.Color?.value;
  const color = resolveColor(doc, rawColor, '#1E293B');

  const styleBits = Math.round(
    readCellRawNumber(
      resolveShapeCell(doc, shape, 'Style', 'Character', charRowIndex)?.cell ?? charRow?.cells.Style,
      0,
    ),
  );
  const bold = (styleBits & 1) !== 0;
  const italic = (styleBits & 2) !== 0;
  const underline = (styleBits & 4) !== 0;

  const horzNum = Math.round(
    readCellRawNumber(
      resolveShapeCell(doc, shape, 'HorzAlign', 'Paragraph', paraRowIndex)?.cell ??
        paraRow?.cells.HorzAlign,
      1,
    ),
  );
  const horzAlign: 'left' | 'center' | 'right' =
    horzNum === 0 ? 'left' : horzNum === 2 ? 'right' : 'center';

  const vertNum = Math.round(readShapeNum(doc, shape, 'VerticalAlign', 1));
  const vertAlign: 'top' | 'middle' | 'bottom' =
    vertNum === 0 ? 'top' : vertNum === 2 ? 'bottom' : 'middle';

  const stacked = isStackedTextShape(doc, shape);
  const rawLines = text.split(/\r?\n/);
  const lines = stacked
    ? rawLines.flatMap((ln) => Array.from(ln).filter((ch) => ch !== '\r' && ch !== '\n'))
    : rawLines;

  return {
    text,
    lines: lines.length > 0 ? lines : rawLines,
    fontFamily,
    fontSizeIn,
    color: color === 'none' ? '#1E293B' : color,
    bold,
    italic,
    underline,
    horzAlign: stacked ? 'center' : horzAlign,
    vertAlign,
  };
}

function computeConnectorMidpoint(points: readonly Point2D[], style: RouteStyle): Point2D {
  if (points.length === 0) return { x: 0, y: 0 };
  if (points.length === 1) return points[0];

  if (style === 'curved' && points.length >= 4) {
    // Cubic Bezier midpoint at t = 0.5
    const [p0, p1, p2, p3] = points;
    return {
      x: 0.125 * p0.x + 0.375 * p1.x + 0.375 * p2.x + 0.125 * p3.x,
      y: 0.125 * p0.y + 0.375 * p1.y + 0.375 * p2.y + 0.125 * p3.y,
    };
  }

  let totalLen = 0;
  for (let i = 0; i < points.length - 1; i += 1) {
    totalLen += Math.hypot(points[i + 1].x - points[i].x, points[i + 1].y - points[i].y);
  }
  const half = totalLen * 0.5;
  let acc = 0;
  for (let i = 0; i < points.length - 1; i += 1) {
    const a = points[i];
    const b = points[i + 1];
    const segLen = Math.hypot(b.x - a.x, b.y - a.y);
    if (acc + segLen >= half && segLen > EPS) {
      const t = (half - acc) / segLen;
      return { x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t };
    }
    acc += segLen;
  }
  return points[points.length - 1];
}

function computeShapeTextBoxInPage(
  doc: VDocument,
  shape: VShape,
  chain: readonly VShape[],
  connectorInfo?: ResolvedConnectorInfo,
): { centerPage: Point2D; txtWidth: number; txtHeight: number; angleRad: number; isMidpointAnchor: boolean } {
  const { width, height } = getShapeTransformParams(shape, doc);
  const useMidpointAnchor = Boolean(connectorInfo) && !hasExplicitTxtPin(doc, shape);
  const defaultTxtW = connectorInfo ? Math.max(1.5, Math.abs(width)) : width;
  const defaultTxtH = connectorInfo ? Math.max(0.35, Math.abs(height)) : height;
  const txtWidth = Math.max(0.05, Math.abs(readNonDefaultShapeNum(doc, shape, 'TxtWidth', defaultTxtW)));
  const txtHeight = Math.max(0.05, Math.abs(readNonDefaultShapeNum(doc, shape, 'TxtHeight', defaultTxtH)));
  const txtAngle = readNonDefaultShapeNum(doc, shape, 'TxtAngle', 0);

  if (useMidpointAnchor && connectorInfo) {
    return {
      centerPage: computeConnectorMidpoint(connectorInfo.waypoints, connectorInfo.style),
      txtWidth,
      txtHeight,
      angleRad: txtAngle,
      isMidpointAnchor: true,
    };
  }

  const txtPinX = readNonDefaultShapeNum(doc, shape, 'TxtPinX', width * 0.5);
  const txtPinY = readNonDefaultShapeNum(doc, shape, 'TxtPinY', height * 0.5);
  const txtLocPinX = readNonDefaultShapeNum(doc, shape, 'TxtLocPinX', txtWidth * 0.5);
  const txtLocPinY = readNonDefaultShapeNum(doc, shape, 'TxtLocPinY', txtHeight * 0.5);

  const offX = txtWidth * 0.5 - txtLocPinX;
  const offY = txtHeight * 0.5 - txtLocPinY;
  const cosA = Math.cos(txtAngle);
  const sinA = Math.sin(txtAngle);
  const localCenterX = txtPinX + offX * cosA - offY * sinA;
  const localCenterY = txtPinY + offX * sinA + offY * cosA;

  const matrix = getShapeLocalToPageMatrix(chain, doc);
  const centerPage = applyMatrix(matrix, { x: localCenterX, y: localCenterY });

  const rotAxis = applyMatrix(matrix, { x: localCenterX + 1, y: localCenterY });
  const det = matrix.a * matrix.d - matrix.b * matrix.c;
  const shapeRotRad = Math.atan2(rotAxis.y - centerPage.y, rotAxis.x - centerPage.x);
  let angleRad = shapeRotRad + txtAngle;
  if (det < 0 && Math.cos(angleRad) < -1e-4) {
    angleRad += Math.PI;
  }

  return { centerPage, txtWidth, txtHeight, angleRad, isMidpointAnchor: false };
}

function computeShapeTextAnchorInPage(
  doc: VDocument,
  shape: VShape,
  chain: readonly VShape[],
  props: ResolvedTextProps,
  connectorInfo?: ResolvedConnectorInfo,
): { point: Point2D; angleRad: number } {
  const useMidpointAnchor = Boolean(connectorInfo) && !hasExplicitTxtPin(doc, shape);
  if (useMidpointAnchor && connectorInfo) {
    return {
      point: computeConnectorMidpoint(connectorInfo.waypoints, connectorInfo.style),
      angleRad: readNonDefaultShapeNum(doc, shape, 'TxtAngle', 0),
    };
  }

  const { width, height } = getShapeTransformParams(shape, doc);
  const defaultTxtW = connectorInfo ? Math.max(1.5, Math.abs(width)) : width;
  const defaultTxtH = connectorInfo ? Math.max(0.35, Math.abs(height)) : height;
  const txtWidth = Math.max(0.05, Math.abs(readNonDefaultShapeNum(doc, shape, 'TxtWidth', defaultTxtW)));
  const txtHeight = Math.max(0.05, Math.abs(readNonDefaultShapeNum(doc, shape, 'TxtHeight', defaultTxtH)));
  const txtPinX = readNonDefaultShapeNum(doc, shape, 'TxtPinX', width * 0.5);
  const txtPinY = readNonDefaultShapeNum(doc, shape, 'TxtPinY', height * 0.5);
  const txtLocPinX = readNonDefaultShapeNum(doc, shape, 'TxtLocPinX', txtWidth * 0.5);
  const txtLocPinY = readNonDefaultShapeNum(doc, shape, 'TxtLocPinY', txtHeight * 0.5);
  const txtAngle = readNonDefaultShapeNum(doc, shape, 'TxtAngle', 0);

  const offX = txtWidth * 0.5 - txtLocPinX;
  const offY = txtHeight * 0.5 - txtLocPinY;
  const cosA = Math.cos(txtAngle);
  const sinA = Math.sin(txtAngle);
  const centerX = txtPinX + offX * cosA - offY * sinA;
  const centerY = txtPinY + offX * sinA + offY * cosA;

  const leftMargin = readShapeNum(doc, shape, 'LeftMargin', 4 / PT_PER_IN);
  const rightMargin = readShapeNum(doc, shape, 'RightMargin', 4 / PT_PER_IN);
  const topMargin = readShapeNum(doc, shape, 'TopMargin', 4 / PT_PER_IN);
  const bottomMargin = readShapeNum(doc, shape, 'BottomMargin', 4 / PT_PER_IN);

  let localX = centerX;
  if (props.horzAlign === 'left') {
    localX = centerX - txtWidth * 0.5 + leftMargin;
  } else if (props.horzAlign === 'right') {
    localX = centerX + txtWidth * 0.5 - rightMargin;
  }

  let localY = centerY;
  if (props.vertAlign === 'top') {
    localY = centerY + txtHeight * 0.5 - topMargin - props.fontSizeIn * 0.5;
  } else if (props.vertAlign === 'bottom') {
    localY = centerY - txtHeight * 0.5 + bottomMargin + props.fontSizeIn * 0.5;
  }

  const matrix = getShapeLocalToPageMatrix(chain, doc);
  const point = applyMatrix(matrix, { x: localX, y: localY });
  const centerPage = applyMatrix(matrix, { x: centerX, y: centerY });
  const rotAxis = applyMatrix(matrix, { x: centerX + 1, y: centerY });
  const det = matrix.a * matrix.d - matrix.b * matrix.c;
  const shapeRotRad = Math.atan2(rotAxis.y - centerPage.y, rotAxis.x - centerPage.x);
  let angleRad = shapeRotRad + txtAngle;
  if (det < 0 && Math.cos(angleRad) < -1e-4) {
    angleRad += Math.PI;
  }

  return { point, angleRad };
}

function resolveShapePaint(doc: VDocument, shape: VShape): {
  stroke: string;
  strokeWidthIn: number;
  strokeOpacity: number;
  dashRatios: number[] | null;
  lineCap: 'round' | 'butt' | 'square';
  fill: string;
  fillOpacity: number;
} {
  const linePattern = Math.round(readShapeNum(doc, shape, 'LinePattern', 1));
  const rawLineColor = resolveShapeCell(doc, shape, 'LineColor')?.cell?.value;
  const stroke = linePattern === 0 ? 'none' : resolveColor(doc, rawLineColor, '#000000');
  const rawLineWeight = readShapeNum(doc, shape, 'LineWeight', 0.75 / PT_PER_IN);
  const strokeWidthIn = rawLineWeight > 0 ? rawLineWeight : 0.75 / PT_PER_IN;
  const lineTrans = Math.max(0, Math.min(1, readShapeNum(doc, shape, 'LineColorTrans', 0)));
  const strokeOpacity = 1 - lineTrans;
  const dashRatios = getLineDashRatios(linePattern);
  const lineCap = getLineCapString(readShapeNum(doc, shape, 'LineCap', 0));

  const fillPattern = Math.round(readShapeNum(doc, shape, 'FillPattern', 1));
  const rawFillColor = resolveShapeCell(doc, shape, 'FillForegnd')?.cell?.value;
  const fill = fillPattern === 0 ? 'none' : resolveColor(doc, rawFillColor, '#FFFFFF');
  const fillTrans = Math.max(0, Math.min(1, readShapeNum(doc, shape, 'FillForegndTrans', 0)));
  const fillOpacity = 1 - fillTrans;

  return {
    stroke,
    strokeWidthIn,
    strokeOpacity,
    dashRatios,
    lineCap,
    fill,
    fillOpacity,
  };
}

function resolveDimensionGeometryInPage(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  parentChain: readonly VShape[],
): DimensionRenderGeometry {
  if (parentChain.length === 0) {
    return computeDimensionGeometry(doc, page, shape);
  }
  const parentMatrix = getShapeLocalToPageMatrix(parentChain, doc);
  const localPinX = readShapeNum(doc, shape, 'PinX', 0);
  const localPinY = readShapeNum(doc, shape, 'PinY', 0);
  const localWidth = readShapeNum(doc, shape, 'Width', 0);
  const localBegin: Point2D = {
    x: readCellRawNumber(shape.sheet.cells.BeginX, localPinX - localWidth * 0.5),
    y: readCellRawNumber(shape.sheet.cells.BeginY, localPinY),
  };
  const localEnd: Point2D = {
    x: readCellRawNumber(shape.sheet.cells.EndX, localPinX + localWidth * 0.5),
    y: readCellRawNumber(shape.sheet.cells.EndY, localPinY),
  };
  return computeDimensionGeometry(doc, page, shape, {
    begin: applyMatrix(parentMatrix, localBegin),
    end: applyMatrix(parentMatrix, localEnd),
  });
}

function resolveDimensionLabelStyle(doc: VDocument, shape: VShape, fallbackColor: string): {
  fontFamily: string;
  fontSizeIn: number;
  color: string;
} {
  const effectiveSections = resolveEffectiveSections(doc, shape);
  const charRow = getFirstActiveRow(effectiveSections.Character?.section);
  const charRowIndex = charRow?.index ?? 0;

  const fontId = Math.round(
    readCellRawNumber(
      resolveShapeCell(doc, shape, 'Font', 'Character', charRowIndex)?.cell ?? charRow?.cells.Font,
      0,
    ),
  );
  const fontFamily = doc.faceNames[fontId] ?? VISIO_DEFAULT_FACES[fontId] ?? 'Segoe UI, Calibri, sans-serif';

  const rawFontSize = readCellRawNumber(
    resolveShapeCell(doc, shape, 'Size', 'Character', charRowIndex)?.cell ?? charRow?.cells.Size,
    9 / PT_PER_IN,
  );
  const fontSizeIn = rawFontSize > 0 ? Math.min(rawFontSize, 14 / PT_PER_IN) : 9 / PT_PER_IN;

  const rawColor =
    resolveShapeCell(doc, shape, 'Color', 'Character', charRowIndex)?.cell?.value ??
    charRow?.cells.Color?.value;
  const resolved = rawColor ? resolveColor(doc, rawColor, fallbackColor) : fallbackColor;
  const color = resolved === 'none' ? fallbackColor : resolved;

  return { fontFamily, fontSizeIn, color };
}

function buildSvgArrowPolygon(
  tip: Point2D,
  fromPt: Point2D,
  arrowLen: number,
  arrowHalfW: number,
): string | null {
  const dx = tip.x - fromPt.x;
  const dy = tip.y - fromPt.y;
  const len = Math.hypot(dx, dy);
  if (len < EPS) return null;
  const ux = dx / len;
  const uy = dy / len;
  const px = -uy;
  const py = ux;
  const b1x = tip.x - ux * arrowLen + px * arrowHalfW;
  const b1y = tip.y - uy * arrowLen + py * arrowHalfW;
  const b2x = tip.x - ux * arrowLen - px * arrowHalfW;
  const b2y = tip.y - uy * arrowLen - py * arrowHalfW;
  return `${fmt(tip.x)},${fmt(tip.y)} ${fmt(b1x)},${fmt(b1y)} ${fmt(b2x)},${fmt(b2y)}`;
}

function renderDimensionShapeSvg(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  parentChain: readonly VShape[],
  paint: ReturnType<typeof resolveShapePaint>,
  dpi: number,
  mapPagePoint: (pagePt: Point2D) => Point2D,
): string[] {
  const parts: string[] = [];
  const dimGeom = resolveDimensionGeometryInPage(doc, page, shape, parentChain);
  const strokeColor = paint.stroke === 'none' ? '#334155' : paint.stroke;
  const strokeW = Math.max(0.75, paint.strokeWidthIn * dpi);
  const extStrokeW = Math.max(0.5, strokeW * 0.75);
  const opacityAttr =
    paint.strokeOpacity < 1 - EPS ? ` stroke-opacity="${fmt(paint.strokeOpacity)}"` : '';
  const dashAttr = paint.dashRatios
    ? ` stroke-dasharray="${paint.dashRatios.map((r) => fmt(r * strokeW)).join(' ')}"`
    : '';

  // 1. Extension lines
  for (const seg of dimGeom.extensionLines) {
    const a = mapPagePoint(seg.from);
    const b = mapPagePoint(seg.to);
    parts.push(
      `<line x1="${fmt(a.x)}" y1="${fmt(a.y)}" x2="${fmt(b.x)}" y2="${fmt(b.y)}" stroke="${escapeXml(strokeColor)}" stroke-width="${fmt(extStrokeW)}" stroke-linecap="round"${opacityAttr} />`,
    );
  }

  // 2. Dimension line or angular arc path
  let arcPtsSvg: Point2D[] | null = null;
  if (dimGeom.arcPathPoints && dimGeom.arcPathPoints.length >= 2) {
    arcPtsSvg = dimGeom.arcPathPoints.map(mapPagePoint);
    const d = arcPtsSvg
      .map((pt, idx) => `${idx === 0 ? 'M' : 'L'} ${fmt(pt.x)} ${fmt(pt.y)}`)
      .join(' ');
    parts.push(
      `<path d="${d}" fill="none" stroke="${escapeXml(strokeColor)}" stroke-width="${fmt(strokeW)}" stroke-linecap="round" stroke-linejoin="round"${opacityAttr}${dashAttr} />`,
    );
  } else if (dimGeom.dimensionLine) {
    const a = mapPagePoint(dimGeom.dimensionLine.from);
    const b = mapPagePoint(dimGeom.dimensionLine.to);
    parts.push(
      `<line x1="${fmt(a.x)}" y1="${fmt(a.y)}" x2="${fmt(b.x)}" y2="${fmt(b.y)}" stroke="${escapeXml(strokeColor)}" stroke-width="${fmt(strokeW)}" stroke-linecap="round"${opacityAttr}${dashAttr} />`,
    );
  }

  // 3. Ticks: arrowheads, 45° architectural slashes, or datum dot
  const pStart = mapPagePoint(dimGeom.dimStart);
  const pEnd = mapPagePoint(dimGeom.dimEnd);
  const arrowLen = Math.max(6, strokeW * 7);
  const arrowHalfW = arrowLen * 0.36;

  if (dimGeom.tickStyle === 'arrow') {
    if (dimGeom.kind === 'radius') {
      const dotR = Math.max(2, 0.025 * dpi);
      parts.push(
        `<circle cx="${fmt(pStart.x)}" cy="${fmt(pStart.y)}" r="${fmt(dotR)}" fill="${escapeXml(strokeColor)}" />`,
      );
      const poly = buildSvgArrowPolygon(pEnd, pStart, arrowLen, arrowHalfW);
      if (poly) {
        parts.push(`<polygon points="${poly}" fill="${escapeXml(strokeColor)}" />`);
      }
    } else if (arcPtsSvg && arcPtsSvg.length >= 2) {
      const polyStart = buildSvgArrowPolygon(arcPtsSvg[0], arcPtsSvg[1], arrowLen, arrowHalfW);
      if (polyStart) {
        parts.push(`<polygon points="${polyStart}" fill="${escapeXml(strokeColor)}" />`);
      }
      const last = arcPtsSvg.length - 1;
      const polyEnd = buildSvgArrowPolygon(
        arcPtsSvg[last],
        arcPtsSvg[last - 1],
        arrowLen,
        arrowHalfW,
      );
      if (polyEnd) {
        parts.push(`<polygon points="${polyEnd}" fill="${escapeXml(strokeColor)}" />`);
      }
    } else {
      const polyStart = buildSvgArrowPolygon(pStart, pEnd, arrowLen, arrowHalfW);
      if (polyStart) {
        parts.push(`<polygon points="${polyStart}" fill="${escapeXml(strokeColor)}" />`);
      }
      const polyEnd = buildSvgArrowPolygon(pEnd, pStart, arrowLen, arrowHalfW);
      if (polyEnd) {
        parts.push(`<polygon points="${polyEnd}" fill="${escapeXml(strokeColor)}" />`);
      }
    }
  } else if (dimGeom.tickStyle === 'slash') {
    const lineAngle = Math.atan2(pEnd.y - pStart.y, pEnd.x - pStart.x);
    const slashAngle = lineAngle - Math.PI / 4;
    const halfSpan = Math.max(4, 0.06 * dpi);
    const sx = Math.cos(slashAngle) * halfSpan;
    const sy = Math.sin(slashAngle) * halfSpan;
    const slashW = Math.max(1.2, strokeW * 1.45);
    for (const pt of [pStart, pEnd]) {
      parts.push(
        `<line x1="${fmt(pt.x - sx)}" y1="${fmt(pt.y - sy)}" x2="${fmt(pt.x + sx)}" y2="${fmt(pt.y + sy)}" stroke="${escapeXml(strokeColor)}" stroke-width="${fmt(slashW)}" stroke-linecap="round"${opacityAttr} />`,
      );
    }
  } else if (dimGeom.tickStyle === 'dot') {
    const datumPt = mapPagePoint(dimGeom.datumPoint ?? dimGeom.begin);
    const dotR = Math.max(2.5, 0.035 * dpi);
    parts.push(
      `<circle cx="${fmt(datumPt.x)}" cy="${fmt(datumPt.y)}" r="${fmt(dotR)}" fill="${escapeXml(strokeColor)}" />`,
    );
  }

  // 4. Upright haloed measurement label text
  if (dimGeom.labelText) {
    const labelStyle = resolveDimensionLabelStyle(doc, shape, strokeColor);
    const labelPt = mapPagePoint(dimGeom.labelPoint);
    const fontSizePx = labelStyle.fontSizeIn * dpi;
    const textAnchor =
      dimGeom.kind === 'datum'
        ? dimGeom.end.x >= dimGeom.begin.x
          ? 'start'
          : 'end'
        : 'middle';
    const rotDeg = -dimGeom.labelAngleDeg;
    const transformAttr =
      Math.abs(rotDeg) > 0.05
        ? ` transform="rotate(${fmt(rotDeg, 3)} ${fmt(labelPt.x)} ${fmt(labelPt.y)})"`
        : '';

    const padX = Math.max(2, fontSizePx * 0.25);
    const padY = Math.max(1, fontSizePx * 0.16);
    const boxW = Math.max(fontSizePx, dimGeom.labelText.length * fontSizePx * 0.58) + padX * 2;
    const boxH = fontSizePx * 1.08 + padY * 2;
    const rectX =
      textAnchor === 'start'
        ? labelPt.x - padX
        : textAnchor === 'end'
          ? labelPt.x - boxW + padX
          : labelPt.x - boxW * 0.5;
    const rectY = labelPt.y - boxH * 0.5;

    parts.push(
      `<rect x="${fmt(rectX)}" y="${fmt(rectY)}" width="${fmt(boxW)}" height="${fmt(boxH)}" rx="${fmt(Math.min(2, padY))}" fill="#FFFFFF" fill-opacity="0.95"${transformAttr} />`,
    );
    parts.push(
      `<text x="${fmt(labelPt.x)}" y="${fmt(labelPt.y)}" fill="${escapeXml(labelStyle.color)}" font-family="${escapeXml(labelStyle.fontFamily)}" font-size="${fmt(fontSizePx)}" font-weight="600" text-anchor="${textAnchor}" dominant-baseline="central"${transformAttr}>${escapeXml(dimGeom.labelText)}</text>`,
    );
  }

  return parts;
}

function renderShapeSvg(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  parentChain: readonly VShape[],
  pageHeight: number,
  dpi: number,
  layerMap: Map<number, LayerState>,
  forPrint: boolean,
  connectorRoutes: Map<number, ResolvedConnectorInfo>,
  markerRegistry: MarkerRegistry,
): string {
  if (!isShapeVisibleOnPage(doc, shape, layerMap, forPrint)) {
    return '';
  }

  const chain = [...parentChain, shape];
  const matrix = getShapeLocalToPageMatrix(chain, doc);
  const mapPoint = (pt: Point2D): Point2D => {
    const pagePt = applyMatrix(matrix, pt);
    return { x: pagePt.x * dpi, y: (pageHeight - pagePt.y) * dpi };
  };
  const mapPagePoint = (pagePt: Point2D): Point2D => ({
    x: pagePt.x * dpi,
    y: (pageHeight - pagePt.y) * dpi,
  });

  const paint = resolveShapePaint(doc, shape);
  const strokeWidthPx = paint.strokeWidthIn * dpi;
  const parts: string[] = [];
  const isDim = isDimensionShape(shape);
  const connectorInfo = isDim ? undefined : connectorRoutes.get(shape.id);

  if (isDim) {
    parts.push(
      ...renderDimensionShapeSvg(doc, page, shape, parentChain, paint, dpi, mapPagePoint),
    );
  } else if (connectorInfo) {
    const d = buildRoutedConnectorSvgPath(connectorInfo.waypoints, {
      style: connectorInfo.style,
      mapPoint: mapPagePoint,
      cornerRadius: connectorInfo.cornerRadius,
      jumps: connectorInfo.jumps,
      jumpStyle: connectorInfo.jumpStyle,
    });

    if (d) {
      const attrs: string[] = [
        `d="${d}"`,
        'fill="none"',
        `stroke="${escapeXml(paint.stroke === 'none' ? '#000000' : paint.stroke)}"`,
        `stroke-width="${fmt(strokeWidthPx)}"`,
        `stroke-linecap="${paint.lineCap}"`,
        'stroke-linejoin="round"',
      ];
      if (paint.strokeOpacity < 1 - EPS) {
        attrs.push(`stroke-opacity="${fmt(paint.strokeOpacity)}"`);
      }
      if (paint.dashRatios) {
        attrs.push(
          `stroke-dasharray="${paint.dashRatios.map((r) => fmt(r * strokeWidthPx)).join(' ')}"`,
        );
      }

      const effectiveStroke = paint.stroke === 'none' ? '#000000' : paint.stroke;
      const startMarkerId = getOrRegisterArrowMarker(
        markerRegistry,
        connectorInfo.beginArrow,
        connectorInfo.beginArrowSize,
        effectiveStroke,
        'start',
      );
      if (startMarkerId) {
        attrs.push(`marker-start="url(#${escapeXml(startMarkerId)})"`);
      }
      const endMarkerId = getOrRegisterArrowMarker(
        markerRegistry,
        connectorInfo.endArrow,
        connectorInfo.endArrowSize,
        effectiveStroke,
        'end',
      );
      if (endMarkerId) {
        attrs.push(`marker-end="url(#${escapeXml(endMarkerId)})"`);
      }

      parts.push(`<path ${attrs.join(' ')} />`);
    }
  } else {
    // 2-D shape geometry sections
    const roundingIn = Math.max(0, readShapeNum(doc, shape, 'Rounding', 0));
    const paths = buildShapePaths(shape, {
      mapPoint,
      doc,
      ...(roundingIn > EPS ? { cornerRadius: roundingIn } : {}),
    });
    for (const gp of paths) {
      if (!gp.d) continue;
      const fillVal = gp.noFill ? 'none' : paint.fill;
      const strokeVal = gp.noLine ? 'none' : paint.stroke;
      const attrs: string[] = [`d="${gp.d}"`, `fill="${escapeXml(fillVal)}"`];
      if (fillVal !== 'none' && paint.fillOpacity < 1 - EPS) {
        attrs.push(`fill-opacity="${fmt(paint.fillOpacity)}"`);
      }
      attrs.push(`stroke="${escapeXml(strokeVal)}"`);
      if (strokeVal !== 'none') {
        attrs.push(`stroke-width="${fmt(strokeWidthPx)}"`);
        attrs.push(`stroke-linecap="${paint.lineCap}"`);
        attrs.push('stroke-linejoin="round"');
        if (paint.strokeOpacity < 1 - EPS) {
          attrs.push(`stroke-opacity="${fmt(paint.strokeOpacity)}"`);
        }
        if (paint.dashRatios) {
          attrs.push(
            `stroke-dasharray="${paint.dashRatios.map((r) => fmt(r * strokeWidthPx)).join(' ')}"`,
          );
        }
      }
      parts.push(`<path ${attrs.join(' ')} />`);
    }

    // ForeignData image element
    if (shape.foreignData?.dataUrl) {
      const { width, height } = getShapeTransformParams(shape, doc);
      if (width > EPS && height > EPS) {
        // Map SVG local image box (origin at top-left, +Y down, inches) to page SVG pixels
        const imgOrigin = mapPoint({ x: 0, y: height });
        const imgUnitX = mapPoint({ x: 1, y: height });
        const imgUnitY = mapPoint({ x: 0, y: height - 1 });
        const a = imgUnitX.x - imgOrigin.x;
        const b = imgUnitX.y - imgOrigin.y;
        const c = imgUnitY.x - imgOrigin.x;
        const d = imgUnitY.y - imgOrigin.y;
        const e = imgOrigin.x;
        const f = imgOrigin.y;
        parts.push(
          `<image href="${escapeXml(shape.foreignData.dataUrl)}" x="0" y="0" width="${fmt(width)}" height="${fmt(height)}" preserveAspectRatio="none" transform="matrix(${fmt(a, 5)},${fmt(b, 5)},${fmt(c, 5)},${fmt(d, 5)},${fmt(e, 5)},${fmt(f, 5)})" />`,
        );
      }
    }
  }

  // Group sub-shapes
  if (shape.shapes.length > 0) {
    for (const child of shape.shapes) {
      const childSvg = renderShapeSvg(
        doc,
        page,
        child,
        chain,
        pageHeight,
        dpi,
        layerMap,
        forPrint,
        connectorRoutes,
        markerRegistry,
      );
      if (childSvg) parts.push(childSvg);
    }
  }

  // Shape text block (dimension shapes render their own live haloed measurement label)
  if (!isDim) {
    const textBox = computeShapeTextBoxInPage(doc, shape, chain, connectorInfo);
    const boxW = textBox.txtWidth * dpi;
    const boxH = textBox.txtHeight * dpi;
    const layout = buildShapeTextLayout(doc, shape, boxW, boxH, dpi);
    if (layout) {
      const cx = textBox.centerPage.x * dpi;
      const cy = (pageHeight - textBox.centerPage.y) * dpi;
      // SVG rotates clockwise for positive degrees while Visio angle is CCW in Y-up
      const rotDeg = (-textBox.angleRad * 180) / Math.PI;
      const isRotated = Math.abs(rotDeg) > 0.05;
      const offsetX = isRotated ? 0 : cx;
      const offsetY = isRotated ? 0 : cy;

      let blockTopY = -layout.totalHeightPx * 0.5;
      if (!textBox.isMidpointAnchor) {
        if (layout.vertAlign === 0) {
          blockTopY = -boxH * 0.5 + layout.marginTop;
        } else if (layout.vertAlign === 2) {
          blockTopY = boxH * 0.5 - layout.marginBottom - layout.totalHeightPx;
        }
      }

      const textElems: string[] = [];
      const textBkgnd = resolveTextBkgndColor(doc, shape, connectorInfo ? '#FFFFFF' : undefined);
      if (textBkgnd) {
        let minX = Number.POSITIVE_INFINITY;
        let maxX = Number.NEGATIVE_INFINITY;
        for (const line of layout.lines) {
          if (line.spans.length === 0) continue;
          let left: number;
          let right: number;
          if (line.horzAlign === 0) {
            left = -boxW * 0.5 + layout.marginLeft + line.indLeftPx;
            right = left + line.lineWidthPx;
          } else if (line.horzAlign === 2) {
            right = boxW * 0.5 - layout.marginRight - line.indRightPx;
            left = right - line.lineWidthPx;
          } else {
            const lineCx = (line.indLeftPx - line.indRightPx) * 0.5;
            left = lineCx - line.lineWidthPx * 0.5;
            right = lineCx + line.lineWidthPx * 0.5;
          }
          if (left < minX) minX = left;
          if (right > maxX) maxX = right;
        }
        if (Number.isFinite(minX) && Number.isFinite(maxX) && maxX >= minX) {
          const dpiScale = dpi / DEFAULT_DPI;
          const padX = 3 * dpiScale;
          const padY = 2 * dpiScale;
          const rx = Math.min(2, 1.5 * dpiScale);
          const opacityAttr =
            textBkgnd.opacity < 1 - EPS ? ` fill-opacity="${fmt(textBkgnd.opacity)}"` : '';
          textElems.push(
            `<rect x="${fmt(offsetX + minX - padX)}" y="${fmt(offsetY + blockTopY - padY)}" width="${fmt(Math.max(4, maxX - minX + padX * 2))}" height="${fmt(Math.max(4, layout.totalHeightPx + padY * 2))}" rx="${fmt(rx)}" fill="${escapeXml(textBkgnd.color)}"${opacityAttr} />`,
          );
        }
      }

      for (const line of layout.lines) {
        let textAnchor: 'start' | 'middle' | 'end' = 'middle';
        let textX = (line.indLeftPx - line.indRightPx) * 0.5;
        if (line.horzAlign === 0) {
          textAnchor = 'start';
          textX = -boxW * 0.5 + layout.marginLeft + line.indLeftPx;
        } else if (line.horzAlign === 2) {
          textAnchor = 'end';
          textX = boxW * 0.5 - layout.marginRight - line.indRightPx;
        }
        const y = blockTopY + line.yOffsetPx;
        const tspans =
          line.spans.length === 0
            ? '<tspan>&#160;</tspan>'
            : line.spans
                .map((span) => {
                  const sAttrs: string[] = [
                    'xml:space="preserve"',
                    `fill="${escapeXml(span.style.color)}"`,
                    `font-family="${escapeXml(span.style.fontFamily)}"`,
                    `font-size="${fmt(span.style.fontSizePx)}"`,
                  ];
                  if (span.style.bold) sAttrs.push('font-weight="bold"');
                  if (span.style.italic) sAttrs.push('font-style="italic"');
                  if (span.style.underline) sAttrs.push('text-decoration="underline"');
                  if (span.style.smallCaps) sAttrs.push('font-variant="small-caps"');
                  return `<tspan ${sAttrs.join(' ')}>${escapeXml(span.text)}</tspan>`;
                })
                .join('');
        textElems.push(
          `<text x="${fmt(offsetX + textX)}" y="${fmt(offsetY + y)}" text-anchor="${textAnchor}" dominant-baseline="central" xml:space="preserve">${tspans}</text>`,
        );
      }

      if (isRotated) {
        parts.push(
          `<g transform="translate(${fmt(cx)}, ${fmt(cy)}) rotate(${fmt(rotDeg, 3)})">${textElems.join('')}</g>`,
        );
      } else {
        parts.push(...textElems);
      }
    }
  }

  if (parts.length === 0) return '';
  return `<g data-shape-id="${shape.id}" data-shape-name="${escapeXml(shape.name)}">${parts.join('')}</g>`;
}

function renderPageLayerSvg(
  doc: VDocument,
  page: VPage,
  rootPageHeight: number,
  dpi: number,
  includeBackground: boolean,
  forPrint: boolean,
  visited: Set<number>,
  markerRegistry: MarkerRegistry,
): string {
  if (visited.has(page.id)) return '';
  visited.add(page.id);

  const chunks: string[] = [];

  if (includeBackground && page.backPageId !== undefined) {
    const backPage = doc.pages.find((p) => p.id === page.backPageId);
    if (backPage && !visited.has(backPage.id)) {
      const bgSvg = renderPageLayerSvg(
        doc,
        backPage,
        rootPageHeight,
        dpi,
        true,
        forPrint,
        visited,
        markerRegistry,
      );
      if (bgSvg) {
        chunks.push(`<g data-layer-role="background" data-page-id="${backPage.id}">${bgSvg}</g>`);
      }
    }
  }

  const layerMap = buildLayerMap(page);
  const connectorRoutes = buildConnectorRoutesForPage(doc, page, layerMap, forPrint);

  for (const shape of page.shapes) {
    const rendered = renderShapeSvg(
      doc,
      page,
      shape,
      [],
      rootPageHeight,
      dpi,
      layerMap,
      forPrint,
      connectorRoutes,
      markerRegistry,
    );
    if (rendered) chunks.push(rendered);
  }

  return chunks.join('');
}

/**
 * Render a Visio page (and optionally its linked background pages, grid, headers/footers,
 * or a clipped tile rectangle) into a standalone vector SVG string.
 */
export function renderPageToSvgString(
  doc: VDocument,
  page: VPage,
  options?: SvgRenderOptions,
): string {
  const includeBackground = options?.includeBackground ?? true;
  const dpi = options?.dpi && options.dpi > 0 ? options.dpi : DEFAULT_DPI;
  const showGrid = options?.showGrid ?? false;
  const forPrint = options?.forPrint ?? false;

  const pageWidth = Math.max(EPS, readPageNum(page, 'PageWidth', DEFAULT_PAPER_WIDTH));
  const pageHeight = Math.max(EPS, readPageNum(page, 'PageHeight', DEFAULT_PAPER_HEIGHT));

  const clipRect = options?.clipRect;
  const vbX = clipRect ? clipRect.x * dpi : 0;
  const vbY = clipRect ? (pageHeight - (clipRect.y + clipRect.height)) * dpi : 0;
  const vbW = clipRect ? Math.max(EPS, clipRect.width) * dpi : pageWidth * dpi;
  const vbH = clipRect ? Math.max(EPS, clipRect.height) * dpi : pageHeight * dpi;

  const markerRegistry: MarkerRegistry = { defs: [], ids: new Map() };
  const visited = new Set<number>();
  const bodySvg = renderPageLayerSvg(
    doc,
    page,
    pageHeight,
    dpi,
    includeBackground,
    forPrint,
    visited,
    markerRegistry,
  );

  const defsParts: string[] = [];
  if (showGrid) {
    const xStep = Math.max(0.05, readPageNum(page, 'XGridSpacing', 0.25)) * dpi;
    const yStep = Math.max(0.05, readPageNum(page, 'YGridSpacing', 0.25)) * dpi;
    defsParts.push(
      `<pattern id="ov-print-grid" width="${fmt(xStep)}" height="${fmt(yStep)}" patternUnits="userSpaceOnUse"><path d="M ${fmt(xStep)} 0 L 0 0 0 ${fmt(yStep)}" fill="none" stroke="#E5E5E5" stroke-width="0.75" /></pattern>`,
    );
  }
  defsParts.push(...markerRegistry.defs);

  const parts: string[] = [];
  if (defsParts.length > 0) {
    parts.push(`<defs>${defsParts.join('')}</defs>`);
  }

  parts.push(
    `<rect x="${fmt(vbX)}" y="${fmt(vbY)}" width="${fmt(vbW)}" height="${fmt(vbH)}" fill="#FFFFFF" />`,
  );

  if (showGrid) {
    parts.push(
      `<rect x="${fmt(vbX)}" y="${fmt(vbY)}" width="${fmt(vbW)}" height="${fmt(vbH)}" fill="url(#ov-print-grid)" />`,
    );
  }

  if (bodySvg) {
    parts.push(bodySvg);
  }

  const headerFontPx = Math.max(9, dpi * 0.12);
  const edgePadPx = dpi * 0.18;
  if (options?.headerText) {
    parts.push(
      `<text x="${fmt(vbX + vbW * 0.5)}" y="${fmt(vbY + edgePadPx)}" fill="#444444" font-family="Segoe UI, Calibri, sans-serif" font-size="${fmt(headerFontPx)}" text-anchor="middle" dominant-baseline="central">${escapeXml(options.headerText)}</text>`,
    );
  }
  if (options?.footerText) {
    parts.push(
      `<text x="${fmt(vbX + vbW * 0.5)}" y="${fmt(vbY + vbH - edgePadPx)}" fill="#444444" font-family="Segoe UI, Calibri, sans-serif" font-size="${fmt(headerFontPx)}" text-anchor="middle" dominant-baseline="central">${escapeXml(options.footerText)}</text>`,
    );
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${fmt(vbX)} ${fmt(vbY)} ${fmt(vbW)} ${fmt(vbH)}" width="${fmt(vbW)}" height="${fmt(vbH)}">${parts.join('')}</svg>`;
}

// ============================================================================
// Native jsPDF Vector Path Emitter (Node & Browser fallback)
// ============================================================================

type PathCommand =
  | { cmd: 'M'; x: number; y: number }
  | { cmd: 'L'; x: number; y: number }
  | { cmd: 'C'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { cmd: 'Q'; x1: number; y1: number; x: number; y: number }
  | {
      cmd: 'A';
      rx: number;
      ry: number;
      rotDeg: number;
      largeArc: number;
      sweep: number;
      x: number;
      y: number;
    }
  | { cmd: 'Z' };

function parseSvgPathCommands(d: string): PathCommand[] {
  const tokens = d.match(/[MLCQAZmlcqaz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g);
  if (!tokens) return [];

  const cmds: PathCommand[] = [];
  let i = 0;
  let activeCmd = '';
  const readNum = (): number => {
    const t = tokens[i++];
    const n = Number(t);
    return Number.isFinite(n) ? n : 0;
  };

  while (i < tokens.length) {
    const token = tokens[i];
    if (/^[MLCQAZmlcqaz]$/.test(token)) {
      activeCmd = token.toUpperCase();
      i += 1;
      if (activeCmd === 'Z') {
        cmds.push({ cmd: 'Z' });
        continue;
      }
    }

    switch (activeCmd) {
      case 'M': {
        const x = readNum();
        const y = readNum();
        cmds.push({ cmd: 'M', x, y });
        activeCmd = 'L';
        break;
      }
      case 'L': {
        cmds.push({ cmd: 'L', x: readNum(), y: readNum() });
        break;
      }
      case 'C': {
        cmds.push({
          cmd: 'C',
          x1: readNum(),
          y1: readNum(),
          x2: readNum(),
          y2: readNum(),
          x: readNum(),
          y: readNum(),
        });
        break;
      }
      case 'Q': {
        cmds.push({
          cmd: 'Q',
          x1: readNum(),
          y1: readNum(),
          x: readNum(),
          y: readNum(),
        });
        break;
      }
      case 'A': {
        cmds.push({
          cmd: 'A',
          rx: readNum(),
          ry: readNum(),
          rotDeg: readNum(),
          largeArc: readNum(),
          sweep: readNum(),
          x: readNum(),
          y: readNum(),
        });
        break;
      }
      default:
        i += 1;
        break;
    }
  }

  return cmds;
}

function sampleSvgArc(
  x1: number,
  y1: number,
  rawRx: number,
  rawRy: number,
  phiDeg: number,
  largeArcFlag: number,
  sweepFlag: number,
  x2: number,
  y2: number,
  segments = 16,
): Point2D[] {
  let rx = Math.abs(rawRx);
  let ry = Math.abs(rawRy);
  if (rx < EPS || ry < EPS || Math.hypot(x2 - x1, y2 - y1) < EPS) {
    return [{ x: x2, y: y2 }];
  }

  const phi = (phiDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);

  const dx2 = (x1 - x2) * 0.5;
  const dy2 = (y1 - y2) * 0.5;
  const x1p = cosPhi * dx2 + sinPhi * dy2;
  const y1p = -sinPhi * dx2 + cosPhi * dy2;

  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
  if (lambda > 1) {
    const scale = Math.sqrt(lambda);
    rx *= scale;
    ry *= scale;
  }

  const rxSq = rx * rx;
  const rySq = ry * ry;
  const x1pSq = x1p * x1p;
  const y1pSq = y1p * y1p;
  const num = Math.max(0, rxSq * rySq - rxSq * y1pSq - rySq * x1pSq);
  const den = rxSq * y1pSq + rySq * x1pSq;
  const factor = den > 1e-12 ? Math.sqrt(num / den) : 0;
  const sign = largeArcFlag === sweepFlag ? -1 : 1;
  const cxp = sign * factor * ((rx * y1p) / ry);
  const cyp = sign * factor * (-(ry * x1p) / rx);

  const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) * 0.5;
  const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) * 0.5;

  const angleBetween = (ux: number, uy: number, vx: number, vy: number): number => {
    const dot = ux * vx + uy * vy;
    const cross = ux * vy - uy * vx;
    return Math.atan2(cross, dot);
  };

  const theta1 = angleBetween(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
  let dTheta = angleBetween(
    (x1p - cxp) / rx,
    (y1p - cyp) / ry,
    (-x1p - cxp) / rx,
    (-y1p - cyp) / ry,
  );

  if (!sweepFlag && dTheta > 0) dTheta -= Math.PI * 2;
  if (sweepFlag && dTheta < 0) dTheta += Math.PI * 2;

  const out: Point2D[] = [];
  const steps = Math.max(4, segments);
  for (let s = 1; s <= steps; s += 1) {
    if (s === steps) {
      out.push({ x: x2, y: y2 });
    } else {
      const t = theta1 + (dTheta * s) / steps;
      const cosT = Math.cos(t);
      const sinT = Math.sin(t);
      out.push({
        x: cx + cosPhi * rx * cosT - sinPhi * ry * sinT,
        y: cy + sinPhi * rx * cosT + cosPhi * ry * sinT,
      });
    }
  }
  return out;
}

function replayPathOnJsPdf(pdf: jsPDF, d: string): boolean {
  const cmds = parseSvgPathCommands(d);
  if (cmds.length === 0) return false;

  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;

  for (const c of cmds) {
    switch (c.cmd) {
      case 'M':
        pdf.moveTo(c.x, c.y);
        curX = c.x;
        curY = c.y;
        startX = c.x;
        startY = c.y;
        break;
      case 'L':
        pdf.lineTo(c.x, c.y);
        curX = c.x;
        curY = c.y;
        break;
      case 'C':
        pdf.curveTo(c.x1, c.y1, c.x2, c.y2, c.x, c.y);
        curX = c.x;
        curY = c.y;
        break;
      case 'Q': {
        // Elevate quadratic Bezier to cubic Bezier
        const c1x = curX + (2 / 3) * (c.x1 - curX);
        const c1y = curY + (2 / 3) * (c.y1 - curY);
        const c2x = c.x + (2 / 3) * (c.x1 - c.x);
        const c2y = c.y + (2 / 3) * (c.y1 - c.y);
        pdf.curveTo(c1x, c1y, c2x, c2y, c.x, c.y);
        curX = c.x;
        curY = c.y;
        break;
      }
      case 'A': {
        const pts = sampleSvgArc(curX, curY, c.rx, c.ry, c.rotDeg, c.largeArc, c.sweep, c.x, c.y);
        for (const pt of pts) {
          pdf.lineTo(pt.x, pt.y);
        }
        curX = c.x;
        curY = c.y;
        break;
      }
      case 'Z':
        pdf.close();
        curX = startX;
        curY = startY;
        break;
    }
  }
  return true;
}

function drawArrowheadOnJsPdf(
  pdf: jsPDF,
  tip: Point2D,
  fromPt: Point2D,
  arrowType: number,
  sizeCode: number,
  strokeWidthIn: number,
  colorRgb: [number, number, number],
): void {
  if (arrowType <= 0) return;
  const dx = tip.x - fromPt.x;
  const dy = tip.y - fromPt.y;
  const len = Math.hypot(dx, dy);
  if (len < EPS) return;

  const ux = dx / len;
  const uy = dy / len;
  const px = -uy;
  const py = ux;

  const scale = getArrowScale(sizeCode);
  const arrowLen = Math.max(0.06, strokeWidthIn * 8 * scale);
  const arrowHalfW = arrowLen * 0.4;

  pdf.setDrawColor(colorRgb[0], colorRgb[1], colorRgb[2]);
  pdf.setFillColor(colorRgb[0], colorRgb[1], colorRgb[2]);
  pdf.setLineDashPattern([], 0);

  if (arrowType === 1) {
    pdf.moveTo(tip.x - ux * arrowLen + px * arrowHalfW, tip.y - uy * arrowLen + py * arrowHalfW);
    pdf.lineTo(tip.x, tip.y);
    pdf.lineTo(tip.x - ux * arrowLen - px * arrowHalfW, tip.y - uy * arrowLen - py * arrowHalfW);
    pdf.stroke();
  } else if (arrowType === 6 || arrowType === 7 || arrowType === 8 || arrowType === 9) {
    pdf.moveTo(tip.x + px * arrowHalfW, tip.y + py * arrowHalfW);
    pdf.lineTo(tip.x - px * arrowHalfW, tip.y - py * arrowHalfW);
    pdf.stroke();
  } else {
    pdf.moveTo(tip.x, tip.y);
    pdf.lineTo(tip.x - ux * arrowLen + px * arrowHalfW, tip.y - uy * arrowLen + py * arrowHalfW);
    pdf.lineTo(tip.x - ux * arrowLen - px * arrowHalfW, tip.y - uy * arrowLen - py * arrowHalfW);
    pdf.close();
    pdf.fill();
  }
}

function drawFilledArrowTriangleJsPdf(
  pdf: jsPDF,
  tip: Point2D,
  fromPt: Point2D,
  arrowLen: number,
  arrowHalfW: number,
): void {
  const dx = tip.x - fromPt.x;
  const dy = tip.y - fromPt.y;
  const len = Math.hypot(dx, dy);
  if (len < EPS) return;
  const ux = dx / len;
  const uy = dy / len;
  const px = -uy;
  const py = ux;

  pdf.moveTo(tip.x, tip.y);
  pdf.lineTo(tip.x - ux * arrowLen + px * arrowHalfW, tip.y - uy * arrowLen + py * arrowHalfW);
  pdf.lineTo(tip.x - ux * arrowLen - px * arrowHalfW, tip.y - uy * arrowLen - py * arrowHalfW);
  pdf.close();
  pdf.fill();
}

function drawDimensionShapeToJsPdf(
  pdf: jsPDF,
  doc: VDocument,
  page: VPage,
  shape: VShape,
  parentChain: readonly VShape[],
  paint: ReturnType<typeof resolveShapePaint>,
  mapPageToPdf: (pt: Point2D) => Point2D,
  scale: number,
): void {
  const dimGeom = resolveDimensionGeometryInPage(doc, page, shape, parentChain);
  const strokeHex = paint.stroke === 'none' ? '#334155' : paint.stroke;
  const strokeRgb = hexToRgb(strokeHex) ?? [51, 65, 85];
  const lineW = Math.max(0.004, paint.strokeWidthIn * scale);
  const extLineW = Math.max(0.003, lineW * 0.75);

  pdf.setDrawColor(strokeRgb[0], strokeRgb[1], strokeRgb[2]);
  pdf.setFillColor(strokeRgb[0], strokeRgb[1], strokeRgb[2]);
  pdf.setLineCap('round');
  pdf.setLineDashPattern([], 0);

  // 1. Extension lines
  pdf.setLineWidth(extLineW);
  for (const seg of dimGeom.extensionLines) {
    const a = mapPageToPdf(seg.from);
    const b = mapPageToPdf(seg.to);
    pdf.line(a.x, a.y, b.x, b.y);
  }

  // 2. Dimension line or angular arc path
  pdf.setLineWidth(lineW);
  pdf.setLineDashPattern(
    paint.dashRatios ? paint.dashRatios.map((r) => r * lineW) : [],
    0,
  );

  let arcPtsPdf: Point2D[] | null = null;
  if (dimGeom.arcPathPoints && dimGeom.arcPathPoints.length >= 2) {
    arcPtsPdf = dimGeom.arcPathPoints.map(mapPageToPdf);
    pdf.moveTo(arcPtsPdf[0].x, arcPtsPdf[0].y);
    for (let i = 1; i < arcPtsPdf.length; i += 1) {
      pdf.lineTo(arcPtsPdf[i].x, arcPtsPdf[i].y);
    }
    pdf.stroke();
  } else if (dimGeom.dimensionLine) {
    const a = mapPageToPdf(dimGeom.dimensionLine.from);
    const b = mapPageToPdf(dimGeom.dimensionLine.to);
    pdf.line(a.x, a.y, b.x, b.y);
  }

  // 3. Ticks: arrowheads, 45° architectural slashes, or datum dot
  pdf.setLineDashPattern([], 0);
  const pStart = mapPageToPdf(dimGeom.dimStart);
  const pEnd = mapPageToPdf(dimGeom.dimEnd);
  const arrowLen = Math.max(0.06 * scale, lineW * 7);
  const arrowHalfW = arrowLen * 0.36;

  if (dimGeom.tickStyle === 'arrow') {
    if (dimGeom.kind === 'radius') {
      pdf.circle(pStart.x, pStart.y, Math.max(0.018, 0.025 * scale), 'F');
      drawFilledArrowTriangleJsPdf(pdf, pEnd, pStart, arrowLen, arrowHalfW);
    } else if (arcPtsPdf && arcPtsPdf.length >= 2) {
      drawFilledArrowTriangleJsPdf(pdf, arcPtsPdf[0], arcPtsPdf[1], arrowLen, arrowHalfW);
      const last = arcPtsPdf.length - 1;
      drawFilledArrowTriangleJsPdf(pdf, arcPtsPdf[last], arcPtsPdf[last - 1], arrowLen, arrowHalfW);
    } else {
      drawFilledArrowTriangleJsPdf(pdf, pStart, pEnd, arrowLen, arrowHalfW);
      drawFilledArrowTriangleJsPdf(pdf, pEnd, pStart, arrowLen, arrowHalfW);
    }
  } else if (dimGeom.tickStyle === 'slash') {
    const lineAngle = Math.atan2(pEnd.y - pStart.y, pEnd.x - pStart.x);
    const slashAngle = lineAngle - Math.PI / 4;
    const halfSpan = Math.max(0.04, 0.06 * scale);
    const sx = Math.cos(slashAngle) * halfSpan;
    const sy = Math.sin(slashAngle) * halfSpan;
    pdf.setLineWidth(Math.max(lineW * 1.45, 0.008 * scale));
    for (const pt of [pStart, pEnd]) {
      pdf.line(pt.x - sx, pt.y - sy, pt.x + sx, pt.y + sy);
    }
  } else if (dimGeom.tickStyle === 'dot') {
    const datumPt = mapPageToPdf(dimGeom.datumPoint ?? dimGeom.begin);
    pdf.circle(datumPt.x, datumPt.y, Math.max(0.02, 0.035 * scale), 'F');
  }

  // 4. Upright haloed measurement label text
  if (dimGeom.labelText) {
    const labelStyle = resolveDimensionLabelStyle(doc, shape, strokeHex);
    const textRgb = hexToRgb(labelStyle.color) ?? strokeRgb;
    const pdfPt = mapPageToPdf(dimGeom.labelPoint);
    const fontSizeIn = labelStyle.fontSizeIn * scale;
    const fontSizePt = Math.max(3, fontSizeIn * PT_PER_IN);

    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(fontSizePt);

    const alignOpt: 'left' | 'center' | 'right' =
      dimGeom.kind === 'datum'
        ? dimGeom.end.x >= dimGeom.begin.x
          ? 'left'
          : 'right'
        : 'center';

    const textW = pdf.getTextWidth(dimGeom.labelText);
    const padX = fontSizeIn * 0.25;
    const padY = fontSizeIn * 0.16;
    const boxW = textW + padX * 2;
    const boxH = fontSizeIn * 1.08 + padY * 2;
    const leftOffset =
      alignOpt === 'left' ? -padX : alignOpt === 'right' ? -boxW + padX : -boxW * 0.5;
    const rightOffset = leftOffset + boxW;
    const topOffset = -boxH * 0.5;
    const botOffset = boxH * 0.5;

    pdf.setFillColor(255, 255, 255);
    const rotDeg = dimGeom.labelAngleDeg;
    if (Math.abs(rotDeg) > 0.05) {
      // Rotate CCW by rotDeg in PDF Y-down coordinates
      const theta = (rotDeg * Math.PI) / 180;
      const cosT = Math.cos(theta);
      const sinT = Math.sin(theta);
      const rotPt = (dx: number, dy: number): Point2D => ({
        x: pdfPt.x + dx * cosT + dy * sinT,
        y: pdfPt.y - dx * sinT + dy * cosT,
      });
      const c0 = rotPt(leftOffset, topOffset);
      const c1 = rotPt(rightOffset, topOffset);
      const c2 = rotPt(rightOffset, botOffset);
      const c3 = rotPt(leftOffset, botOffset);
      pdf.moveTo(c0.x, c0.y);
      pdf.lineTo(c1.x, c1.y);
      pdf.lineTo(c2.x, c2.y);
      pdf.lineTo(c3.x, c3.y);
      pdf.close();
      pdf.fill();
    } else {
      pdf.rect(pdfPt.x + leftOffset, pdfPt.y + topOffset, boxW, boxH, 'F');
    }

    pdf.setTextColor(textRgb[0], textRgb[1], textRgb[2]);
    pdf.text(dimGeom.labelText, pdfPt.x, pdfPt.y, {
      align: alignOpt,
      baseline: 'middle',
      ...(Math.abs(rotDeg) > 0.05 ? { angle: rotDeg } : {}),
    });
  }
}

function drawShapeToJsPdf(
  pdf: jsPDF,
  doc: VDocument,
  page: VPage,
  shape: VShape,
  parentChain: readonly VShape[],
  mapPageToPdf: (pt: Point2D) => Point2D,
  scale: number,
  layerMap: Map<number, LayerState>,
  connectorRoutes: Map<number, ResolvedConnectorInfo>,
): void {
  if (!isShapeVisibleOnPage(doc, shape, layerMap, true)) return;

  const chain = [...parentChain, shape];
  const matrix = getShapeLocalToPageMatrix(chain, doc);
  const mapLocalToPdf = (pt: Point2D): Point2D => mapPageToPdf(applyMatrix(matrix, pt));

  const paint = resolveShapePaint(doc, shape);
  const strokeWidthIn = Math.max(0.002, paint.strokeWidthIn * scale);
  const isDim = isDimensionShape(shape);
  const connectorInfo = isDim ? undefined : connectorRoutes.get(shape.id);

  if (isDim) {
    drawDimensionShapeToJsPdf(pdf, doc, page, shape, parentChain, paint, mapPageToPdf, scale);
  } else if (connectorInfo) {
    const strokeHex = paint.stroke === 'none' ? '#000000' : paint.stroke;
    const strokeRgb = hexToRgb(strokeHex) ?? [0, 0, 0];
    const d = buildRoutedConnectorSvgPath(connectorInfo.waypoints, {
      style: connectorInfo.style,
      mapPoint: mapPageToPdf,
      cornerRadius: connectorInfo.cornerRadius,
      jumps: connectorInfo.jumps,
      jumpStyle: connectorInfo.jumpStyle,
    });
    if (d) {
      pdf.setDrawColor(strokeRgb[0], strokeRgb[1], strokeRgb[2]);
      pdf.setLineWidth(strokeWidthIn);
      pdf.setLineCap(paint.lineCap);
      pdf.setLineDashPattern(
        paint.dashRatios ? paint.dashRatios.map((r) => r * strokeWidthIn) : [],
        0,
      );
      if (replayPathOnJsPdf(pdf, d)) {
        pdf.stroke();
      }

      const pdfPts = connectorInfo.waypoints.map(mapPageToPdf);
      if (pdfPts.length >= 2) {
        drawArrowheadOnJsPdf(
          pdf,
          pdfPts[0],
          pdfPts[1],
          connectorInfo.beginArrow,
          connectorInfo.beginArrowSize,
          strokeWidthIn,
          strokeRgb,
        );
        drawArrowheadOnJsPdf(
          pdf,
          pdfPts[pdfPts.length - 1],
          pdfPts[pdfPts.length - 2],
          connectorInfo.endArrow,
          connectorInfo.endArrowSize,
          strokeWidthIn,
          strokeRgb,
        );
      }
    }
  } else {
    const roundingIn = Math.max(0, readShapeNum(doc, shape, 'Rounding', 0));
    const paths = buildShapePaths(shape, {
      mapPoint: mapLocalToPdf,
      doc,
      ...(roundingIn > EPS ? { cornerRadius: roundingIn } : {}),
    });
    for (const gp of paths) {
      if (!gp.d) continue;
      const fillRgb = gp.noFill || paint.fill === 'none' ? null : hexToRgb(paint.fill);
      const strokeRgb = gp.noLine || paint.stroke === 'none' ? null : hexToRgb(paint.stroke);
      if (!fillRgb && !strokeRgb) continue;

      if (fillRgb) {
        pdf.setFillColor(fillRgb[0], fillRgb[1], fillRgb[2]);
      }
      if (strokeRgb) {
        pdf.setDrawColor(strokeRgb[0], strokeRgb[1], strokeRgb[2]);
        pdf.setLineWidth(strokeWidthIn);
        pdf.setLineCap(paint.lineCap);
        pdf.setLineDashPattern(
          paint.dashRatios ? paint.dashRatios.map((r) => r * strokeWidthIn) : [],
          0,
        );
      }

      if (replayPathOnJsPdf(pdf, gp.d)) {
        if (fillRgb && strokeRgb) {
          pdf.fillStroke();
        } else if (fillRgb) {
          pdf.fill();
        } else {
          pdf.stroke();
        }
      }
    }

    // Best-effort raster ForeignData image embedding for data URLs
    if (shape.foreignData?.dataUrl) {
      const dataUrl = shape.foreignData.dataUrl;
      const format = dataUrl.startsWith('data:image/jpeg') || dataUrl.startsWith('data:image/jpg')
        ? 'JPEG'
        : dataUrl.startsWith('data:image/png')
          ? 'PNG'
          : null;
      if (format) {
        const box = getShapeBoundingBoxInPage(chain, doc);
        const topLeft = mapPageToPdf({ x: box.x, y: box.y + box.height });
        const bottomRight = mapPageToPdf({ x: box.x + box.width, y: box.y });
        try {
          pdf.addImage(
            dataUrl,
            format,
            topLeft.x,
            topLeft.y,
            Math.max(EPS, bottomRight.x - topLeft.x),
            Math.max(EPS, bottomRight.y - topLeft.y),
          );
        } catch {
          // Ignore invalid/unencodable image payloads in PDF fallback
        }
      }
    }
  }

  if (shape.shapes.length > 0) {
    for (const child of shape.shapes) {
      drawShapeToJsPdf(pdf, doc, page, child, chain, mapPageToPdf, scale, layerMap, connectorRoutes);
    }
  }

  const textProps = isDim ? null : resolveTextProps(doc, shape);
  if (textProps) {
    const anchor = computeShapeTextAnchorInPage(doc, shape, chain, textProps, connectorInfo);
    const pdfPt = mapPageToPdf(anchor.point);
    const rgb = hexToRgb(textProps.color) ?? [0, 0, 0];
    const fontStyle =
      textProps.bold && textProps.italic
        ? 'bolditalic'
        : textProps.bold
          ? 'bold'
          : textProps.italic
            ? 'italic'
            : 'normal';

    const fontSizeIn = Math.max(1 / PT_PER_IN, textProps.fontSizeIn * scale);
    pdf.setFont('helvetica', fontStyle);
    pdf.setFontSize(Math.max(1, fontSizeIn * PT_PER_IN));

    const rotDeg = (anchor.angleRad * 180) / Math.PI;
    const alignOpt: 'left' | 'center' | 'right' = textProps.horzAlign;
    const textContent = textProps.lines.length === 1 ? textProps.lines[0] : textProps.lines;

    const textBkgnd = resolveTextBkgndColor(doc, shape, connectorInfo ? '#FFFFFF' : undefined);
    const bgRgb = textBkgnd ? hexToRgb(textBkgnd.color) : null;
    if (bgRgb && textProps.lines.length > 0) {
      const maxLineW = textProps.lines.reduce(
        (max, ln) => Math.max(max, pdf.getTextWidth(ln)),
        0,
      );
      if (maxLineW > 0) {
        const padX = (3 / DEFAULT_DPI) * scale;
        const padY = (2 / DEFAULT_DPI) * scale;
        const boxW = maxLineW + padX * 2;
        const boxH = textProps.lines.length * fontSizeIn * 1.15 + padY * 2;
        const leftOffset =
          alignOpt === 'left' ? -padX : alignOpt === 'right' ? -boxW + padX : -boxW * 0.5;
        const rightOffset = leftOffset + boxW;
        const topOffset = -boxH * 0.5;
        const botOffset = boxH * 0.5;

        pdf.setFillColor(bgRgb[0], bgRgb[1], bgRgb[2]);
        if (Math.abs(rotDeg) > 0.05) {
          const theta = (rotDeg * Math.PI) / 180;
          const cosT = Math.cos(theta);
          const sinT = Math.sin(theta);
          const rotPt = (dx: number, dy: number): Point2D => ({
            x: pdfPt.x + dx * cosT + dy * sinT,
            y: pdfPt.y - dx * sinT + dy * cosT,
          });
          const c0 = rotPt(leftOffset, topOffset);
          const c1 = rotPt(rightOffset, topOffset);
          const c2 = rotPt(rightOffset, botOffset);
          const c3 = rotPt(leftOffset, botOffset);
          pdf.moveTo(c0.x, c0.y);
          pdf.lineTo(c1.x, c1.y);
          pdf.lineTo(c2.x, c2.y);
          pdf.lineTo(c3.x, c3.y);
          pdf.close();
          pdf.fill();
        } else {
          pdf.rect(pdfPt.x + leftOffset, pdfPt.y + topOffset, boxW, boxH, 'F');
        }
      }
    }

    pdf.setTextColor(rgb[0], rgb[1], rgb[2]);
    pdf.text(textContent, pdfPt.x, pdfPt.y, {
      align: alignOpt,
      baseline: 'middle',
      ...(Math.abs(rotDeg) > 0.05 ? { angle: rotDeg } : {}),
    });
  }
}

function drawPageTreeToJsPdf(
  pdf: jsPDF,
  doc: VDocument,
  page: VPage,
  mapPageToPdf: (pt: Point2D) => Point2D,
  scale: number,
  includeBackground: boolean,
  visited: Set<number>,
): void {
  if (visited.has(page.id)) return;
  visited.add(page.id);

  if (includeBackground && page.backPageId !== undefined) {
    const backPage = doc.pages.find((p) => p.id === page.backPageId);
    if (backPage && !visited.has(backPage.id)) {
      drawPageTreeToJsPdf(pdf, doc, backPage, mapPageToPdf, scale, true, visited);
    }
  }

  const layerMap = buildLayerMap(page);
  const connectorRoutes = buildConnectorRoutesForPage(doc, page, layerMap, true);
  for (const shape of page.shapes) {
    drawShapeToJsPdf(pdf, doc, page, shape, [], mapPageToPdf, scale, layerMap, connectorRoutes);
  }
}

function drawPdfHeaderFooter(
  pdf: jsPDF,
  plan: PrintTilingPlan,
  marginTop: number,
  marginBottom: number,
  headerText?: string,
  footerText?: string,
): void {
  if (!headerText && !footerText) return;
  pdf.setFont('helvetica', 'normal');
  pdf.setFontSize(8);
  pdf.setTextColor(68, 68, 68);

  if (headerText) {
    const headerY = marginTop > 0.16 ? marginTop * 0.55 : 0.14;
    pdf.text(headerText, plan.paperWidth * 0.5, headerY, {
      align: 'center',
      baseline: 'middle',
    });
  }

  if (footerText) {
    const footerY =
      marginBottom > 0.16 ? plan.paperHeight - marginBottom * 0.5 : plan.paperHeight - 0.12;
    pdf.text(footerText, plan.paperWidth * 0.5, footerY, {
      align: 'center',
      baseline: 'middle',
    });
  }
}

function isBrowserSvg2PdfAvailable(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof document !== 'undefined' &&
    typeof DOMParser !== 'undefined'
  );
}

/**
 * Export one or more Visio pages (with automatic print tiling from `computePrintTiles`)
 * into a vector PDF byte buffer (`%PDF-...`).
 *
 * - In the browser, renders crisp SVG tiles via `svg2pdf.js`.
 * - In Node/Vitest (or if `svg2pdf.js` fails), falls back to native `jsPDF` vector drawing.
 */
export async function exportDocumentToPdf(
  doc: VDocument,
  options?: PdfExportOptions,
): Promise<Uint8Array> {
  const includeBackground = options?.includeBackground ?? true;

  let targetPages: VPage[];
  if (options?.pageIds && options.pageIds.length > 0) {
    const pageById = new Map<number, VPage>();
    for (const p of doc.pages) {
      pageById.set(p.id, p);
    }
    targetPages = options.pageIds
      .map((id) => pageById.get(id))
      .filter((p): p is VPage => p !== undefined);
  } else {
    const foreground = doc.pages.filter((p) => !p.isBackground);
    targetPages = foreground.length > 0 ? foreground : doc.pages;
  }

  if (targetPages.length === 0) {
    const emptyPdf = new jsPDF({
      unit: 'in',
      format: [DEFAULT_PAPER_WIDTH, DEFAULT_PAPER_HEIGHT],
      orientation: 'portrait',
    });
    return new Uint8Array(emptyPdf.output('arraybuffer'));
  }

  const canUseSvg2Pdf = isBrowserSvg2PdfAvailable();
  let svg2pdfFn:
    | ((
        element: Element,
        pdf: jsPDF,
        opts?: { x?: number; y?: number; width?: number; height?: number },
      ) => Promise<jsPDF>)
    | null = null;

  if (canUseSvg2Pdf) {
    try {
      const mod = await import('svg2pdf.js');
      if (typeof mod.svg2pdf === 'function') {
        svg2pdfFn = mod.svg2pdf;
      }
    } catch {
      svg2pdfFn = null;
    }
  }

  let pdf: jsPDF | null = null;

  for (const page of targetPages) {
    const plan = computePrintTiles(page, options?.tiling);
    const orientation: 'landscape' | 'portrait' =
      plan.paperWidth > plan.paperHeight ? 'landscape' : 'portrait';
    const marginLeft = Math.max(
      0,
      options?.tiling?.marginLeftIn ?? readPageNum(page, 'PageLeftMargin', 0.25),
    );
    const marginTop = Math.max(
      0,
      options?.tiling?.marginTopIn ?? readPageNum(page, 'PageTopMargin', 0.25),
    );
    const marginBottom = Math.max(
      0,
      options?.tiling?.marginBottomIn ?? readPageNum(page, 'PageBottomMargin', 0.25),
    );

    for (const tile of plan.tiles) {
      if (pdf === null) {
        pdf = new jsPDF({
          unit: 'in',
          format: [plan.paperWidth, plan.paperHeight],
          orientation,
        });
      } else {
        pdf.addPage([plan.paperWidth, plan.paperHeight], orientation);
      }

      let renderedWithSvg2Pdf = false;
      if (svg2pdfFn && typeof DOMParser !== 'undefined') {
        try {
          const svgStr = renderPageToSvgString(doc, page, {
            includeBackground,
            dpi: DEFAULT_DPI,
            forPrint: true,
            clipRect: {
              x: tile.x,
              y: tile.y,
              width: tile.width,
              height: tile.height,
            },
          });
          const parsed = new DOMParser().parseFromString(svgStr, 'image/svg+xml');
          const svgEl = parsed.documentElement;
          if (svgEl && svgEl.nodeName.toLowerCase() === 'svg') {
            await svg2pdfFn(svgEl, pdf, {
              x: marginLeft,
              y: marginTop,
              width: plan.printableWidth,
              height: plan.printableHeight,
            });
            renderedWithSvg2Pdf = true;
          }
        } catch {
          renderedWithSvg2Pdf = false;
        }
      }

      if (!renderedWithSvg2Pdf) {
        const mapPageToPdf = (pt: Point2D): Point2D => ({
          x: marginLeft + (pt.x - tile.x) * plan.scale,
          y: marginTop + (tile.y + tile.height - pt.y) * plan.scale,
        });

        pdf.saveGraphicsState();
        pdf.rect(marginLeft, marginTop, plan.printableWidth, plan.printableHeight, null);
        pdf.clip();
        pdf.discardPath();

        drawPageTreeToJsPdf(pdf, doc, page, mapPageToPdf, plan.scale, includeBackground, new Set());

        pdf.restoreGraphicsState();
      }

      drawPdfHeaderFooter(
        pdf,
        plan,
        marginTop,
        marginBottom,
        options?.headerText,
        options?.footerText,
      );
    }
  }

  return new Uint8Array(pdf!.output('arraybuffer'));
}

/**
 * Browser helper: rasterize an SVG string into a PNG data URL via `Image` and `<canvas>`.
 * Throws an error if called outside a browser environment.
 */
export async function exportPageToPngDataUrl(
  svgString: string,
  widthPx: number,
  heightPx: number,
): Promise<string> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    throw new Error('exportPageToPngDataUrl requires a browser environment with DOM and Canvas.');
  }

  const targetW = Math.max(1, Math.round(widthPx));
  const targetH = Math.max(1, Math.round(heightPx));

  return new Promise<string>((resolve, reject) => {
    const img = new Image();
    let objectUrl: string | null = null;

    const cleanup = (): void => {
      if (objectUrl && typeof URL !== 'undefined' && typeof URL.revokeObjectURL === 'function') {
        URL.revokeObjectURL(objectUrl);
        objectUrl = null;
      }
    };

    img.onload = (): void => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = targetW;
        canvas.height = targetH;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          cleanup();
          reject(new Error('Failed to acquire 2D canvas context for PNG export.'));
          return;
        }
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, targetW, targetH);
        ctx.drawImage(img, 0, 0, targetW, targetH);
        const dataUrl = canvas.toDataURL('image/png');
        cleanup();
        resolve(dataUrl);
      } catch (err) {
        cleanup();
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    };

    img.onerror = (): void => {
      cleanup();
      reject(new Error('Failed to decode SVG image for PNG rasterization.'));
    };

    if (typeof Blob !== 'undefined' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
      const blob = new Blob([svgString], { type: 'image/svg+xml;charset=utf-8' });
      objectUrl = URL.createObjectURL(blob);
      img.src = objectUrl;
    } else {
      img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgString)}`;
    }
  });
}
