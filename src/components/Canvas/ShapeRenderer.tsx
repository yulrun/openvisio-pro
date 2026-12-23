import {
  memo,
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type ReactNode,
} from 'react';
import {
  computeDimensionGeometry,
  isDimensionShape,
} from '@/core/document/dimensions';
import { VISIO_STANDARD_COLORS } from '@/core/document/factory';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import {
  type ConnectionPointInPage,
  type GlueTarget,
} from '@/core/geometry/snapGlue';
import {
  applyMatrix,
  findShapeChain,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
  visioMatrixToSvgTransform,
  type Matrix2D,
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
  resolveShapeCell,
} from '@/core/shapesheet/inheritance';
import { SCREEN_DPI, formatVisioFieldValue, visioToScreen } from '@/core/units/units';
import type { SelectedConnectionPoint } from '@/store/useEditorStore';
import type { ActiveTool, VDocument, VPage, VRow, VSection, VShape } from '@/types/visio';

// ---------------------------------------------------------------------------
// Exported Pure Helpers (shared with SelectionOverlay & Viewport)
// ---------------------------------------------------------------------------

export interface LayerRuntimeState {
  visible: boolean;
  locked: boolean;
  colorOverride?: string;
  opacity: number;
}

export interface ConnectorRouteData {
  shapeId: number;
  begin: Point2D;
  end: Point2D;
  style: RouteStyle;
  waypoints: Point2D[];
  svgPath: string;
}

export interface PageSpaceConnectorRoute {
  shapeId: number;
  begin: Point2D;
  end: Point2D;
  style: RouteStyle;
  waypoints: Point2D[];
  jumps: LineJump[];
  jumpStyle: 'arc' | 'gap';
  cornerRadius: number;
  /** True when rendering the shape's exact Geometry:0 path instead of dynamic A* routing. */
  useGeometryPath: boolean;
  /** Source shape & local-to-page matrix used for complex (multi-subpath or curved) Geometry:0 paths. */
  geometryShape?: VShape;
  geometryMatrix?: Matrix2D;
  geometryComplex?: boolean;
}

interface PageSpaceRouteCache {
  entries: PageSpaceConnectorRoute[];
  byId: Map<number, PageSpaceConnectorRoute>;
}

const EMPTY_IDS: readonly number[] = [];

const pageSpaceRouteCache = new WeakMap<
  VDocument,
  WeakMap<VPage, Map<string, PageSpaceRouteCache>>
>();

function getPrimaryGeometryInfo(
  doc: VDocument,
  shape: VShape,
): { section: VSection; activeRows: VRow[] } | null {
  const effSections = resolveEffectiveSections(doc, shape);
  const geom0 =
    effSections['Geometry:0']?.section ??
    effSections.Geometry0?.section ??
    Object.values(effSections).find(
      (entry) => entry.section.name === 'Geometry' && (entry.section.index ?? 0) === 0,
    )?.section;
  if (!geom0) return null;

  const activeRows = geom0.rows
    .map((row, pos) => ({
      row,
      sortKey: typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : pos + 1,
      pos,
    }))
    .filter((entry) => !entry.row.del)
    .sort((a, b) => (a.sortKey !== b.sortKey ? a.sortKey - b.sortKey : a.pos - b.pos))
    .map((entry) => entry.row);

  return { section: geom0, activeRows };
}

/**
 * Determine whether a 1-D connector requires dynamic A* / style-based routing
 * versus faithfully rendering its pre-drawn `Geometry:0` SVG path directly.
 */
export function needsDynamicRouting(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  geomInfo?: { section: VSection; activeRows: VRow[] } | null,
  gluedFromSheetIds?: ReadonlySet<number>,
): boolean {
  // 1. Stored manual bend waypoints always use dynamic routing
  const storedRaw = shape.sheet.sections.User?.rows.find(
    (r) => !r.del && r.name === 'RouteWaypoints',
  )?.cells.Value?.value;
  if (parseStoredWaypoints(storedRaw)) {
    return true;
  }

  // 2. Inspect Geometry:0
  const geom = geomInfo === undefined ? getPrimaryGeometryInfo(doc, shape) : geomInfo;
  const activeRows = geom?.activeRows ?? [];

  // Missing or empty Geometry:0 has nothing to render directly -> synthesize route
  if (activeRows.length === 0) {
    return true;
  }

  // Multi-segment (> 2 active rows) or curved 2-row geometry -> render exact Geometry:0
  const isTrivialStub =
    activeRows.length <= 2 &&
    activeRows.every((r) => r.type === 'MoveTo' || r.type === 'LineTo');
  if (!isTrivialStub) {
    return false;
  }

  // 3. Trivial 2-point stub: route dynamically only if glued, newly created, or explicitly styled
  const isGlued = gluedFromSheetIds
    ? gluedFromSheetIds.has(shape.id)
    : page.connects.some((c) => c.fromSheet === shape.id);
  if (isGlued) {
    return true;
  }

  if (doc.metadata.sourceFormat === 'new') {
    return true;
  }

  const localRouteStyle = readNumericFromCell(shape.sheet.cells.ShapeRouteStyle);
  if (localRouteStyle !== null && localRouteStyle > 0) {
    return true;
  }

  const localRouteExt = readNumericFromCell(shape.sheet.cells.ConLineRouteExt);
  if (localRouteExt !== null && localRouteExt > 0) {
    return true;
  }

  return false;
}

export function isConnectorShape(shape: VShape, doc?: VDocument): boolean {
  const objType = doc ? resolveShapeCell(doc, shape, 'ObjType')?.cell : shape.sheet.cells.ObjType;
  return objType?.numericValue === 2 || objType?.value === '2';
}

export function getResolvedNumber(
  doc: VDocument,
  shape: VShape,
  cellName: string,
  fallback = 0,
): number {
  const resolved = resolveShapeCell(doc, shape, cellName);
  if (!resolved) return fallback;
  const { cell } = resolved;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const parsed = Number(cell.value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

/**
 * Like `getResolvedNumber`, but treats Visio factory defaults (`origin === 'default'`)
 * as unset and returns `fallback`. Critical for dimension-dependent cells like
 * `TxtPinX`, `TxtPinY`, `TxtWidth`, `TxtHeight`, `TxtLocPinX`, `TxtLocPinY` whose
 * static factory defaults are `0` rather than `Width*0.5` / `Width*1`.
 */
export function getResolvedNonDefaultNumber(
  doc: VDocument,
  shape: VShape,
  cellName: string,
  fallback: number,
): number {
  const resolved = resolveShapeCell(doc, shape, cellName);
  if (!resolved || resolved.origin === 'default') return fallback;
  const { cell } = resolved;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const parsed = Number(cell.value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

const VISIO_FONT_FALLBACK_STACK =
  ', "Segoe UI", -apple-system, BlinkMacSystemFont, Helvetica, Arial, sans-serif';
const CALIBRI_FONT_FALLBACK_STACK =
  'Calibri, Carlito, "Liberation Sans", "Segoe UI", Arial, sans-serif';

export function resolveVisioFontFamily(
  doc: VDocument,
  fontCell: { value?: string; numericValue?: number } | undefined,
): string {
  const raw = fontCell?.value?.trim() ?? '';
  let base = '';
  if (raw) {
    const lower = raw.toLowerCase();
    if (lower !== 'themed' && lower !== 'inh') {
      if (/^\d+$/.test(raw)) {
        const id = Number(raw);
        base = doc.faceNames[id] ?? '';
      } else {
        base = raw.replace(/^"+|"+$/g, '');
      }
    }
  } else if (
    typeof fontCell?.numericValue === 'number' &&
    Number.isFinite(fontCell.numericValue)
  ) {
    const id = Math.round(fontCell.numericValue);
    base = doc.faceNames[id] ?? '';
  }
  const lowerBase = base.trim().toLowerCase();
  if (!base.trim() || lowerBase === 'themed' || lowerBase === 'inh') {
    base = 'Calibri';
  }
  const clean = base.trim();
  if (clean.toLowerCase() === 'calibri') {
    return CALIBRI_FONT_FALLBACK_STACK;
  }
  const quoted =
    /\s/.test(clean) && !clean.startsWith('"') && !clean.startsWith("'")
      ? `"${clean}"`
      : clean;
  return `${quoted}${VISIO_FONT_FALLBACK_STACK}`;
}

export function getResolvedString(
  doc: VDocument,
  shape: VShape,
  cellName: string,
  fallback = '',
): string {
  const resolved = resolveShapeCell(doc, shape, cellName);
  return resolved ? resolved.cell.value : fallback;
}

export function getResolvedBoolean(
  doc: VDocument,
  shape: VShape,
  cellName: string,
): boolean {
  const resolved = resolveShapeCell(doc, shape, cellName);
  if (!resolved) return false;
  const { cell } = resolved;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue !== 0;
  }
  const lower = cell.value.trim().toLowerCase();
  if (lower === 'true' || lower === '1') return true;
  if (lower === 'false' || lower === '0' || lower === '') return false;
  const parsed = Number(lower);
  return Number.isFinite(parsed) && parsed !== 0;
}

export function resolveVisioColor(
  raw: string | undefined,
  colors: Record<number, string>,
  fallback: string,
): string {
  if (!raw) return fallback;
  const trimmed = raw.trim();
  if (!trimmed) return fallback;

  const lower = trimmed.toLowerCase();
  if (lower === 'themed' || lower === 'inh') {
    return fallback;
  }

  // Handle RGB(r, g, b) formula string (with optional spaces)
  const rgbMatch = /^RGB\s*\(\s*([-\d.]+)\s*,\s*([-\d.]+)\s*,\s*([-\d.]+)\s*\)$/i.exec(trimmed);
  if (rgbMatch) {
    return `rgb(${rgbMatch[1]}, ${rgbMatch[2]}, ${rgbMatch[3]})`;
  }

  if (
    /^#[0-9a-f]{3}$/i.test(trimmed) ||
    /^#[0-9a-f]{6}$/i.test(trimmed) ||
    /^#[0-9a-f]{8}$/i.test(trimmed) ||
    lower.startsWith('rgb(') ||
    lower.startsWith('rgba(')
  ) {
    return trimmed;
  }

  // Handle Visio indexed color (0..23+)
  if (/^\d+$/.test(trimmed)) {
    const idx = Number(trimmed);
    const entry = colors[idx] ?? VISIO_STANDARD_COLORS[idx];
    if (entry && entry.toLowerCase() !== 'themed') {
      return entry;
    }
  }

  return fallback;
}

function normalizeOpacityFromTrans(rawTrans: number): number {
  if (!Number.isFinite(rawTrans) || rawTrans <= 0) return 1;
  const normalized = rawTrans > 1 ? Math.min(1, rawTrans / 100) : Math.min(1, rawTrans);
  return Math.max(0, 1 - normalized);
}

export interface ParsedLayerRow {
  visible: boolean;
  locked: boolean;
  colorOverride?: string;
  opacity: number;
}

function buildLayerMap(page: VPage, doc: VDocument): Map<number, ParsedLayerRow> {
  const map = new Map<number, ParsedLayerRow>();
  const section = page.sheet.sections.Layer;
  if (!section) return map;

  section.rows.forEach((row, pos) => {
    const idx = typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : pos;
    const visRaw = row.cells.Visible?.value?.trim() ?? '1';
    const visible = visRaw !== '0' && visRaw.toLowerCase() !== 'false';
    const lockRaw = row.cells.Lock?.value?.trim() ?? '0';
    const locked = lockRaw === '1' || lockRaw.toLowerCase() === 'true';

    // Layer Color sentinel 255 means "no color override" in Visio.
    const rawColor = row.cells.Color?.value?.trim() ?? '';
    let colorOverride: string | undefined;
    if (
      rawColor &&
      rawColor !== '255' &&
      (rawColor.startsWith('#') || rawColor.startsWith('rgb'))
    ) {
      colorOverride = resolveVisioColor(rawColor, doc.colors, rawColor);
    }

    const transRaw =
      row.cells.ColorTrans?.numericValue ?? Number(row.cells.ColorTrans?.value ?? '0');
    const opacity = normalizeOpacityFromTrans(Number.isFinite(transRaw) ? transRaw : 0);

    map.set(idx, { visible, locked, colorOverride, opacity });
  });

  return map;
}

export function getShapeLayerState(
  shape: VShape,
  page: VPage,
  doc: VDocument,
  layerMap?: Map<number, ParsedLayerRow>,
): LayerRuntimeState {
  const raw = resolveShapeCell(doc, shape, 'LayerMember')?.cell.value?.trim() ?? '';
  if (!raw) {
    return { visible: true, locked: false, opacity: 1 };
  }
  const map = layerMap ?? buildLayerMap(page, doc);
  const indices = raw
    .split(';')
    .map((p) => Number(p.trim()))
    .filter((n) => Number.isInteger(n) && n >= 0);

  if (indices.length === 0) {
    return { visible: true, locked: false, opacity: 1 };
  }

  const matched = indices
    .map((i) => map.get(i))
    .filter((entry): entry is ParsedLayerRow => entry !== undefined);

  if (matched.length === 0) {
    return { visible: true, locked: false, opacity: 1 };
  }

  const visible = matched.some((entry) => entry.visible);
  const locked = matched.some((entry) => entry.locked);
  const colorEntry = matched.find((entry) => entry.colorOverride !== undefined);
  const opacity = matched.reduce((acc, entry) => Math.min(acc, entry.opacity), 1);

  return {
    visible,
    locked,
    colorOverride: colorEntry?.colorOverride,
    opacity,
  };
}

export function getShapeRouteStyle(
  doc: VDocument,
  shape: VShape,
  fallback: RouteStyle = 'orthogonal',
): RouteStyle {
  const ext = getResolvedNumber(doc, shape, 'ConLineRouteExt', 0);
  if (ext === 2) return 'curved';

  const routeStyle = getResolvedNumber(doc, shape, 'ShapeRouteStyle', -1);
  if (routeStyle === 1 || routeStyle === 6) return 'straight';
  if (routeStyle === 2) return 'curved';
  if (routeStyle === 16 || routeStyle === 0 || routeStyle === 17) return 'orthogonal';
  return fallback;
}

export function getConnectorEndpoints(doc: VDocument, shape: VShape): { begin: Point2D; end: Point2D } {
  return {
    begin: {
      x: getResolvedNumber(doc, shape, 'BeginX', 0),
      y: getResolvedNumber(doc, shape, 'BeginY', 0),
    },
    end: {
      x: getResolvedNumber(doc, shape, 'EndX', 0),
      y: getResolvedNumber(doc, shape, 'EndY', 0),
    },
  };
}

function readNumericFromCell(cell: { numericValue?: number; value?: string } | undefined): number | null {
  if (!cell) return null;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (!trimmed) return null;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? parsed : null;
}

/**
 * Extract active connection points from the target shape in `shapeChain` including
 * Master-inherited `Connection` rows, transformed into Visio page inches (Y-up).
 */
export function getInheritedShapeConnectionPointsInPage(
  doc: VDocument,
  shapeChain: readonly VShape[],
): ConnectionPointInPage[] {
  if (shapeChain.length === 0) return [];
  const target = shapeChain[shapeChain.length - 1];
  const effectiveSections = resolveEffectiveSections(doc, target);
  const section =
    effectiveSections.Connection?.section ??
    Object.values(effectiveSections).find((entry) => entry.section.name === 'Connection')?.section;
  if (!section || section.rows.length === 0) return [];

  const matrix = getShapeLocalToPageMatrix(shapeChain, doc);
  const result: ConnectionPointInPage[] = [];

  for (let i = 0; i < section.rows.length; i += 1) {
    const row = section.rows[i];
    if (row.del) continue;

    const x = readNumericFromCell(row.cells.X);
    const y = readNumericFromCell(row.cells.Y);
    if (x === null || y === null) continue;

    const rowIndex = typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : i + 1;
    const pt = applyMatrix(matrix, { x, y });
    const entry: ConnectionPointInPage = {
      index: rowIndex,
      point: { x: Object.is(pt.x, -0) ? 0 : pt.x, y: Object.is(pt.y, -0) ? 0 : pt.y },
      cellName: `Connections.X${rowIndex}`,
      toPart: 100 + rowIndex,
    };
    if (row.name !== undefined) {
      entry.rowName = row.name;
    }
    result.push(entry);
  }

  return result;
}

function getFirstActiveSectionRow(section: VSection | undefined): VRow | undefined {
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

function findPropertyRowByName(
  shape: VShape,
  propName: string,
  doc?: VDocument,
): VRow | undefined {
  const section = doc
    ? (resolveEffectiveSections(doc, shape).Property?.section ??
       Object.values(resolveEffectiveSections(doc, shape)).find(
         (entry) => entry.section.name === 'Property',
       )?.section)
    : shape.sheet.sections.Property;
  if (!section) return undefined;
  const lower = propName.toLowerCase();
  return section.rows.find(
    (r) => !r.del && (r.name?.toLowerCase() === lower || r.cells.Label?.value?.toLowerCase() === lower),
  );
}

export function resolveFieldText(shape: VShape, fldIndex: number, doc?: VDocument): string {
  const effectiveSections = doc ? resolveEffectiveSections(doc, shape) : null;
  const fieldSec = effectiveSections
    ? (effectiveSections.Field?.section ??
       Object.values(effectiveSections).find((entry) => entry.section.name === 'Field')?.section)
    : shape.sheet.sections.Field;
  const rowCandidate = fieldSec
    ? (fieldSec.rows.find((r) => !r.del && r.index === fldIndex) ?? fieldSec.rows[fldIndex])
    : undefined;
  const activeFieldRow = rowCandidate && !rowCandidate.del ? rowCandidate : undefined;

  const valCell = doc
    ? (resolveShapeCell(doc, shape, 'Value', 'Field', fldIndex)?.cell ?? activeFieldRow?.cells.Value)
    : activeFieldRow?.cells.Value;
  const fmtCell = doc
    ? (resolveShapeCell(doc, shape, 'Format', 'Field', fldIndex)?.cell ?? activeFieldRow?.cells.Format)
    : activeFieldRow?.cells.Format;
  const typeCell = doc
    ? (resolveShapeCell(doc, shape, 'Type', 'Field', fldIndex)?.cell ?? activeFieldRow?.cells.Type)
    : activeFieldRow?.cells.Type;

  const formatPicture = fmtCell?.value;
  const fieldTypeNum =
    typeof typeCell?.numericValue === 'number' && Number.isFinite(typeCell.numericValue)
      ? typeCell.numericValue
      : typeCell?.value !== undefined &&
          typeCell.value.trim() !== '' &&
          Number.isFinite(Number(typeCell.value))
        ? Number(typeCell.value)
        : undefined;

  if (valCell) {
    const propMatch = /Prop\.([A-Za-z0-9_]+)/i.exec(valCell.formula ?? '');
    if (propMatch) {
      const propRow = findPropertyRowByName(shape, propMatch[1], doc);
      if (propRow?.cells.Value?.value) {
        return formatVisioFieldValue(
          propRow.cells.Value.value,
          formatPicture,
          fieldTypeNum,
          propRow.cells.Value.unit ?? valCell.unit,
        );
      }
    }
    if (valCell.value) {
      return formatVisioFieldValue(valCell.value, formatPicture, fieldTypeNum, valCell.unit);
    }
  }

  const propSec = effectiveSections
    ? (effectiveSections.Property?.section ??
       Object.values(effectiveSections).find((entry) => entry.section.name === 'Property')?.section)
    : shape.sheet.sections.Property;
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

export function getShapeDisplayText(shape: VShape, doc?: VDocument): string {
  const runs =
    shape.text && shape.text.length > 0
      ? shape.text
      : doc
        ? findMasterShape(doc, shape)?.text
        : undefined;
  if (!runs || runs.length === 0) return '';
  return runs
    .map((run) => {
      if (run.fld !== undefined) {
        const resolved = resolveFieldText(shape, run.fld, doc);
        if (resolved) return resolved;
        if (doc) {
          const direct = resolveShapeCell(doc, shape, 'Value', 'Field', run.fld)?.cell.value;
          if (direct !== undefined && direct !== '') return direct;
        }
        return run.text;
      }
      return run.text;
    })
    .join('');
}

function getDashArray(pattern: number, strokeWidthPx: number): string | undefined {
  const w = Math.max(1, strokeWidthPx);
  switch (pattern) {
    case 0:
    case 1:
      return undefined;
    case 2:
      return `${w * 4} ${w * 2.5}`;
    case 3:
      return `${w * 1.1} ${w * 2.2}`;
    case 4:
      return `${w * 4.5} ${w * 2} ${w * 1.1} ${w * 2}`;
    case 5:
      return `${w * 4.5} ${w * 1.8} ${w * 1.1} ${w * 1.6} ${w * 1.1} ${w * 1.6}`;
    case 6:
      return `${w * 7} ${w * 2.5}`;
    case 9:
      return `${w * 2.5} ${w * 1.8}`;
    case 23:
      return `${w * 2} ${w * 1.5}`;
    default:
      return pattern > 1 ? `${w * 4} ${w * 2}` : undefined;
  }
}

function getLineCap(capCode: number): 'round' | 'square' | 'butt' {
  if (capCode === 1) return 'square';
  if (capCode === 2) return 'butt';
  return 'round';
}

function inferOutwardDirection(
  shapeChain: readonly VShape[] | null,
  point: Point2D,
  doc?: VDocument,
): Point2D | undefined {
  if (!shapeChain || shapeChain.length === 0) return undefined;
  const bbox = getShapeBoundingBoxInPage(shapeChain, doc);
  const cx = bbox.x + bbox.width * 0.5;
  const cy = bbox.y + bbox.height * 0.5;
  const dx = point.x - cx;
  const dy = point.y - cy;
  const halfW = Math.max(0.01, bbox.width * 0.5);
  const halfH = Math.max(0.01, bbox.height * 0.5);
  const nx = dx / halfW;
  const ny = dy / halfH;
  if (Math.abs(nx) < 0.05 && Math.abs(ny) < 0.05) return undefined;
  if (Math.abs(nx) >= Math.abs(ny)) {
    return { x: Math.sign(nx), y: 0 };
  }
  return { x: 0, y: Math.sign(ny) };
}

function getCurvePointAtMid(pts: readonly Point2D[]): Point2D {
  if (pts.length === 0) return { x: 0, y: 0 };
  if (pts.length === 1) return pts[0];
  if (pts.length === 2) {
    return { x: (pts[0].x + pts[1].x) * 0.5, y: (pts[0].y + pts[1].y) * 0.5 };
  }
  if (pts.length === 4) {
    const t = 0.5;
    const mt = 1 - t;
    return {
      x:
        mt * mt * mt * pts[0].x +
        3 * mt * mt * t * pts[1].x +
        3 * mt * t * t * pts[2].x +
        t * t * t * pts[3].x,
      y:
        mt * mt * mt * pts[0].y +
        3 * mt * mt * t * pts[1].y +
        3 * mt * t * t * pts[2].y +
        t * t * t * pts[3].y,
    };
  }

  let totalLen = 0;
  const segLens: number[] = [];
  for (let i = 0; i < pts.length - 1; i += 1) {
    const len = Math.hypot(pts[i + 1].x - pts[i].x, pts[i + 1].y - pts[i].y);
    segLens.push(len);
    totalLen += len;
  }
  let target = totalLen * 0.5;
  for (let i = 0; i < segLens.length; i += 1) {
    if (target <= segLens[i] || i === segLens.length - 1) {
      const t = segLens[i] > 1e-6 ? target / segLens[i] : 0.5;
      return {
        x: pts[i].x + (pts[i + 1].x - pts[i].x) * t,
        y: pts[i].y + (pts[i + 1].y - pts[i].y) * t,
      };
    }
    target -= segLens[i];
  }
  return pts[Math.floor(pts.length / 2)];
}

export interface ConnectorTextAnchor {
  pinPage: Point2D;
  centerPage: Point2D;
  widthIn: number;
  heightIn: number;
  angleRad: number;
  hasExplicitPin: boolean;
  matrix: Matrix2D;
}

export function computeConnectorTextAnchor(
  doc: VDocument,
  shape: VShape,
  shapeChain: readonly VShape[],
  route?: ConnectorRouteData,
): ConnectorTextAnchor {
  const matrix = getShapeLocalToPageMatrix(shapeChain, doc);
  const params = getShapeTransformParams(shape, doc);
  const tx = resolveShapeCell(doc, shape, 'TxtPinX');
  const ty = resolveShapeCell(doc, shape, 'TxtPinY');
  const hasExplicitPin =
    (tx?.origin !== undefined && tx.origin !== 'default') ||
    (ty?.origin !== undefined && ty.origin !== 'default');

  const widthIn = Math.max(
    0.05,
    Math.abs(
      getResolvedNonDefaultNumber(doc, shape, 'TxtWidth', Math.max(1.5, Math.abs(params.width))),
    ),
  );
  const heightIn = Math.max(
    0.05,
    Math.abs(
      getResolvedNonDefaultNumber(doc, shape, 'TxtHeight', Math.max(0.35, Math.abs(params.height))),
    ),
  );
  const txtAngle = getResolvedNonDefaultNumber(doc, shape, 'TxtAngle', 0);

  let pinPage: Point2D;
  let centerPage: Point2D;
  let angleRad: number;

  if (hasExplicitPin) {
    const txtPinX = getResolvedNonDefaultNumber(doc, shape, 'TxtPinX', params.width * 0.5);
    const txtPinY = getResolvedNonDefaultNumber(doc, shape, 'TxtPinY', params.height * 0.5);
    pinPage = applyMatrix(matrix, { x: txtPinX, y: txtPinY });

    const txtLocPinX = getResolvedNonDefaultNumber(doc, shape, 'TxtLocPinX', widthIn * 0.5);
    const txtLocPinY = getResolvedNonDefaultNumber(doc, shape, 'TxtLocPinY', heightIn * 0.5);
    const offX = widthIn * 0.5 - txtLocPinX;
    const offY = heightIn * 0.5 - txtLocPinY;
    const cosA = Math.cos(txtAngle);
    const sinA = Math.sin(txtAngle);
    const localCenterX = txtPinX + offX * cosA - offY * sinA;
    const localCenterY = txtPinY + offX * sinA + offY * cosA;

    centerPage = applyMatrix(matrix, { x: localCenterX, y: localCenterY });

    const rotAxis = applyMatrix(matrix, { x: localCenterX + 1, y: localCenterY });
    const det = matrix.a * matrix.d - matrix.b * matrix.c;
    const shapeRotRad = Math.atan2(rotAxis.y - centerPage.y, rotAxis.x - centerPage.x);
    let effectiveRad = shapeRotRad + txtAngle;
    if (det < 0 && Math.cos(effectiveRad) < -1e-4) {
      effectiveRad += Math.PI;
    }
    angleRad = effectiveRad;
  } else {
    if (route && route.waypoints.length >= 2) {
      pinPage = getCurvePointAtMid(route.waypoints);
    } else {
      const localEp = getConnectorEndpoints(doc, shape);
      const parentMat =
        shapeChain.length > 1 ? getShapeLocalToPageMatrix(shapeChain.slice(0, -1), doc) : null;
      const begin = parentMat ? applyMatrix(parentMat, localEp.begin) : localEp.begin;
      const end = parentMat ? applyMatrix(parentMat, localEp.end) : localEp.end;
      pinPage = { x: (begin.x + end.x) * 0.5, y: (begin.y + end.y) * 0.5 };
    }
    centerPage = pinPage;
    angleRad = txtAngle;
  }

  return {
    pinPage,
    centerPage,
    widthIn,
    heightIn,
    angleRad,
    hasExplicitPin,
    matrix,
  };
}

const SEG_AXIS_EPS = 1e-5;

function isHorizontalSegment(a: Point2D, b: Point2D): boolean {
  return Math.abs(a.y - b.y) < SEG_AXIS_EPS && Math.abs(a.x - b.x) >= SEG_AXIS_EPS;
}

function isVerticalSegment(a: Point2D, b: Point2D): boolean {
  return Math.abs(a.x - b.x) < SEG_AXIS_EPS && Math.abs(a.y - b.y) >= SEG_AXIS_EPS;
}

function collectDrawnLinePolylines(
  shapes: readonly VShape[],
  page: VPage,
  doc: VDocument,
  layerMap: Map<number, ParsedLayerRow>,
  ancestors: readonly VShape[],
  out: Point2D[][],
): void {
  for (const s of shapes) {
    if (isConnectorShape(s, doc) || isDimensionShape(s) || s.type === 'Guide') continue;
    const ls = getShapeLayerState(s, page, doc, layerMap);
    if (!ls.visible) continue;

    const chain = [...ancestors, s];
    const effSections = resolveEffectiveSections(doc, s);
    const geom0 =
      effSections['Geometry:0']?.section ??
      effSections.Geometry0?.section ??
      Object.values(effSections).find(
        (entry) => entry.section.name === 'Geometry' && (entry.section.index ?? 0) === 0,
      )?.section;

    if (geom0) {
      const noFillCell = geom0.cells.NoFill;
      const isNoFill =
        (typeof noFillCell?.numericValue === 'number' && noFillCell.numericValue !== 0) ||
        noFillCell?.value?.trim() === '1' ||
        noFillCell?.value?.trim().toLowerCase() === 'true';

      if (isNoFill && geom0.rows.length >= 2) {
        const activeRows = geom0.rows
          .map((row, pos) => ({
            row,
            sortKey: typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : pos + 1,
            pos,
          }))
          .filter((entry) => !entry.row.del)
          .sort((a, b) => (a.sortKey !== b.sortKey ? a.sortKey - b.sortKey : a.pos - b.pos))
          .map((entry) => entry.row);

        const hasOnlyLines =
          activeRows.length >= 2 &&
          activeRows.every((r) => r.type === 'MoveTo' || r.type === 'LineTo') &&
          activeRows.some((r) => r.type === 'LineTo');

        if (hasOnlyLines) {
          const matrix = getShapeLocalToPageMatrix(chain, doc);
          let currentPoly: Point2D[] = [];
          for (const row of activeRows) {
            const lx = row.cells.X?.numericValue ?? Number(row.cells.X?.value ?? 0);
            const ly = row.cells.Y?.numericValue ?? Number(row.cells.Y?.value ?? 0);
            if (!Number.isFinite(lx) || !Number.isFinite(ly)) continue;
            const pagePt = applyMatrix(matrix, { x: lx, y: ly });
            if (row.type === 'MoveTo') {
              if (currentPoly.length >= 2) out.push(currentPoly);
              currentPoly = [pagePt];
            } else {
              currentPoly.push(pagePt);
            }
          }
          if (currentPoly.length >= 2) out.push(currentPoly);
        }
      }
    }

    if (s.shapes.length > 0) {
      collectDrawnLinePolylines(s.shapes, page, doc, layerMap, chain, out);
    }
  }
}

function getLayerVisibilitySignature(layerMap: Map<number, ParsedLayerRow>): string {
  if (layerMap.size === 0) return '';
  const parts: string[] = [];
  for (const [idx, row] of layerMap.entries()) {
    parts.push(`${idx}:${row.visible ? 1 : 0}`);
  }
  parts.sort();
  return parts.join(',');
}

interface RawConnectorEntry {
  shape: VShape;
  begin: Point2D;
  end: Point2D;
  style: RouteStyle;
  waypoints: Point2D[];
  orderIndex: number;
  useGeometryPath: boolean;
  geometryMatrix?: Matrix2D;
  geometryComplex?: boolean;
}

function computePageSpaceRouteCache(
  doc: VDocument,
  page: VPage,
  layerMap?: Map<number, ParsedLayerRow>,
): PageSpaceRouteCache {
  const resolvedLayerMap = layerMap ?? buildLayerMap(page, doc);
  const layerSig = getLayerVisibilitySignature(resolvedLayerMap);

  let docCache = pageSpaceRouteCache.get(doc);
  if (docCache) {
    const pageCache = docCache.get(page);
    const cached = pageCache?.get(layerSig);
    if (cached) {
      return cached;
    }
  }

  // Index connects once in O(C) instead of scanning page.connects per connector
  const gluedFromSheetIds = new Set<number>();
  const beginConnectBySheet = new Map<number, VPage['connects'][number]>();
  const endConnectBySheet = new Map<number, VPage['connects'][number]>();
  for (const c of page.connects) {
    gluedFromSheetIds.add(c.fromSheet);
    if (c.fromCell === 'BeginX' && !beginConnectBySheet.has(c.fromSheet)) {
      beginConnectBySheet.set(c.fromSheet, c);
    } else if (c.fromCell === 'EndX' && !endConnectBySheet.has(c.fromSheet)) {
      endConnectBySheet.set(c.fromSheet, c);
    }
  }

  // Lazily collect obstacles only if at least one orthogonal dynamic connector needs A* routing
  let obstacleShapes: Array<{ id: number; rect: Rect2D; ancestorIds: ReadonlySet<number> }> | null =
    null;
  const ensureObstacles = (): Array<{ id: number; rect: Rect2D; ancestorIds: ReadonlySet<number> }> => {
    if (obstacleShapes !== null) return obstacleShapes;
    const collected: Array<{ id: number; rect: Rect2D; ancestorIds: ReadonlySet<number> }> = [];
    const collectObstacles = (shapes: readonly VShape[], ancestors: readonly VShape[]): void => {
      for (const s of shapes) {
        if (isConnectorShape(s, doc) || isDimensionShape(s) || s.type === 'Guide') continue;
        const layerState = getShapeLayerState(s, page, doc, resolvedLayerMap);
        if (!layerState.visible) continue;
        const chain = ancestors.length === 0 ? [s] : [...ancestors, s];
        if (s.type === 'Group' && s.shapes.length > 0) {
          collectObstacles(s.shapes, chain);
        } else {
          collected.push({
            id: s.id,
            rect: getShapeBoundingBoxInPage(chain, doc),
            ancestorIds: new Set(ancestors.map((a) => a.id)),
          });
          if (s.shapes.length > 0) {
            collectObstacles(s.shapes, chain);
          }
        }
      }
    };
    collectObstacles(page.shapes, []);
    obstacleShapes = collected;
    return collected;
  };

  // Pass 1: collect raw waypoints for all visible connectors (recursively through Groups)
  const rawEntries: RawConnectorEntry[] = [];
  let anyJumpEnabled = false;

  const collectConnectorEntries = (
    shapes: readonly VShape[],
    ancestors: readonly VShape[],
  ): void => {
    for (const s of shapes) {
      if (s.type === 'Guide') continue;
      const layerState = getShapeLayerState(s, page, doc, resolvedLayerMap);
      if (!layerState.visible) continue;

      const chain = ancestors.length === 0 ? [s] : [...ancestors, s];

      if (isConnectorShape(s, doc) && !isDimensionShape(s)) {
        const localEndpoints = getConnectorEndpoints(doc, s);
        const parentMatrix =
          ancestors.length > 0 ? getShapeLocalToPageMatrix(ancestors, doc) : null;
        const begin = parentMatrix
          ? applyMatrix(parentMatrix, localEndpoints.begin)
          : localEndpoints.begin;
        const end = parentMatrix
          ? applyMatrix(parentMatrix, localEndpoints.end)
          : localEndpoints.end;

        const style = getShapeRouteStyle(doc, s, 'orthogonal');
        const jumpCode = Math.round(getResolvedNumber(doc, s, 'ConLineJumpCode', 0));
        if (jumpCode !== 1) {
          anyJumpEnabled = true;
        }

        const geomInfo = getPrimaryGeometryInfo(doc, s);
        const shouldRoute = needsDynamicRouting(doc, page, s, geomInfo, gluedFromSheetIds);

        if (!shouldRoute && geomInfo && geomInfo.activeRows.length > 0) {
          const shapeMatrix = getShapeLocalToPageMatrix(chain, doc);
          const rows = geomInfo.activeRows;
          const isSinglePolyline =
            rows.length >= 2 &&
            rows[0].type === 'MoveTo' &&
            rows.every((r, idx) =>
              idx === 0 ? r.type === 'MoveTo' : r.type === 'LineTo',
            );

          if (isSinglePolyline) {
            const poly: Point2D[] = [];
            for (const row of rows) {
              const lx = readNumericFromCell(row.cells.X) ?? 0;
              const ly = readNumericFromCell(row.cells.Y) ?? 0;
              poly.push(applyMatrix(shapeMatrix, { x: lx, y: ly }));
            }
            rawEntries.push({
              shape: s,
              begin: poly[0] ?? begin,
              end: poly[poly.length - 1] ?? end,
              style,
              waypoints: poly,
              orderIndex: rawEntries.length,
              useGeometryPath: true,
              geometryComplex: false,
            });
          } else {
            rawEntries.push({
              shape: s,
              begin,
              end,
              style,
              waypoints: [begin, end],
              orderIndex: rawEntries.length,
              useGeometryPath: true,
              geometryMatrix: shapeMatrix,
              geometryComplex: true,
            });
          }
        } else {
          let waypoints: Point2D[];

          if (style === 'orthogonal') {
            const storedRaw = s.sheet.sections.User?.rows.find(
              (r) => !r.del && r.name === 'RouteWaypoints',
            )?.cells.Value?.value;
            const parsedStored = parseStoredWaypoints(storedRaw);
            const stored =
              parsedStored && parentMatrix
                ? parsedStored.map((pt) => applyMatrix(parentMatrix, pt))
                : parsedStored;

            if (stored) {
              waypoints = reanchorOrthogonalWaypoints(stored, begin, end);
            } else {
              const beginConnect = beginConnectBySheet.get(s.id);
              const endConnect = endConnectBySheet.get(s.id);
              const excludeIds = new Set<number>();
              if (beginConnect) excludeIds.add(beginConnect.toSheet);
              if (endConnect) excludeIds.add(endConnect.toSheet);

              const obstacles = ensureObstacles()
                .filter((o) => !excludeIds.has(o.id))
                .map((o) => o.rect);

              const beginChain = beginConnect
                ? findShapeChain(page.shapes, beginConnect.toSheet)
                : null;
              const endChain = endConnect
                ? findShapeChain(page.shapes, endConnect.toSheet)
                : null;

              waypoints = routeConnector(begin, end, {
                style,
                obstacles,
                beginDir: inferOutwardDirection(beginChain, begin, doc),
                endDir: inferOutwardDirection(endChain, end, doc),
              });
            }
          } else {
            const beginConnect = beginConnectBySheet.get(s.id);
            const endConnect = endConnectBySheet.get(s.id);
            const beginChain = beginConnect
              ? findShapeChain(page.shapes, beginConnect.toSheet)
              : null;
            const endChain = endConnect
              ? findShapeChain(page.shapes, endConnect.toSheet)
              : null;

            waypoints = routeConnector(begin, end, {
              style,
              beginDir: inferOutwardDirection(beginChain, begin, doc),
              endDir: inferOutwardDirection(endChain, end, doc),
            });
          }

          rawEntries.push({
            shape: s,
            begin,
            end,
            style,
            waypoints,
            orderIndex: rawEntries.length,
            useGeometryPath: false,
          });
        }
      }

      if (s.shapes.length > 0) {
        collectConnectorEntries(s.shapes, chain);
      }
    }
  };

  collectConnectorEntries(page.shapes, []);

  // Collect 1-D drawn lines only if any visible connector actually has line jumps enabled
  const drawnLines: Point2D[][] = [];
  if (anyJumpEnabled && rawEntries.length > 0) {
    collectDrawnLinePolylines(page.shapes, page, doc, resolvedLayerMap, [], drawnLines);
  }

  // Pass 2: compute reliable 'u' line jumps across all polyline connectors and drawn lines
  const JUMP_RADIUS = 0.09;
  const cachedEntries: PageSpaceConnectorRoute[] = [];
  const byId = new Map<number, PageSpaceConnectorRoute>();

  for (const entry of rawEntries) {
    const {
      shape: s,
      begin,
      end,
      style,
      waypoints,
      orderIndex,
      useGeometryPath,
      geometryMatrix,
      geometryComplex,
    } = entry;
    const jumpCode = Math.round(getResolvedNumber(doc, s, 'ConLineJumpCode', 0));
    const jumpEnabled = jumpCode !== 1;
    const jumpStyleCode = Math.round(getResolvedNumber(doc, s, 'ConLineJumpStyle', 0));
    const jumpStyle: 'arc' | 'gap' = jumpStyleCode === 2 ? 'gap' : 'arc';
    const cornerRadius = Math.max(0, getResolvedNumber(doc, s, 'Rounding', 0));

    let jumps: LineJump[] = [];

    const effectiveJumpStyle: RouteStyle =
      useGeometryPath && style === 'curved' ? 'straight' : style;

    if (
      jumpEnabled &&
      !geometryComplex &&
      (effectiveJumpStyle === 'orthogonal' || effectiveJumpStyle === 'straight') &&
      waypoints.length >= 2
    ) {
      if (effectiveJumpStyle === 'orthogonal') {
        const allOtherConnectorPaths: Point2D[][] = [];
        const verticalCandidateSegs: Point2D[][] = [];

        for (const other of rawEntries) {
          if (other.shape.id === s.id || other.geometryComplex) continue;
          const otherStyle: RouteStyle =
            other.useGeometryPath && other.style === 'curved' ? 'straight' : other.style;
          if (otherStyle !== 'orthogonal' && otherStyle !== 'straight') continue;
          allOtherConnectorPaths.push(other.waypoints);

          if (otherStyle === 'orthogonal') {
            if (other.orderIndex < orderIndex) {
              for (let k = 0; k < other.waypoints.length - 1; k += 1) {
                const c = other.waypoints[k];
                const d = other.waypoints[k + 1];
                if (!isHorizontalSegment(c, d)) {
                  verticalCandidateSegs.push([c, d]);
                }
              }
            }
          } else if (other.orderIndex < orderIndex) {
            verticalCandidateSegs.push(other.waypoints);
          }
        }

        const horizOthers: Point2D[][] = [...allOtherConnectorPaths, ...drawnLines];
        const vertOthers: Point2D[][] = [...verticalCandidateSegs, ...drawnLines];

        const perSegJumps: LineJump[] = [];
        for (let i = 0; i < waypoints.length - 1; i += 1) {
          const a = waypoints[i];
          const b = waypoints[i + 1];
          const isHoriz = isHorizontalSegment(a, b);
          const isVert = isVerticalSegment(a, b);
          const others = isHoriz ? horizOthers : isVert ? vertOthers : horizOthers;
          if (others.length === 0) continue;

          const segJumps = detectLineJumps([a, b], others, JUMP_RADIUS);
          for (const jp of segJumps) {
            perSegJumps.push({ ...jp, segmentIndex: i });
          }
        }
        jumps = perSegJumps;
      } else {
        const straightOthers: Point2D[][] = [...drawnLines];
        for (const other of rawEntries) {
          if (other.orderIndex >= orderIndex || other.geometryComplex) continue;
          const otherStyle: RouteStyle =
            other.useGeometryPath && other.style === 'curved' ? 'straight' : other.style;
          if (otherStyle === 'straight') {
            straightOthers.push(other.waypoints);
          } else if (otherStyle === 'orthogonal') {
            for (let k = 0; k < other.waypoints.length - 1; k += 1) {
              const c = other.waypoints[k];
              const d = other.waypoints[k + 1];
              if (!isHorizontalSegment(c, d)) {
                straightOthers.push([c, d]);
              }
            }
          }
        }
        if (straightOthers.length > 0) {
          jumps = detectLineJumps(waypoints, straightOthers, JUMP_RADIUS);
        }
      }
    }

    const cachedEntry: PageSpaceConnectorRoute = {
      shapeId: s.id,
      begin,
      end,
      style,
      waypoints,
      jumps,
      jumpStyle,
      cornerRadius,
      useGeometryPath,
      ...(geometryComplex
        ? { geometryShape: s, geometryMatrix, geometryComplex: true }
        : {}),
    };
    cachedEntries.push(cachedEntry);
    byId.set(s.id, cachedEntry);
  }

  const result: PageSpaceRouteCache = { entries: cachedEntries, byId };
  if (!docCache) {
    docCache = new WeakMap();
    pageSpaceRouteCache.set(doc, docCache);
  }
  let pageCache = docCache.get(page);
  if (!pageCache) {
    pageCache = new Map();
    docCache.set(page, pageCache);
  }
  pageCache.set(layerSig, result);
  return result;
}

function projectRoutesToScreen(
  doc: VDocument,
  cache: PageSpaceRouteCache,
  mapPoint: (pt: Point2D) => Point2D,
): Map<number, ConnectorRouteData> {
  const routes = new Map<number, ConnectorRouteData>();
  for (const entry of cache.entries) {
    let svgPath: string;
    if (
      entry.useGeometryPath &&
      entry.geometryComplex &&
      entry.geometryShape &&
      entry.geometryMatrix
    ) {
      const matrix = entry.geometryMatrix;
      const paths = buildShapePaths(entry.geometryShape, {
        mapPoint: (localPt) => mapPoint(applyMatrix(matrix, localPt)),
        cornerRadius: entry.cornerRadius,
        doc,
      });
      svgPath = paths
        .map((p) => p.d)
        .filter(Boolean)
        .join(' ');
    } else {
      svgPath = buildRoutedConnectorSvgPath(entry.waypoints, {
        style: entry.useGeometryPath && entry.style === 'curved' ? 'straight' : entry.style,
        mapPoint,
        cornerRadius: entry.cornerRadius,
        jumps: entry.jumps,
        jumpStyle: entry.jumpStyle,
      });
    }

    routes.set(entry.shapeId, {
      shapeId: entry.shapeId,
      begin: entry.begin,
      end: entry.end,
      style: entry.style,
      waypoints: entry.waypoints,
      svgPath,
    });
  }
  return routes;
}

/**
 * Retrieve cached page-space connector routes and line jumps (independent of zoom/pan/mapPoint).
 * Cached in WeakMap keyed by `(doc, page, layerVisibilitySignature)`.
 */
export function getCachedPageSpaceConnectorRoutes(
  doc: VDocument,
  page: VPage,
  layerMap?: Map<number, ParsedLayerRow>,
): ReadonlyMap<number, PageSpaceConnectorRoute> {
  return computePageSpaceRouteCache(doc, page, layerMap).byId;
}

/**
 * Compute routed connector waypoints, line jumps, and SVG path strings for every
 * visible 1-D connector on a page. Expensive page-space routing & jump detection
 * are WeakMap-cached by `(doc, page, layerVisibilitySignature)` so zoom/pan/hover
 * perform only cheap screen-space SVG path projection.
 */
export function computePageConnectorRoutes(
  doc: VDocument,
  page: VPage,
  mapPoint: (pt: Point2D) => Point2D,
  layerMap?: Map<number, ParsedLayerRow>,
): Map<number, ConnectorRouteData> {
  const cache = computePageSpaceRouteCache(doc, page, layerMap);
  return projectRoutesToScreen(doc, cache, mapPoint);
}

// ---------------------------------------------------------------------------
// Marker Arrowhead Renderer
// ---------------------------------------------------------------------------

function ArrowMarkerShape({ code, color }: { code: number; color: string }) {
  switch (code) {
    case 1: // Open arrow
      return (
        <path
          d="M 1 1 L 9 5 L 1 9"
          fill="none"
          stroke={color}
          strokeWidth={1.35}
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      );
    case 2: // Triangle
    case 3: // Stealth
    case 4: // Filled Visio arrow
    case 5: // Filled stealth
    case 6:
      return <path d="M 0 1 L 10 5 L 0 9 L 2.2 5 Z" fill={color} />;
    case 10: // Filled circle
      return <circle cx="5" cy="5" r="3.5" fill={color} />;
    case 11: // Hollow circle
      return <circle cx="5" cy="5" r="3.5" fill="#FFFFFF" stroke={color} strokeWidth={1.2} />;
    case 12: // Filled diamond
      return <path d="M 0 5 L 5 1 L 10 5 L 5 9 Z" fill={color} />;
    case 13: // Filled arrow (Visio default connector arrow in legacy files)
      return <path d="M 0 1 L 10 5 L 0 9 Z" fill={color} />;
    default:
      return <path d="M 0 1 L 10 5 L 0 9 Z" fill={color} />;
  }
}

// ---------------------------------------------------------------------------
// Text Block Props & Component
// ---------------------------------------------------------------------------

interface TextStyleResolved {
  fontFamily: string;
  fontSizePx: number;
  color: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  smallCaps: boolean;
  textCase: number;
  horzAlign: number;
  vertAlign: number;
  marginLeft: number;
  marginRight: number;
  marginTop: number;
  marginBottom: number;
}

interface ResolvedCharRunStyle {
  fontFamily: string;
  fontSizePx: number;
  color: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  smallCaps: boolean;
  textCase: number;
}

interface ResolvedParaLayoutStyle {
  horzAlign: number;
  spLineRaw: number;
  spBeforePx: number;
  spAfterPx: number;
  indLeftPx: number;
  indRightPx: number;
}

function findSectionRowByIndex(
  section: VSection | undefined,
  targetIdx: number,
): VRow | undefined {
  if (!section) return undefined;
  const exact = section.rows.find((r) => !r.del && r.index === targetIdx);
  if (exact) return exact;
  const byPos = section.rows[targetIdx];
  if (byPos && !byPos.del) return byPos;
  return getFirstActiveSectionRow(section);
}

function getEffectiveRowCell(
  doc: VDocument,
  shape: VShape,
  sectionName: 'Character' | 'Paragraph',
  rowIndex: number,
  cellName: string,
  row: VRow | undefined,
  fallbackRow: VRow | undefined,
) {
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

function resolveCharStyleForIndex(
  doc: VDocument,
  shape: VShape,
  charSection: VSection | undefined,
  charIdx: number,
  zoom: number,
  colorOverride?: string,
): ResolvedCharRunStyle {
  const baseRow = getFirstActiveSectionRow(charSection);
  const row = findSectionRowByIndex(charSection, charIdx);

  const fontCell = getEffectiveRowCell(doc, shape, 'Character', charIdx, 'Font', row, baseRow);
  const fontFamily = resolveVisioFontFamily(doc, fontCell);

  const sizeCell = getEffectiveRowCell(doc, shape, 'Character', charIdx, 'Size', row, baseRow);
  const sizeInchesRaw = readNumericFromCell(sizeCell);
  const sizeInches = sizeInchesRaw !== null && sizeInchesRaw > 0 ? sizeInchesRaw : 10 / 72;
  const fontSizePx = Math.max(4, sizeInches * SCREEN_DPI * zoom);

  const colorCell = getEffectiveRowCell(doc, shape, 'Character', charIdx, 'Color', row, baseRow);
  const color = colorOverride ?? resolveVisioColor(colorCell?.value, doc.colors, '#1E293B');

  const styleCell = getEffectiveRowCell(doc, shape, 'Character', charIdx, 'Style', row, baseRow);
  const styleBits = Math.round(readNumericFromCell(styleCell) ?? 0);
  const bold = (styleBits & 1) !== 0;
  const italic = (styleBits & 2) !== 0;
  const underline = (styleBits & 4) !== 0;
  const smallCaps = (styleBits & 8) !== 0;

  const caseCell = getEffectiveRowCell(doc, shape, 'Character', charIdx, 'Case', row, baseRow);
  const textCase = Math.round(readNumericFromCell(caseCell) ?? 0);

  return { fontFamily, fontSizePx, color, bold, italic, underline, smallCaps, textCase };
}

function resolveParaStyleForIndex(
  doc: VDocument,
  shape: VShape,
  paraSection: VSection | undefined,
  paraIdx: number,
  zoom: number,
): ResolvedParaLayoutStyle {
  const baseRow = getFirstActiveSectionRow(paraSection);
  const row = findSectionRowByIndex(paraSection, paraIdx);
  const pxPerIn = SCREEN_DPI * zoom;

  const horzCell = getEffectiveRowCell(doc, shape, 'Paragraph', paraIdx, 'HorzAlign', row, baseRow);
  const horzAlign = Math.round(readNumericFromCell(horzCell) ?? 1);

  const spLineCell = getEffectiveRowCell(doc, shape, 'Paragraph', paraIdx, 'SpLine', row, baseRow);
  const spLineRaw = readNumericFromCell(spLineCell) ?? -1.2;

  const spBeforeCell = getEffectiveRowCell(doc, shape, 'Paragraph', paraIdx, 'SpBefore', row, baseRow);
  const spBeforePx = Math.max(0, readNumericFromCell(spBeforeCell) ?? 0) * pxPerIn;

  const spAfterCell = getEffectiveRowCell(doc, shape, 'Paragraph', paraIdx, 'SpAfter', row, baseRow);
  const spAfterPx = Math.max(0, readNumericFromCell(spAfterCell) ?? 0) * pxPerIn;

  const indLeftCell = getEffectiveRowCell(doc, shape, 'Paragraph', paraIdx, 'IndLeft', row, baseRow);
  const indLeftPx = Math.max(0, readNumericFromCell(indLeftCell) ?? 0) * pxPerIn;

  const indRightCell = getEffectiveRowCell(doc, shape, 'Paragraph', paraIdx, 'IndRight', row, baseRow);
  const indRightPx = Math.max(0, readNumericFromCell(indRightCell) ?? 0) * pxPerIn;

  return { horzAlign, spLineRaw, spBeforePx, spAfterPx, indLeftPx, indRightPx };
}

function applyTextCase(text: string, textCase: number): string {
  if (textCase === 1) return text.toUpperCase();
  if (textCase === 2) return text.toLowerCase();
  return text;
}

let _textMeasureCtx: CanvasRenderingContext2D | null | undefined;
const _fontAvailabilityCache = new Map<string, boolean>();

function getTextMeasureCtx(): CanvasRenderingContext2D | null {
  if (_textMeasureCtx !== undefined) return _textMeasureCtx;
  if (typeof document === 'undefined') {
    _textMeasureCtx = null;
    return null;
  }
  try {
    const canvas = document.createElement('canvas');
    _textMeasureCtx = canvas.getContext('2d');
  } catch {
    _textMeasureCtx = null;
  }
  return _textMeasureCtx;
}

function isFontAvailable(fontName: string): boolean {
  const key = fontName.trim().toLowerCase();
  if (!key) return false;
  const cached = _fontAvailabilityCache.get(key);
  if (cached !== undefined) return cached;
  if (typeof document === 'undefined') {
    _fontAvailabilityCache.set(key, false);
    return false;
  }
  const ctx = getTextMeasureCtx();
  if (!ctx) {
    _fontAvailabilityCache.set(key, false);
    return false;
  }
  const sample = 'mmmmmmmmmmlli';
  const size = '72px';
  ctx.font = `${size} sans-serif`;
  const sansWidth = ctx.measureText(sample).width;
  ctx.font = `${size} monospace`;
  const monoWidth = ctx.measureText(sample).width;

  ctx.font = `${size} "${fontName}", sans-serif`;
  const testSansWidth = ctx.measureText(sample).width;
  ctx.font = `${size} "${fontName}", monospace`;
  const testMonoWidth = ctx.measureText(sample).width;

  const available = testSansWidth !== sansWidth || testMonoWidth !== monoWidth;
  _fontAvailabilityCache.set(key, available);
  return available;
}

function estimateSpanWidthPx(
  text: string,
  fontSizePx: number,
  bold: boolean,
  fontFamily?: string,
  italic?: boolean,
): number {
  if (text.length === 0) return 0;
  const family =
    fontFamily && fontFamily.trim()
      ? fontFamily
      : CALIBRI_FONT_FALLBACK_STACK;
  const isCalibri = /\bcalibri\b/i.test(family);
  const ctx = getTextMeasureCtx();
  if (ctx) {
    ctx.font = `${italic ? 'italic ' : ''}${bold ? '700 ' : '400 '}${fontSizePx}px ${family}`;
    const measured = ctx.measureText(text).width;
    if (Number.isFinite(measured) && measured > 0) {
      return isCalibri && !isFontAvailable('Calibri') ? measured * 0.86 : measured;
    }
  }
  const normalFactor = isCalibri ? 0.49 : 0.56;
  const boldFactor = isCalibri ? 0.55 : 0.62;
  const spaceFactor = 0.28;
  const factor = bold ? boldFactor : normalFactor;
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

interface LaidOutSpan {
  text: string;
  style: ResolvedCharRunStyle;
}

interface ResolvedTextBkgnd {
  color: string;
  opacity: number;
}

function resolveTextBkgndColor(
  doc: VDocument,
  shape: VShape,
  defaultTextBkgnd?: string,
): ResolvedTextBkgnd | null {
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
      color = resolveVisioColor(entry, doc.colors, entry);
    }
  } else {
    const parsed = resolveVisioColor(raw, doc.colors, '');
    if (parsed) color = parsed;
  }

  if (!color || color === 'none') return null;

  const transRaw = getResolvedNumber(doc, shape, 'TextBkgndTrans', 0);
  const opacity = normalizeOpacityFromTrans(transRaw);
  if (opacity <= 0.001) return null;

  return { color, opacity };
}

interface LaidOutLine {
  spans: LaidOutSpan[];
  lineWidthPx: number;
  lineHeightPx: number;
  maxFontSizePx: number;
  horzAlign: number;
  indLeftPx: number;
  indRightPx: number;
  yOffsetPx: number;
}

export function resolveShapeTextStyle(
  doc: VDocument,
  shape: VShape,
  zoom: number,
  colorOverride?: string,
): TextStyleResolved {
  const effectiveSections = resolveEffectiveSections(doc, shape);
  const charSec = effectiveSections.Character?.section;
  const paraSec = effectiveSections.Paragraph?.section;
  const charRow = getFirstActiveSectionRow(charSec);
  const paraRow = getFirstActiveSectionRow(paraSec);
  const charIdx = charRow?.index ?? 0;
  const paraIdx = paraRow?.index ?? 0;

  const charStyle = resolveCharStyleForIndex(doc, shape, charSec, charIdx, zoom, colorOverride);
  const paraStyle = resolveParaStyleForIndex(doc, shape, paraSec, paraIdx, zoom);
  const vertAlign = Math.round(getResolvedNumber(doc, shape, 'VerticalAlign', 1));

  const marginLeft = getResolvedNumber(doc, shape, 'LeftMargin', 4 / 72) * SCREEN_DPI * zoom;
  const marginRight = getResolvedNumber(doc, shape, 'RightMargin', 4 / 72) * SCREEN_DPI * zoom;
  const marginTop = getResolvedNumber(doc, shape, 'TopMargin', 4 / 72) * SCREEN_DPI * zoom;
  const marginBottom = getResolvedNumber(doc, shape, 'BottomMargin', 4 / 72) * SCREEN_DPI * zoom;

  return {
    fontFamily: charStyle.fontFamily,
    fontSizePx: charStyle.fontSizePx,
    color: charStyle.color,
    bold: charStyle.bold,
    italic: charStyle.italic,
    underline: charStyle.underline,
    smallCaps: charStyle.smallCaps,
    textCase: charStyle.textCase,
    horzAlign: paraStyle.horzAlign,
    vertAlign,
    marginLeft,
    marginRight,
    marginTop,
    marginBottom,
  };
}

function trimTrailingWhitespaceSpans<T extends { text: string }>(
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

function layoutShapeTextRuns(
  doc: VDocument,
  shape: VShape,
  boxW: number,
  boxH: number,
  zoom: number,
  colorOverride?: string,
): { lines: LaidOutLine[]; totalHeightPx: number; boxW: number; boxH: number; marginLeft: number; marginRight: number; marginTop: number; marginBottom: number; vertAlign: number } | null {
  const rawRuns =
    shape.text && shape.text.length > 0
      ? shape.text
      : findMasterShape(doc, shape)?.text;
  if (!rawRuns || rawRuns.length === 0) return null;

  const expanded: Array<{ text: string; cp: number; pp: number }> = [];
  let activeCp = 0;
  let activePp = 0;
  for (const run of rawRuns) {
    if (run.cp !== undefined) activeCp = run.cp;
    if (run.pp !== undefined) activePp = run.pp;
    let runText = run.text;
    if (run.fld !== undefined) {
      const resolved = resolveFieldText(shape, run.fld, doc);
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

  const effectiveSections = resolveEffectiveSections(doc, shape);
  const charSec =
    effectiveSections.Character?.section ??
    Object.values(effectiveSections).find((e) => e.section.name === 'Character')?.section;
  const paraSec =
    effectiveSections.Paragraph?.section ??
    Object.values(effectiveSections).find((e) => e.section.name === 'Paragraph')?.section;

  const charStyleCache = new Map<number, ResolvedCharRunStyle>();
  const getCharStyle = (cp: number): ResolvedCharRunStyle => {
    let s = charStyleCache.get(cp);
    if (!s) {
      s = resolveCharStyleForIndex(doc, shape, charSec, cp, zoom, colorOverride);
      charStyleCache.set(cp, s);
    }
    return s;
  };

  const paraStyleCache = new Map<number, ResolvedParaLayoutStyle>();
  const getParaStyle = (pp: number): ResolvedParaLayoutStyle => {
    let s = paraStyleCache.get(pp);
    if (!s) {
      s = resolveParaStyleForIndex(doc, shape, paraSec, pp, zoom);
      paraStyleCache.set(pp, s);
    }
    return s;
  };

  const marginLeft = getResolvedNumber(doc, shape, 'LeftMargin', 4 / 72) * SCREEN_DPI * zoom;
  const marginRight = getResolvedNumber(doc, shape, 'RightMargin', 4 / 72) * SCREEN_DPI * zoom;
  const marginTop = getResolvedNumber(doc, shape, 'TopMargin', 4 / 72) * SCREEN_DPI * zoom;
  const marginBottom = getResolvedNumber(doc, shape, 'BottomMargin', 4 / 72) * SCREEN_DPI * zoom;
  const vertAlign = Math.round(getResolvedNumber(doc, shape, 'VerticalAlign', 1));

  // Build paragraphs preserving exact runs and whitespace
  interface RawParagraph {
    pp: number;
    spans: LaidOutSpan[];
  }
  const paragraphs: RawParagraph[] = [{ pp: expanded[0].pp, spans: [] }];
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
          text: applyTextCase(seg, style.textCase),
          style,
        });
      }
    }
  }

  const isStacked =
    resolveShapeCell(doc, shape, 'Value', 'User', 'TextDirection')?.cell.value?.trim().toLowerCase() ===
    'stacked';

  const lines: LaidOutLine[] = [];
  let cursorY = 0;

  for (let pIdx = 0; pIdx < paragraphs.length; pIdx += 1) {
    const para = paragraphs[pIdx];
    const pStyle = getParaStyle(para.pp);
    const availW = Math.max(8, boxW - marginLeft - marginRight - pStyle.indLeftPx - pStyle.indRightPx);

    if (pIdx > 0 && pStyle.spBeforePx > 0) {
      cursorY += pStyle.spBeforePx;
    }

    const pushVisualLine = (lineSpans: LaidOutSpan[], overrideHorzAlign?: number, stackedScale = false) => {
      const merged: LaidOutSpan[] = [];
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
          estimateSpanWidthPx(
            sp.text,
            sp.style.fontSizePx,
            sp.style.bold,
            sp.style.fontFamily,
            sp.style.italic,
          ),
        0,
      );
      const maxFontSizePx = merged.reduce(
        (max, sp) => Math.max(max, sp.style.fontSizePx),
        getCharStyle(0).fontSizePx,
      );
      const lineHeightPx =
        pStyle.spLineRaw > 0
          ? pStyle.spLineRaw * SCREEN_DPI * zoom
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
        maxFontSizePx,
        horzAlign: overrideHorzAlign ?? pStyle.horzAlign,
        indLeftPx: stackedScale ? 0 : pStyle.indLeftPx,
        indRightPx: stackedScale ? 0 : pStyle.indRightPx,
        yOffsetPx: cursorY + lineHeightPx * 0.5,
      });
      cursorY += lineHeightPx;
    };

    if (para.spans.length === 0) {
      pushVisualLine([], isStacked ? 1 : undefined, isStacked);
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
              maxFontSizePx: span.style.fontSizePx,
              horzAlign: 1,
              indLeftPx: 0,
              indRightPx: 0,
              yOffsetPx: cursorY + gapH * 0.5,
            });
            cursorY += gapH;
          } else {
            pushVisualLine([{ text: ch, style: span.style }], 1, true);
          }
        }
      }
      if (!emittedChar) {
        pushVisualLine([], 1, true);
      }
    } else {
      let currentSpans: LaidOutSpan[] = [];
      let currentW = 0;
      let hasWrappedInPara = false;
      const wrapTolerancePx = 1.5 * zoom;

      for (const span of para.spans) {
        // Tokenize preserving exact runs of whitespace (NEVER collapse multiple spaces)
        const tokens = span.text.match(/(\s+|\S+)/g) ?? [];
        for (const token of tokens) {
          const tokenW = estimateSpanWidthPx(
            token,
            span.style.fontSizePx,
            span.style.bold,
            span.style.fontFamily,
            span.style.italic,
          );
          const isSpace = /^\s+$/.test(token);

          // Skip leading whitespace on wrapped continuation lines only
          if (currentSpans.length === 0 && hasWrappedInPara && isSpace) {
            continue;
          }

          if (currentSpans.length > 0 && currentW + tokenW > availW + wrapTolerancePx) {
            const flushed = trimTrailingWhitespaceSpans(currentSpans);
            if (flushed.length > 0) {
              pushVisualLine(flushed);
            }
            currentSpans = [];
            currentW = 0;
            hasWrappedInPara = true;
            if (isSpace) {
              continue;
            }
          }

          if (!isSpace && tokenW > availW + wrapTolerancePx) {
            const chars = Array.from(token);
            let chunk = '';
            let chunkW = 0;
            for (const ch of chars) {
              const chW = estimateSpanWidthPx(
                ch,
                span.style.fontSizePx,
                span.style.bold,
                span.style.fontFamily,
                span.style.italic,
              );
              if (chunk.length > 0 && chunkW + chW > availW + wrapTolerancePx) {
                pushVisualLine([{ text: chunk, style: span.style }]);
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
              currentW += chunkW;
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
          pushVisualLine(finalSpans);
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

function computeLayoutBoundsRect(
  layout: NonNullable<ReturnType<typeof layoutShapeTextRuns>>,
  blockTopY: number,
  zoom: number,
): { x: number; y: number; width: number; height: number } | null {
  let minX = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  for (const line of layout.lines) {
    if (line.spans.length === 0) continue;
    let left: number;
    let right: number;
    if (line.horzAlign === 0) {
      left = -layout.boxW * 0.5 + layout.marginLeft + line.indLeftPx;
      right = left + line.lineWidthPx;
    } else if (line.horzAlign === 2) {
      right = layout.boxW * 0.5 - layout.marginRight - line.indRightPx;
      left = right - line.lineWidthPx;
    } else {
      const cx = (line.indLeftPx - line.indRightPx) * 0.5;
      left = cx - line.lineWidthPx * 0.5;
      right = cx + line.lineWidthPx * 0.5;
    }
    if (left < minX) minX = left;
    if (right > maxX) maxX = right;
  }
  if (!Number.isFinite(minX) || !Number.isFinite(maxX) || maxX < minX) {
    return null;
  }
  const padX = 3 * zoom;
  const padY = 2 * zoom;
  return {
    x: minX - padX,
    y: blockTopY - padY,
    width: Math.max(4, maxX - minX + padX * 2),
    height: Math.max(4, layout.totalHeightPx + padY * 2),
  };
}

export function computeConnectorTextBounds(
  doc: VDocument,
  shape: VShape,
  widthIn: number,
  heightIn: number,
  zoom: number,
  hasExplicitPin: boolean,
): { x: number; y: number; width: number; height: number } | null {
  const boxW = widthIn * SCREEN_DPI * zoom;
  const boxH = heightIn * SCREEN_DPI * zoom;
  const layout = layoutShapeTextRuns(doc, shape, boxW, boxH, zoom);
  if (!layout) return null;
  let blockTopY = -layout.totalHeightPx * 0.5;
  if (hasExplicitPin) {
    if (layout.vertAlign === 0) {
      blockTopY = -boxH * 0.5 + layout.marginTop;
    } else if (layout.vertAlign === 2) {
      blockTopY = boxH * 0.5 - layout.marginBottom - layout.totalHeightPx;
    }
  }
  return computeLayoutBoundsRect(layout, blockTopY, zoom);
}

function ShapeTextBlock({
  doc,
  shape,
  matrix,
  pageHeight,
  zoom,
  colorOverride,
  isConnector = false,
  anchorPageOverride,
  defaultTextBkgnd,
  pointerEvents = 'none',
}: {
  doc: VDocument;
  shape: VShape;
  matrix: Matrix2D;
  pageHeight: number;
  zoom: number;
  colorOverride?: string;
  isConnector?: boolean;
  anchorPageOverride?: Point2D;
  defaultTextBkgnd?: string;
  pointerEvents?: 'none' | 'all';
}) {
  if (getResolvedBoolean(doc, shape, 'HideText')) return null;

  const params = getShapeTransformParams(shape, doc);
  const defaultTxtW = isConnector ? Math.max(1.5, Math.abs(params.width)) : params.width;
  const defaultTxtH = isConnector ? Math.max(0.35, Math.abs(params.height)) : params.height;
  const txtWidth = Math.max(
    0.05,
    Math.abs(getResolvedNonDefaultNumber(doc, shape, 'TxtWidth', defaultTxtW)),
  );
  const txtHeight = Math.max(
    0.05,
    Math.abs(getResolvedNonDefaultNumber(doc, shape, 'TxtHeight', defaultTxtH)),
  );
  const txtAngle = getResolvedNonDefaultNumber(doc, shape, 'TxtAngle', 0);

  const boxW = txtWidth * SCREEN_DPI * zoom;
  const boxH = txtHeight * SCREEN_DPI * zoom;
  const layout = layoutShapeTextRuns(doc, shape, boxW, boxH, zoom, colorOverride);
  if (!layout) return null;

  let centerPage: Point2D;
  let effectiveRad: number;
  if (anchorPageOverride) {
    centerPage = anchorPageOverride;
    effectiveRad = txtAngle;
  } else {
    const txtPinX = getResolvedNonDefaultNumber(doc, shape, 'TxtPinX', params.width * 0.5);
    const txtPinY = getResolvedNonDefaultNumber(doc, shape, 'TxtPinY', params.height * 0.5);
    const txtLocPinX = getResolvedNonDefaultNumber(doc, shape, 'TxtLocPinX', txtWidth * 0.5);
    const txtLocPinY = getResolvedNonDefaultNumber(doc, shape, 'TxtLocPinY', txtHeight * 0.5);
    const offX = txtWidth * 0.5 - txtLocPinX;
    const offY = txtHeight * 0.5 - txtLocPinY;
    const cosA = Math.cos(txtAngle);
    const sinA = Math.sin(txtAngle);
    const localCenterX = txtPinX + offX * cosA - offY * sinA;
    const localCenterY = txtPinY + offX * sinA + offY * cosA;

    centerPage = applyMatrix(matrix, { x: localCenterX, y: localCenterY });

    const rotAxis = applyMatrix(matrix, { x: localCenterX + 1, y: localCenterY });
    const det = matrix.a * matrix.d - matrix.b * matrix.c;
    const shapeRotRad = Math.atan2(rotAxis.y - centerPage.y, rotAxis.x - centerPage.x);
    effectiveRad = shapeRotRad + txtAngle;
    if (det < 0 && Math.cos(effectiveRad) < -1e-4) {
      effectiveRad += Math.PI;
    }
  }

  const centerScreen = visioToScreen(centerPage.x, centerPage.y, pageHeight, zoom);
  const screenAngleDeg = -(effectiveRad * 180) / Math.PI;

  let blockTopY = -layout.totalHeightPx * 0.5;
  if (!anchorPageOverride) {
    if (layout.vertAlign === 0) {
      blockTopY = -boxH * 0.5 + layout.marginTop;
    } else if (layout.vertAlign === 2) {
      blockTopY = boxH * 0.5 - layout.marginBottom - layout.totalHeightPx;
    }
  }

  const textBkgnd = resolveTextBkgndColor(doc, shape, defaultTextBkgnd);
  const textBoundsRect = computeLayoutBoundsRect(layout, blockTopY, zoom);

  return (
    <g
      transform={`translate(${centerScreen.x.toFixed(2)}, ${centerScreen.y.toFixed(2)}) rotate(${screenAngleDeg.toFixed(2)})`}
      pointerEvents={pointerEvents}
      style={pointerEvents === 'all' ? { cursor: 'move' } : undefined}
    >
      {pointerEvents === 'all' && textBoundsRect && (
        <rect
          x={textBoundsRect.x - 4}
          y={textBoundsRect.y - 4}
          width={textBoundsRect.width + 8}
          height={textBoundsRect.height + 8}
          rx={2}
          fill="transparent"
          pointerEvents="all"
        />
      )}
      {textBkgnd && textBoundsRect && (
        <rect
          x={textBoundsRect.x}
          y={textBoundsRect.y}
          width={textBoundsRect.width}
          height={textBoundsRect.height}
          rx={Math.min(2, 1.5 * zoom)}
          fill={textBkgnd.color}
          fillOpacity={textBkgnd.opacity}
        />
      )}
      {layout.lines.map((line, i) => {
        let anchor: 'start' | 'middle' | 'end' = 'middle';
        let textX = (line.indLeftPx - line.indRightPx) * 0.5;
        if (line.horzAlign === 0) {
          anchor = 'start';
          textX = -boxW * 0.5 + layout.marginLeft + line.indLeftPx;
        } else if (line.horzAlign === 2) {
          anchor = 'end';
          textX = boxW * 0.5 - layout.marginRight - line.indRightPx;
        }
        const y = blockTopY + line.yOffsetPx;
        return (
          <text
            key={i}
            x={textX}
            y={y}
            textAnchor={anchor}
            dominantBaseline="central"
            xmlSpace="preserve"
            style={{ userSelect: 'none', whiteSpace: 'pre' }}
          >
            {line.spans.length === 0 ? (
              <tspan>{'\u00A0'}</tspan>
            ) : (
              line.spans.map((span, sIdx) => (
                <tspan
                  key={sIdx}
                  fill={span.style.color}
                  fontFamily={span.style.fontFamily}
                  fontSize={span.style.fontSizePx}
                  fontWeight={span.style.bold ? 700 : 400}
                  fontStyle={span.style.italic ? 'italic' : 'normal'}
                  textDecoration={span.style.underline ? 'underline' : undefined}
                  fontVariant={span.style.smallCaps ? 'small-caps' : undefined}
                  style={{ whiteSpace: 'pre' }}
                >
                  {span.text}
                </tspan>
              ))
            )}
          </text>
        );
      })}
    </g>
  );
}

// ---------------------------------------------------------------------------
// ShapeRenderer Component
// ---------------------------------------------------------------------------

export interface ShapeRendererProps {
  doc: VDocument;
  page: VPage;
  zoom: number;
  selectedShapeIds: readonly number[];
  editingTextShapeId: number | null;
  activeTool: ActiveTool;
  showConnectionPoints: boolean;
  isConnectorDragging?: boolean;
  activeGlueTarget?: GlueTarget | null;
  isBackgroundLayer?: boolean;
  visitedPageIds?: ReadonlySet<number>;
  selectedConnectionPoint?: SelectedConnectionPoint | null;
  onPointerDownConnectionPoint?: (
    e: ReactPointerEvent<SVGGElement>,
    shapeId: number,
    cp: ConnectionPointInPage,
  ) => void;
  onContextMenuConnectionPoint?: (
    e: ReactMouseEvent<SVGGElement>,
    shapeId: number,
    cp: ConnectionPointInPage,
  ) => void;
}

function ShapeRendererImpl({
  doc,
  page,
  zoom,
  selectedShapeIds,
  editingTextShapeId,
  activeTool,
  showConnectionPoints,
  isConnectorDragging = false,
  activeGlueTarget = null,
  isBackgroundLayer = false,
  visitedPageIds,
  selectedConnectionPoint = null,
  onPointerDownConnectionPoint,
  onContextMenuConnectionPoint,
}: ShapeRendererProps) {
  const pageHeight = page.sheet.cells.PageHeight?.numericValue ?? 11;
  const mapPoint = useMemo(
    () => (pt: Point2D) => visioToScreen(pt.x, pt.y, pageHeight, zoom),
    [pageHeight, zoom],
  );
  const selectedSet = useMemo(() => new Set(selectedShapeIds), [selectedShapeIds]);

  // Resolve recursive background page with cycle protection
  const backPage = useMemo(() => {
    if (page.backPageId === undefined) return undefined;
    if (visitedPageIds?.has(page.backPageId)) return undefined;
    return doc.pages.find((p) => p.id === page.backPageId);
  }, [doc.pages, page.backPageId, visitedPageIds]);

  const nextVisited = useMemo(() => {
    const set = new Set<number>(visitedPageIds);
    set.add(page.id);
    return set;
  }, [page.id, visitedPageIds]);

  const layerMap = useMemo(() => buildLayerMap(page, doc), [page, doc]);

  // Precompute all 1-D connector routes and line jumps in draw order
  const connectorRoutes = useMemo(
    () => computePageConnectorRoutes(doc, page, mapPoint, layerMap),
    [doc, page, mapPoint, layerMap],
  );

  const showConnPts =
    !isBackgroundLayer &&
    (showConnectionPoints ||
      activeTool === 'connector' ||
      activeTool === 'line' ||
      activeTool === 'connectionPoint' ||
      isConnectorDragging);
  const cpsInteractive = activeTool === 'connectionPoint' || showConnectionPoints;

  const markerDefs: ReactNode[] = [];
  const shadowDefs: ReactNode[] = [];
  const connectionPointNodes: ReactNode[] = [];

  const renderShapeNode = (shape: VShape, ancestors: readonly VShape[]): ReactNode => {
    if (shape.type === 'Guide') return null;

    const layerState = getShapeLayerState(shape, page, doc, layerMap);
    if (!layerState.visible) return null;

    // Hidden-by-formula children (e.g. rack RU rows collapsed to 0 width) must not render or hit-test
    if (ancestors.length > 0) {
      const EPS = 1e-6;
      const hiddenByAncestor = ancestors.some(
        (a) =>
          a.type === 'Group' &&
          getResolvedNumber(doc, a, 'Width', 1) < EPS &&
          getResolvedNumber(doc, a, 'Height', 1) > EPS,
      );
      const degenerate =
        getResolvedNumber(doc, shape, 'Width', 1) < EPS &&
        getResolvedNumber(doc, shape, 'Height', 1) < EPS &&
        shape.shapes.length === 0 &&
        !(shape.text && shape.text.length > 0);
      if (hiddenByAncestor || degenerate) return null;
    }

    const shapeChain = [...ancestors, shape];
    const pointerEvents =
      isBackgroundLayer || layerState.locked ? 'none' : undefined;

    // Live Dimensioning Shape Rendering
    if (isDimensionShape(shape)) {
      const parentMatrix =
        ancestors.length > 0 ? getShapeLocalToPageMatrix(ancestors, doc) : null;
      const localEp = getConnectorEndpoints(doc, shape);
      const dimGeom = computeDimensionGeometry(
        doc,
        page,
        shape,
        parentMatrix
          ? {
              begin: applyMatrix(parentMatrix, localEp.begin),
              end: applyMatrix(parentMatrix, localEp.end),
            }
          : undefined,
      );

      const linePattern = Math.round(getResolvedNumber(doc, shape, 'LinePattern', 1));
      const lineWeightIn = getResolvedNumber(doc, shape, 'LineWeight', 0.75 / 72);
      const strokeWidthPx = Math.max(0.75, lineWeightIn * SCREEN_DPI * zoom);
      const baseLineColor = resolveVisioColor(
        getResolvedString(doc, shape, 'LineColor', '#323130'),
        doc.colors,
        '#323130',
      );
      const strokeColor = layerState.colorOverride ?? baseLineColor;
      const strokeOpacity =
        normalizeOpacityFromTrans(getResolvedNumber(doc, shape, 'LineColorTrans', 0)) *
        layerState.opacity;
      const dashArray = getDashArray(linePattern, strokeWidthPx);

      const dimBeginMarkerId = `dim-arrow-b-${page.id}-${shape.id}`;
      const dimEndMarkerId = `dim-arrow-e-${page.id}-${shape.id}`;
      if (dimGeom.tickStyle === 'arrow') {
        markerDefs.push(
          <marker
            key={dimBeginMarkerId}
            id={dimBeginMarkerId}
            viewBox="0 0 10 10"
            refX="10"
            refY="5"
            markerWidth="7"
            markerHeight="7"
            orient="auto-start-reverse"
          >
            <path d="M 0 1.5 L 10 5 L 0 8.5 Z" fill={strokeColor} />
          </marker>,
          <marker
            key={dimEndMarkerId}
            id={dimEndMarkerId}
            viewBox="0 0 10 10"
            refX="10"
            refY="5"
            markerWidth="7"
            markerHeight="7"
            orient="auto"
          >
            <path d="M 0 1.5 L 10 5 L 0 8.5 Z" fill={strokeColor} />
          </marker>,
        );
      }

      const dimStartS = mapPoint(dimGeom.dimStart);
      const dimEndS = mapPoint(dimGeom.dimEnd);
      const arcPathD =
        dimGeom.arcPathPoints && dimGeom.arcPathPoints.length >= 2
          ? dimGeom.arcPathPoints
              .map((pt, idx) => {
                const s = mapPoint(pt);
                return `${idx === 0 ? 'M' : 'L'} ${s.x.toFixed(2)} ${s.y.toFixed(2)}`;
              })
              .join(' ')
          : null;

      // Architectural 45° tick slashes at dimStart & dimEnd
      const slashNodes: ReactNode[] = [];
      if (dimGeom.tickStyle === 'slash') {
        const dx = dimEndS.x - dimStartS.x;
        const dy = dimEndS.y - dimStartS.y;
        const len = Math.hypot(dx, dy);
        const ux = len > 1e-4 ? dx / len : 1;
        const uy = len > 1e-4 ? dy / len : 0;
        const cos45 = Math.SQRT1_2;
        const sin45 = Math.SQRT1_2;
        const sx = (ux * cos45 - uy * sin45) * 5.5;
        const sy = (ux * sin45 + uy * cos45) * 5.5;
        [dimStartS, dimEndS].forEach((pt, idx) => {
          slashNodes.push(
            <line
              key={`slash-${idx}`}
              x1={pt.x - sx}
              y1={pt.y - sy}
              x2={pt.x + sx}
              y2={pt.y + sy}
              stroke={strokeColor}
              strokeWidth={Math.max(1.25, strokeWidthPx * 1.4)}
              strokeLinecap="round"
            />,
          );
        });
      }

      const datumScreen = dimGeom.datumPoint ? mapPoint(dimGeom.datumPoint) : null;
      const labelScreen = mapPoint(dimGeom.labelPoint);
      const labelFontSize = Math.max(8, 9.5 * zoom);
      const labelEstW = Math.max(24, dimGeom.labelText.length * labelFontSize * 0.58 + 10);
      const labelEstH = labelFontSize + 5;
      const isDatum = dimGeom.kind === 'datum';
      const datumRight = dimGeom.end.x >= dimGeom.begin.x;
      const svgLabelAngle =
        dimGeom.kind === 'vertical' ? -90 : -dimGeom.labelAngleDeg;

      return (
        <g
          key={shape.id}
          data-shape-id={shape.id}
          pointerEvents={pointerEvents}
          opacity={strokeOpacity}
          style={{ cursor: isBackgroundLayer || layerState.locked ? 'default' : 'pointer' }}
        >
          {/* Extension Lines */}
          {dimGeom.extensionLines.map((seg, idx) => {
            const p1 = mapPoint(seg.from);
            const p2 = mapPoint(seg.to);
            return (
              <g key={`ext-${idx}`}>
                <line
                  x1={p1.x}
                  y1={p1.y}
                  x2={p2.x}
                  y2={p2.y}
                  stroke={strokeColor}
                  strokeWidth={Math.max(0.75, strokeWidthPx * 0.85)}
                  strokeLinecap="round"
                />
                {!isBackgroundLayer && !layerState.locked && (
                  <line
                    x1={p1.x}
                    y1={p1.y}
                    x2={p2.x}
                    y2={p2.y}
                    stroke="transparent"
                    strokeWidth={10}
                  />
                )}
              </g>
            );
          })}

          {/* Arc Dimension Line (angle) */}
          {arcPathD && (
            <>
              <path
                d={arcPathD}
                fill="none"
                stroke={strokeColor}
                strokeWidth={strokeWidthPx}
                strokeDasharray={dashArray}
                markerStart={dimGeom.tickStyle === 'arrow' ? `url(#${dimBeginMarkerId})` : undefined}
                markerEnd={dimGeom.tickStyle === 'arrow' ? `url(#${dimEndMarkerId})` : undefined}
              />
              {!isBackgroundLayer && !layerState.locked && (
                <path d={arcPathD} fill="none" stroke="transparent" strokeWidth={12} />
              )}
            </>
          )}

          {/* Straight Dimension / Leader Line */}
          {!arcPathD && dimGeom.dimensionLine && (() => {
            const p1 = mapPoint(dimGeom.dimensionLine.from);
            const p2 = mapPoint(dimGeom.dimensionLine.to);
            return (
              <>
                <line
                  x1={p1.x}
                  y1={p1.y}
                  x2={p2.x}
                  y2={p2.y}
                  stroke={strokeColor}
                  strokeWidth={strokeWidthPx}
                  strokeDasharray={dashArray}
                  markerStart={
                    !isDatum && dimGeom.tickStyle === 'arrow'
                      ? `url(#${dimBeginMarkerId})`
                      : undefined
                  }
                  markerEnd={
                    !isDatum && dimGeom.tickStyle === 'arrow'
                      ? `url(#${dimEndMarkerId})`
                      : undefined
                  }
                />
                {!isBackgroundLayer && !layerState.locked && (
                  <line
                    x1={p1.x}
                    y1={p1.y}
                    x2={p2.x}
                    y2={p2.y}
                    stroke="transparent"
                    strokeWidth={12}
                    strokeLinecap="round"
                  />
                )}
              </>
            );
          })()}

          {/* Architectural 45° tick slashes */}
          {slashNodes}

          {/* Datum crosshair + filled dot */}
          {isDatum && datumScreen && (
            <g>
              <line
                x1={datumScreen.x - 6}
                y1={datumScreen.y}
                x2={datumScreen.x + 6}
                y2={datumScreen.y}
                stroke={strokeColor}
                strokeWidth={Math.max(0.75, strokeWidthPx)}
              />
              <line
                x1={datumScreen.x}
                y1={datumScreen.y - 6}
                x2={datumScreen.x}
                y2={datumScreen.y + 6}
                stroke={strokeColor}
                strokeWidth={Math.max(0.75, strokeWidthPx)}
              />
              <circle cx={datumScreen.x} cy={datumScreen.y} r={3.2} fill={strokeColor} />
            </g>
          )}

          {/* Upright Measurement Label with crisp white halo */}
          {dimGeom.labelText && (
            <g
              transform={`translate(${labelScreen.x.toFixed(2)}, ${labelScreen.y.toFixed(2)}) rotate(${svgLabelAngle.toFixed(2)})`}
            >
              <rect
                x={isDatum ? (datumRight ? -2 : -labelEstW + 2) : -labelEstW * 0.5}
                y={-labelEstH * 0.5}
                width={labelEstW}
                height={labelEstH}
                rx={2}
                fill="#FFFFFF"
                fillOpacity={0.94}
              />
              <text
                x={isDatum ? (datumRight ? 3 : -3) : 0}
                y={0}
                textAnchor={isDatum ? (datumRight ? 'start' : 'end') : 'middle'}
                dominantBaseline="central"
                fill={strokeColor}
                fontFamily="Segoe UI, -apple-system, sans-serif"
                fontSize={labelFontSize}
                fontWeight={500}
                style={{ userSelect: 'none' }}
              >
                {dimGeom.labelText}
              </text>
            </g>
          )}
        </g>
      );
    }

    // 1-D Connector Rendering
    if (isConnectorShape(shape, doc)) {
      const route = connectorRoutes.get(shape.id);
      if (!route) return null;

      const linePattern = Math.round(getResolvedNumber(doc, shape, 'LinePattern', 1));
      const lineWeightIn = getResolvedNumber(doc, shape, 'LineWeight', 0.75 / 72);
      const strokeWidthPx = Math.max(0.75, lineWeightIn * SCREEN_DPI * zoom);
      const baseLineColor = resolveVisioColor(
        getResolvedString(doc, shape, 'LineColor', '#2B579A'),
        doc.colors,
        '#2B579A',
      );
      const strokeColor = layerState.colorOverride ?? baseLineColor;
      const strokeOpacity =
        normalizeOpacityFromTrans(getResolvedNumber(doc, shape, 'LineColorTrans', 0)) *
        layerState.opacity;
      const dashArray = getDashArray(linePattern, strokeWidthPx);
      const lineCap = getLineCap(Math.round(getResolvedNumber(doc, shape, 'LineCap', 0)));

      const beginArrow = Math.round(getResolvedNumber(doc, shape, 'BeginArrow', 0));
      const endArrow = Math.round(getResolvedNumber(doc, shape, 'EndArrow', 0));
      const beginMarkerId = `arrow-b-${page.id}-${shape.id}`;
      const endMarkerId = `arrow-e-${page.id}-${shape.id}`;

      if (beginArrow > 0) {
        markerDefs.push(
          <marker
            key={beginMarkerId}
            id={beginMarkerId}
            viewBox="0 0 10 10"
            refX={beginArrow >= 10 && beginArrow <= 12 ? 5 : 9}
            refY="5"
            markerWidth="7"
            markerHeight="7"
            orient="auto-start-reverse"
          >
            <ArrowMarkerShape code={beginArrow} color={strokeColor} />
          </marker>,
        );
      }
      if (endArrow > 0) {
        markerDefs.push(
          <marker
            key={endMarkerId}
            id={endMarkerId}
            viewBox="0 0 10 10"
            refX={endArrow >= 10 && endArrow <= 12 ? 5 : 10}
            refY="5"
            markerWidth="7"
            markerHeight="7"
            orient="auto"
          >
            <ArrowMarkerShape code={endArrow} color={strokeColor} />
          </marker>,
        );
      }

      const hasText = editingTextShapeId !== shape.id && getShapeDisplayText(shape, doc).length > 0;
      const textAnchor = hasText
        ? computeConnectorTextAnchor(doc, shape, shapeChain, route)
        : null;

      return (
        <g
          key={shape.id}
          data-shape-id={shape.id}
          pointerEvents={pointerEvents}
          style={{ cursor: isBackgroundLayer || layerState.locked ? 'default' : 'pointer' }}
        >
          {/* Visible connector path */}
          {linePattern !== 0 && (
            <path
              d={route.svgPath}
              fill="none"
              stroke={strokeColor}
              strokeWidth={strokeWidthPx}
              strokeOpacity={strokeOpacity}
              strokeDasharray={dashArray}
              strokeLinecap={lineCap}
              strokeLinejoin="round"
              markerStart={beginArrow > 0 ? `url(#${beginMarkerId})` : undefined}
              markerEnd={endArrow > 0 ? `url(#${endMarkerId})` : undefined}
            />
          )}

          {/* Invisible wide hit target for easy selection */}
          {!isBackgroundLayer && !layerState.locked && (
            <path
              d={route.svgPath}
              fill="none"
              stroke="transparent"
              strokeWidth={Math.max(10, strokeWidthPx + 8)}
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          )}

          {/* Connector label honoring TxtPinX/Y, TxtAngle, User.TextDirection & TextBkgnd */}
          {hasText && textAnchor && (
            <ShapeTextBlock
              doc={doc}
              shape={shape}
              matrix={textAnchor.matrix}
              pageHeight={pageHeight}
              zoom={zoom}
              colorOverride={layerState.colorOverride}
              isConnector
              anchorPageOverride={textAnchor.hasExplicitPin ? undefined : textAnchor.pinPage}
              defaultTextBkgnd="#FFFFFF"
              pointerEvents={isBackgroundLayer || layerState.locked ? 'none' : 'all'}
            />
          )}
        </g>
      );
    }

    // 2-D Shape / Group Rendering
    const matrix = getShapeLocalToPageMatrix(shapeChain, doc);
    const params = getShapeTransformParams(shape, doc);

    // Shadow Filter
    const shdwType = Math.round(getResolvedNumber(doc, shape, 'ShapeShdwType', 0));
    const shdwPattern = Math.round(getResolvedNumber(doc, shape, 'ShdwPattern', 0));
    let filterAttr: string | undefined;
    if (shdwType > 0 || shdwPattern > 0) {
      const filterId = `shdw-${page.id}-${shape.id}`;
      const dx = getResolvedNumber(doc, shape, 'ShapeShdwOffsetX', 0.04) * SCREEN_DPI * zoom;
      const dy = -getResolvedNumber(doc, shape, 'ShapeShdwOffsetY', -0.04) * SCREEN_DPI * zoom;
      const blur = Math.max(
        1,
        getResolvedNumber(doc, shape, 'ShapeShdwBlur', 0.04) * SCREEN_DPI * zoom,
      );
      const shdwColor = resolveVisioColor(
        getResolvedString(doc, shape, 'ShdwForegnd', '#000000'),
        doc.colors,
        '#000000',
      );
      shadowDefs.push(
        <filter key={filterId} id={filterId} x="-25%" y="-25%" width="160%" height="160%">
          <feDropShadow
            dx={dx}
            dy={dy}
            stdDeviation={blur}
            floodColor={shdwColor}
            floodOpacity={0.28}
          />
        </filter>,
      );
      filterAttr = `url(#${filterId})`;
    }

    const fillPattern = Math.round(getResolvedNumber(doc, shape, 'FillPattern', 1));
    const baseFill = resolveVisioColor(
      getResolvedString(doc, shape, 'FillForegnd', '#FFFFFF'),
      doc.colors,
      '#FFFFFF',
    );
    const fillColor = fillPattern === 0 ? 'none' : (layerState.colorOverride ?? baseFill);
    const fillOpacity =
      fillPattern === 0
        ? 0
        : normalizeOpacityFromTrans(getResolvedNumber(doc, shape, 'FillForegndTrans', 0)) *
          layerState.opacity;

    const linePattern = Math.round(getResolvedNumber(doc, shape, 'LinePattern', 1));
    const lineWeightIn = getResolvedNumber(doc, shape, 'LineWeight', 0.75 / 72);
    const strokeWidthPx = Math.max(0.5, lineWeightIn * SCREEN_DPI * zoom);
    const baseLineColor = resolveVisioColor(
      getResolvedString(doc, shape, 'LineColor', '#2B579A'),
      doc.colors,
      '#2B579A',
    );
    const strokeColor = linePattern === 0 ? 'none' : (layerState.colorOverride ?? baseLineColor);
    const strokeOpacity =
      linePattern === 0
        ? 0
        : normalizeOpacityFromTrans(getResolvedNumber(doc, shape, 'LineColorTrans', 0)) *
          layerState.opacity;
    const dashArray = getDashArray(linePattern, strokeWidthPx);
    const lineCap = getLineCap(Math.round(getResolvedNumber(doc, shape, 'LineCap', 0)));

    // Arrowheads on open 2-D geometry paths (e.g. legacy .vsd lines drawn as plain shapes).
    const shapeBeginArrow = Math.round(getResolvedNumber(doc, shape, 'BeginArrow', 0));
    const shapeEndArrow = Math.round(getResolvedNumber(doc, shape, 'EndArrow', 0));
    const shapeBeginMarkerId = `arrow-b-${page.id}-${shape.id}`;
    const shapeEndMarkerId = `arrow-e-${page.id}-${shape.id}`;
    if (shapeBeginArrow > 0) {
      markerDefs.push(
        <marker
          key={shapeBeginMarkerId}
          id={shapeBeginMarkerId}
          viewBox="0 0 10 10"
          refX={shapeBeginArrow >= 10 && shapeBeginArrow <= 12 ? 5 : 9}
          refY="5"
          markerWidth="7"
          markerHeight="7"
          orient="auto-start-reverse"
        >
          <ArrowMarkerShape code={shapeBeginArrow} color={strokeColor} />
        </marker>,
      );
    }
    if (shapeEndArrow > 0) {
      markerDefs.push(
        <marker
          key={shapeEndMarkerId}
          id={shapeEndMarkerId}
          viewBox="0 0 10 10"
          refX={shapeEndArrow >= 10 && shapeEndArrow <= 12 ? 5 : 10}
          refY="5"
          markerWidth="7"
          markerHeight="7"
          orient="auto"
        >
          <ArrowMarkerShape code={shapeEndArrow} color={strokeColor} />
        </marker>,
      );
    }

    const cornerRadius = Math.max(0, getResolvedNumber(doc, shape, 'Rounding', 0));
    const paths = buildShapePaths(shape, {
      mapPoint: (localPt) => mapPoint(applyMatrix(matrix, localPt)),
      cornerRadius,
      doc,
    });

    // Connection point markers
    if (showConnPts) {
      const cps = getInheritedShapeConnectionPointsInPage(doc, shapeChain);
      for (const cp of cps) {
        const pt = mapPoint(cp.point);
        const isHot =
          activeGlueTarget?.shapeId === shape.id && activeGlueTarget.toCell === cp.cellName;
        const isSelectedCp =
          selectedConnectionPoint !== null &&
          selectedConnectionPoint.shapeId === shape.id &&
          (selectedConnectionPoint.rowName !== undefined && cp.rowName !== undefined
            ? selectedConnectionPoint.rowName === cp.rowName
            : selectedConnectionPoint.rowIndex === cp.index);
        const size = isHot || isSelectedCp ? 4.2 : 3.2;
        const strokeCol = isSelectedCp ? '#E3008C' : isHot ? '#107C10' : '#0078D4';
        connectionPointNodes.push(
          <g
            key={`cp-${shape.id}-${cp.index}`}
            pointerEvents={cpsInteractive ? 'all' : 'none'}
            style={
              cpsInteractive
                ? { cursor: activeTool === 'connectionPoint' ? 'move' : 'pointer' }
                : undefined
            }
            onPointerDown={
              cpsInteractive && onPointerDownConnectionPoint
                ? (e) => {
                    if (e.button !== 0) return;
                    e.stopPropagation();
                    onPointerDownConnectionPoint(e, shape.id, cp);
                  }
                : undefined
            }
            onContextMenu={
              cpsInteractive && onContextMenuConnectionPoint
                ? (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    onContextMenuConnectionPoint(e, shape.id, cp);
                  }
                : undefined
            }
          >
            {cpsInteractive && (
              <circle cx={pt.x} cy={pt.y} r={6} fill="transparent" />
            )}
            {isSelectedCp && (
              <circle
                cx={pt.x}
                cy={pt.y}
                r={6.5}
                fill="#E3008C"
                fillOpacity={0.15}
                stroke="#E3008C"
                strokeWidth={1.5}
                pointerEvents="none"
              />
            )}
            {isHot && !isSelectedCp && (
              <circle
                cx={pt.x}
                cy={pt.y}
                r={7}
                fill="#107C10"
                fillOpacity={0.18}
                stroke="#107C10"
                strokeWidth={1.5}
                pointerEvents="none"
              />
            )}
            {!isSelectedCp && !isHot && (
              <circle
                cx={pt.x}
                cy={pt.y}
                r={5.2}
                fill="#0078D4"
                fillOpacity={0.10}
                stroke="#0078D4"
                strokeWidth={1.1}
                pointerEvents="none"
              />
            )}
            <path
              d={`M ${pt.x - size} ${pt.y - size} L ${pt.x + size} ${pt.y + size} M ${pt.x + size} ${pt.y - size} L ${pt.x - size} ${pt.y + size}`}
              stroke={strokeCol}
              strokeWidth={isHot || isSelectedCp ? 1.8 : 1.15}
              strokeLinecap="round"
              pointerEvents="none"
            />
          </g>,
        );
      }
    }

    // Foreign data image upright matrix: T(0, height) * S(1, -1) in local inches
    let foreignTransform: string | undefined;
    if (shape.foreignData?.dataUrl && params.width > 0 && params.height > 0) {
      const imgLocalMatrix: Matrix2D = {
        a: 1,
        b: 0,
        c: 0,
        d: -1,
        e: 0,
        f: params.height,
      };
      const combined: Matrix2D = {
        a: matrix.a * imgLocalMatrix.a + matrix.c * imgLocalMatrix.b,
        b: matrix.b * imgLocalMatrix.a + matrix.d * imgLocalMatrix.b,
        c: matrix.a * imgLocalMatrix.c + matrix.c * imgLocalMatrix.d,
        d: matrix.b * imgLocalMatrix.c + matrix.d * imgLocalMatrix.d,
        e: matrix.a * imgLocalMatrix.e + matrix.c * imgLocalMatrix.f + matrix.e,
        f: matrix.b * imgLocalMatrix.e + matrix.d * imgLocalMatrix.f + matrix.f,
      };
      foreignTransform = visioMatrixToSvgTransform(combined, pageHeight, zoom);
    }

    const isSelected = selectedSet.has(shape.id);
    const isShapeHollow =
      paths.length === 0 ||
      paths.every((gp) => gp.noFill) ||
      fillPattern === 0 ||
      fillOpacity <= 0.01;
    const isInteractive = !isBackgroundLayer && !layerState.locked;

    return (
      <g
        key={shape.id}
        data-shape-id={shape.id}
        data-selected={isSelected ? 'true' : undefined}
        pointerEvents={pointerEvents}
        filter={filterAttr}
        style={{
          cursor:
            isBackgroundLayer || layerState.locked
              ? 'default'
              : activeTool === 'connector' || activeTool === 'line'
                ? 'crosshair'
                : activeTool === 'connectionPoint'
                  ? 'crosshair'
                  : 'move',
        }}
      >
        {/* Geometry sections */}
        {paths.map((gp) => {
          const isHollow = gp.noFill || fillPattern === 0 || fillOpacity <= 0.01;
          const hasLine = !gp.noLine && linePattern !== 0;
          const pathPointerEvents = isHollow ? (hasLine ? 'stroke' : 'none') : 'all';
          return (
            <g key={gp.index}>
              <path
                d={gp.d}
                fill={gp.noFill ? 'none' : fillColor}
                fillOpacity={gp.noFill ? 0 : fillOpacity}
                stroke={gp.noLine ? 'none' : strokeColor}
                strokeWidth={gp.noLine ? 0 : strokeWidthPx}
                strokeOpacity={gp.noLine ? 0 : strokeOpacity}
                strokeDasharray={gp.noLine ? undefined : dashArray}
                strokeLinecap={lineCap}
                strokeLinejoin="round"
                pointerEvents={pathPointerEvents}
                markerStart={
                  shapeBeginArrow > 0 && !gp.closed && !gp.noLine
                    ? `url(#${shapeBeginMarkerId})`
                    : undefined
                }
                markerEnd={
                  shapeEndArrow > 0 && !gp.closed && !gp.noLine
                    ? `url(#${shapeEndMarkerId})`
                    : undefined
                }
              />
              {isInteractive && isHollow && hasLine && (
                <path
                  d={gp.d}
                  fill="none"
                  stroke="transparent"
                  strokeWidth={Math.max(10, strokeWidthPx + 8)}
                  strokeLinecap={lineCap}
                  strokeLinejoin="round"
                  pointerEvents="stroke"
                />
              )}
            </g>
          );
        })}

        {/* Foreign Bitmap/SVG image */}
        {shape.foreignData?.dataUrl && foreignTransform && (
          <image
            href={shape.foreignData.dataUrl}
            x={0}
            y={0}
            width={params.width}
            height={params.height}
            preserveAspectRatio="none"
            transform={foreignTransform}
            opacity={layerState.opacity}
          />
        )}

        {/* Group sub-shapes */}
        {shape.shapes.length > 0 && shape.shapes.map((child) => renderShapeNode(child, shapeChain))}

        {/* Text Block (hidden while inline textarea is editing this shape) */}
        {editingTextShapeId !== shape.id && (
          <ShapeTextBlock
            doc={doc}
            shape={shape}
            matrix={matrix}
            pageHeight={pageHeight}
            zoom={zoom}
            colorOverride={layerState.colorOverride}
            pointerEvents={isInteractive && isShapeHollow ? 'all' : 'none'}
          />
        )}
      </g>
    );
  };

  const renderedShapes = page.shapes.map((s) => renderShapeNode(s, []));

  return (
    <g
      pointerEvents={isBackgroundLayer ? 'none' : undefined}
      data-page-id={page.id}
      data-background-layer={isBackgroundLayer ? 'true' : undefined}
    >
      {backPage && (
        <ShapeRenderer
          doc={doc}
          page={backPage}
          zoom={zoom}
          selectedShapeIds={EMPTY_IDS}
          editingTextShapeId={null}
          activeTool="pointer"
          showConnectionPoints={false}
          isBackgroundLayer
          visitedPageIds={nextVisited}
        />
      )}

      {(markerDefs.length > 0 || shadowDefs.length > 0) && (
        <defs>
          {markerDefs}
          {shadowDefs}
        </defs>
      )}

      {renderedShapes}

      {connectionPointNodes.length > 0 && (
        <g
          data-layer="connection-points"
          pointerEvents={cpsInteractive ? undefined : 'none'}
        >
          {connectionPointNodes}
        </g>
      )}
    </g>
  );
}

function areIdArraysEqual(a: readonly number[], b: readonly number[]): boolean {
  if (a === b) return true;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) {
    if (a[i] !== b[i]) return false;
  }
  return true;
}

function areGlueTargetsEqual(
  a: GlueTarget | null | undefined,
  b: GlueTarget | null | undefined,
): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.shapeId === b.shapeId &&
    a.toCell === b.toCell &&
    a.toPart === b.toPart &&
    a.kind === b.kind &&
    a.point.x === b.point.x &&
    a.point.y === b.point.y
  );
}

function areSelectedConnPtsEqual(
  a: SelectedConnectionPoint | null | undefined,
  b: SelectedConnectionPoint | null | undefined,
): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return a.shapeId === b.shapeId && a.rowIndex === b.rowIndex && a.rowName === b.rowName;
}

function areShapeRendererPropsEqual(
  prev: ShapeRendererProps,
  next: ShapeRendererProps,
): boolean {
  return (
    prev.doc === next.doc &&
    prev.page === next.page &&
    prev.zoom === next.zoom &&
    prev.editingTextShapeId === next.editingTextShapeId &&
    prev.activeTool === next.activeTool &&
    prev.showConnectionPoints === next.showConnectionPoints &&
    prev.isConnectorDragging === next.isConnectorDragging &&
    prev.isBackgroundLayer === next.isBackgroundLayer &&
    prev.visitedPageIds === next.visitedPageIds &&
    prev.onPointerDownConnectionPoint === next.onPointerDownConnectionPoint &&
    prev.onContextMenuConnectionPoint === next.onContextMenuConnectionPoint &&
    areIdArraysEqual(prev.selectedShapeIds, next.selectedShapeIds) &&
    areGlueTargetsEqual(prev.activeGlueTarget, next.activeGlueTarget) &&
    areSelectedConnPtsEqual(prev.selectedConnectionPoint, next.selectedConnectionPoint)
  );
}

export const ShapeRenderer = memo(ShapeRendererImpl, areShapeRendererPropsEqual);
