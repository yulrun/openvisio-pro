/**
 * Visio Dimensioning Engine.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Computes live engineering & architectural dimension geometry and formatted
 * measurements in Visio internal coordinates (IN, bottom-left Y-up, RAD CCW).
 */

import type { Point2D } from '@/core/geometry/transforms';
import { resolvePageCell, resolveShapeCell } from '@/core/shapesheet/inheritance';
import { formatMeasurement, parseMeasurement } from '@/core/units/units';
import type { VCell, VDocument, VPage, VRow, VShape, VisioUnit } from '@/types/visio';

export type DimensionKind =
  | 'aligned'
  | 'horizontal'
  | 'vertical'
  | 'architectural'
  | 'radius'
  | 'diameter'
  | 'angle'
  | 'datum';

export interface DimensionSegment {
  from: Point2D;
  to: Point2D;
}

export interface DimensionRenderGeometry {
  kind: DimensionKind;
  begin: Point2D;
  end: Point2D;
  dimStart: Point2D;
  dimEnd: Point2D;
  extensionLines: DimensionSegment[];
  dimensionLine?: DimensionSegment;
  arcPathPoints?: Point2D[];
  tickStyle: 'arrow' | 'slash' | 'dot';
  labelPoint: Point2D;
  labelAngleDeg: number; // auto-flipped to stay upright (-90 < angle <= 90)
  labelText: string;
  controlPoint: Point2D; // page-space coords for yellow diamond offset handle
  datumPoint?: Point2D;
}

const DEFAULT_OFFSET_IN = 0.5;
const EXTENSION_GAP_IN = 0.06;
const EXTENSION_OVERSHOOT_IN = 0.1;
const ARC_SEGMENTS = 24;
const EPSILON = 1e-6;

const VALID_DIMENSION_KINDS = new Set<string>([
  'aligned',
  'horizontal',
  'vertical',
  'architectural',
  'radius',
  'diameter',
  'angle',
  'datum',
]);

const LENGTH_UNIT_MAP: Record<string, VisioUnit> = {
  in: 'IN',
  ft: 'FT',
  'ft-in': 'F.I',
  'f.i': 'F.I',
  mm: 'MM',
  cm: 'CM',
  m: 'M',
};

function findActiveUserRow(shape: VShape, rowName: string): VRow | undefined {
  const userSection = shape.sheet.sections.User;
  if (!userSection) {
    return undefined;
  }
  return userSection.rows.find((row) => row.del !== true && row.name === rowName);
}

function readCellNumeric(cell: VCell | undefined, defaultUnit: VisioUnit = 'IN'): number | undefined {
  if (!cell) {
    return undefined;
  }
  if (cell.numericValue !== undefined && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const raw = cell.value.trim();
  if (raw === '') {
    return undefined;
  }
  const parsedNum = Number(raw);
  if (Number.isFinite(parsedNum)) {
    return parsedNum;
  }
  const measured = parseMeasurement(raw, defaultUnit);
  if (Number.isFinite(measured.value)) {
    return measured.value;
  }
  return undefined;
}

function readPropertyValue(doc: VDocument, shape: VShape, rowName: string): string | undefined {
  const resolved = resolveShapeCell(doc, shape, 'Value', 'Property', rowName);
  if (!resolved || resolved.origin === 'default') {
    return undefined;
  }
  return resolved.cell.value;
}

function normalizeUprightAngleDeg(angleDeg: number): number {
  let a = ((angleDeg % 360) + 360) % 360;
  if (a > 180) {
    a -= 360;
  }
  if (a > 90) {
    a -= 180;
  }
  if (a <= -90) {
    a += 180;
  }
  return Object.is(a, -0) ? 0 : a;
}

function midpoint(a: Point2D, b: Point2D): Point2D {
  return { x: (a.x + b.x) * 0.5, y: (a.y + b.y) * 0.5 };
}

function buildExtensionLine(
  anchor: Point2D,
  target: Point2D,
  fallbackDir: Point2D,
  gap: number,
  overshoot: number,
): DimensionSegment {
  const dx = target.x - anchor.x;
  const dy = target.y - anchor.y;
  const dist = Math.hypot(dx, dy);
  const ux = dist > EPSILON ? dx / dist : fallbackDir.x;
  const uy = dist > EPSILON ? dy / dist : fallbackDir.y;
  const actualGap = dist > gap ? gap : 0;

  return {
    from: { x: anchor.x + ux * actualGap, y: anchor.y + uy * actualGap },
    to: { x: target.x + ux * overshoot, y: target.y + uy * overshoot },
  };
}

function readDrawingScaleFactor(page: VPage): number {
  const pageScaleCell = resolvePageCell(page, 'PageScale')?.cell;
  const drawingScaleCell = resolvePageCell(page, 'DrawingScale')?.cell;
  const pageScale = readCellNumeric(pageScaleCell, 'IN') ?? 1;
  const drawingScale = readCellNumeric(drawingScaleCell, 'IN') ?? 1;

  if (!Number.isFinite(pageScale) || Math.abs(pageScale) < EPSILON) {
    return 1;
  }
  if (!Number.isFinite(drawingScale) || Math.abs(drawingScale) < EPSILON) {
    return 1;
  }
  return drawingScale / pageScale;
}

function readShapeEndpoints(
  doc: VDocument,
  shape: VShape,
  overrides?: { begin?: Point2D; end?: Point2D },
): { begin: Point2D; end: Point2D } {
  const pinX = readCellNumeric(resolveShapeCell(doc, shape, 'PinX')?.cell, 'IN') ?? 0;
  const pinY = readCellNumeric(resolveShapeCell(doc, shape, 'PinY')?.cell, 'IN') ?? 0;
  const width = readCellNumeric(resolveShapeCell(doc, shape, 'Width')?.cell, 'IN') ?? 0;

  const beginX =
    overrides?.begin?.x ??
    readCellNumeric(shape.sheet.cells.BeginX, 'IN') ??
    pinX - width * 0.5;
  const beginY =
    overrides?.begin?.y ??
    readCellNumeric(shape.sheet.cells.BeginY, 'IN') ??
    pinY;
  const endX =
    overrides?.end?.x ??
    readCellNumeric(shape.sheet.cells.EndX, 'IN') ??
    pinX + width * 0.5;
  const endY =
    overrides?.end?.y ??
    readCellNumeric(shape.sheet.cells.EndY, 'IN') ??
    pinY;

  return {
    begin: { x: beginX, y: beginY },
    end: { x: endX, y: endY },
  };
}

function parsePrecision(raw: string | undefined, fallback: number): number {
  if (raw === undefined || raw.trim() === '') {
    return fallback;
  }
  const n = Number(raw);
  if (!Number.isFinite(n)) {
    return fallback;
  }
  return Math.max(0, Math.min(3, Math.round(n)));
}

function parseShowUnits(raw: string | undefined): boolean {
  if (raw === undefined || raw.trim() === '') {
    return true;
  }
  const normalized = raw.trim().toLowerCase();
  if (normalized === '0' || normalized === 'false') {
    return false;
  }
  return true;
}

/** Return `true` when `shape` represents a Visio dimensioning shape. */
export function isDimensionShape(shape: VShape): boolean {
  const markerRow = findActiveUserRow(shape, 'visDimension');
  if (markerRow) {
    const cell = markerRow.cells.Value;
    const val = cell?.value.trim().toLowerCase();
    if (val === '1' || val === 'true' || cell?.numericValue === 1) {
      return true;
    }
  }

  const kindRow = findActiveUserRow(shape, 'DimensionKind');
  if (kindRow) {
    const val = kindRow.cells.Value?.value.trim();
    if (val && val.length > 0) {
      return true;
    }
  }

  return false;
}

/** Extract the `DimensionKind` from a shape's `User.DimensionKind` row, or `null` if absent/invalid. */
export function getDimensionKind(shape: VShape): DimensionKind | null {
  const kindRow = findActiveUserRow(shape, 'DimensionKind');
  if (!kindRow) {
    return null;
  }
  const raw = kindRow.cells.Value?.value.trim().toLowerCase();
  if (!raw || !VALID_DIMENSION_KINDS.has(raw)) {
    return null;
  }
  return raw as DimensionKind;
}

/** Read the perpendicular offset distance (in inches) from `Control.Row_1.Y` (default `0.5`). */
export function readDimensionOffset(shape: VShape): number {
  const controlSection = shape.sheet.sections.Control;
  if (!controlSection) {
    return DEFAULT_OFFSET_IN;
  }
  const row =
    controlSection.rows.find((r) => r.del !== true && r.name === 'Row_1') ??
    controlSection.rows.find((r) => r.del !== true && r.index === 1);
  const val = readCellNumeric(row?.cells.Y, 'IN');
  return val !== undefined ? val : DEFAULT_OFFSET_IN;
}

/**
 * Format the live measured value for a dimension shape according to page
 * `DrawingScale / PageScale` and the shape's `Property` rows.
 */
export function formatDimensionMeasurement(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  overrides?: { begin?: Point2D; end?: Point2D },
): string {
  const kind: DimensionKind = getDimensionKind(shape) ?? 'aligned';
  const { begin, end } = readShapeEndpoints(doc, shape, overrides);
  const scaleFactor = readDrawingScaleFactor(page);

  const rawUnits = readPropertyValue(doc, shape, 'Units')?.trim().toLowerCase();
  const precision = parsePrecision(
    readPropertyValue(doc, shape, 'Precision'),
    kind === 'angle' ? 1 : 2,
  );
  const showUnits = parseShowUnits(readPropertyValue(doc, shape, 'ShowUnits'));

  const prefixRaw = readPropertyValue(doc, shape, 'Prefix');
  const prefix = prefixRaw !== undefined ? prefixRaw : kind === 'diameter' ? 'Ø ' : '';
  const suffix = readPropertyValue(doc, shape, 'Suffix') ?? '';

  if (kind === 'angle') {
    const angleRad = Math.atan2(end.y - begin.y, end.x - begin.x);
    const angleDeg = Math.abs((angleRad * 180) / Math.PI);
    const formatted = `${angleDeg.toFixed(precision)}${showUnits ? '°' : ''}`;
    return `${prefix}${formatted}${suffix}`;
  }

  const defaultUnitKey = kind === 'architectural' ? 'ft-in' : 'in';
  const unitKey = rawUnits && rawUnits in LENGTH_UNIT_MAP ? rawUnits : defaultUnitKey;
  const visioUnit = LENGTH_UNIT_MAP[unitKey];

  if (kind === 'datum') {
    const sx = begin.x * scaleFactor;
    const sy = begin.y * scaleFactor;

    if (visioUnit === 'F.I' && showUnits) {
      const fx = formatMeasurement(sx, 'F.I', {
        precision,
        trimTrailingZeros: false,
        includeUnit: true,
      });
      const fy = formatMeasurement(sy, 'F.I', {
        precision,
        trimTrailingZeros: false,
        includeUnit: true,
      });
      return `${prefix}(${fx}, ${fy})${suffix}`;
    }

    const nx = formatMeasurement(sx, visioUnit, {
      precision,
      trimTrailingZeros: false,
      includeUnit: false,
    });
    const ny = formatMeasurement(sy, visioUnit, {
      precision,
      trimTrailingZeros: false,
      includeUnit: false,
    });
    const unitLabel = showUnits && unitKey !== 'ft-in' ? ` ${unitKey}` : '';
    return `${prefix}(${nx}, ${ny})${unitLabel}${suffix}`;
  }

  let rawLengthInches: number;
  switch (kind) {
    case 'horizontal':
      rawLengthInches = Math.abs(end.x - begin.x);
      break;
    case 'vertical':
      rawLengthInches = Math.abs(end.y - begin.y);
      break;
    case 'aligned':
    case 'architectural':
    case 'radius':
    case 'diameter':
      rawLengthInches = Math.hypot(end.x - begin.x, end.y - begin.y);
      break;
  }

  const scaledLength = rawLengthInches * scaleFactor;
  const formatted = formatMeasurement(scaledLength, visioUnit, {
    precision,
    trimTrailingZeros: false,
    includeUnit: showUnits,
  });

  return `${prefix}${formatted}${suffix}`;
}

/**
 * Compute full page-space rendering geometry for a dimension shape,
 * including extension lines, dimension line / arc, tick style, upright label
 * placement, formatted text, and offset control diamond handle position.
 */
export function computeDimensionGeometry(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  overrides?: { begin?: Point2D; end?: Point2D; offset?: number },
): DimensionRenderGeometry {
  const kind: DimensionKind = getDimensionKind(shape) ?? 'aligned';
  const { begin, end } = readShapeEndpoints(doc, shape, overrides);
  const offset = overrides?.offset ?? readDimensionOffset(shape);
  const labelText = formatDimensionMeasurement(doc, page, shape, { begin, end });

  switch (kind) {
    case 'horizontal': {
      const dimY = begin.y + offset;
      const dimStart: Point2D = { x: begin.x, y: dimY };
      const dimEnd: Point2D = { x: end.x, y: dimY };
      const fallbackDir: Point2D = { x: 0, y: offset >= 0 ? 1 : -1 };
      const mid = midpoint(dimStart, dimEnd);

      return {
        kind,
        begin,
        end,
        dimStart,
        dimEnd,
        extensionLines: [
          buildExtensionLine(begin, dimStart, fallbackDir, EXTENSION_GAP_IN, EXTENSION_OVERSHOOT_IN),
          buildExtensionLine(end, dimEnd, fallbackDir, EXTENSION_GAP_IN, EXTENSION_OVERSHOOT_IN),
        ],
        dimensionLine: { from: dimStart, to: dimEnd },
        tickStyle: 'arrow',
        labelPoint: mid,
        labelAngleDeg: 0,
        labelText,
        controlPoint: mid,
      };
    }

    case 'vertical': {
      const dimX = begin.x + offset;
      const dimStart: Point2D = { x: dimX, y: begin.y };
      const dimEnd: Point2D = { x: dimX, y: end.y };
      const fallbackDir: Point2D = { x: offset >= 0 ? 1 : -1, y: 0 };
      const mid = midpoint(dimStart, dimEnd);

      return {
        kind,
        begin,
        end,
        dimStart,
        dimEnd,
        extensionLines: [
          buildExtensionLine(begin, dimStart, fallbackDir, EXTENSION_GAP_IN, EXTENSION_OVERSHOOT_IN),
          buildExtensionLine(end, dimEnd, fallbackDir, EXTENSION_GAP_IN, EXTENSION_OVERSHOOT_IN),
        ],
        dimensionLine: { from: dimStart, to: dimEnd },
        tickStyle: 'arrow',
        labelPoint: mid,
        labelAngleDeg: -90,
        labelText,
        controlPoint: mid,
      };
    }

    case 'aligned':
    case 'architectural': {
      const dx = end.x - begin.x;
      const dy = end.y - begin.y;
      const len = Math.hypot(dx, dy);
      const ux = len < EPSILON ? 1 : dx / len;
      const uy = len < EPSILON ? 0 : dy / len;
      const nx = len < EPSILON ? 0 : -uy;
      const ny = len < EPSILON ? 1 : ux;

      const dimStart: Point2D = { x: begin.x + nx * offset, y: begin.y + ny * offset };
      const dimEnd: Point2D = { x: end.x + nx * offset, y: end.y + ny * offset };
      const dirSign = offset >= 0 ? 1 : -1;
      const fallbackDir: Point2D = { x: nx * dirSign, y: ny * dirSign };
      const mid = midpoint(dimStart, dimEnd);
      const labelAngleDeg =
        len < EPSILON ? 0 : normalizeUprightAngleDeg((Math.atan2(dy, dx) * 180) / Math.PI);

      return {
        kind,
        begin,
        end,
        dimStart,
        dimEnd,
        extensionLines: [
          buildExtensionLine(begin, dimStart, fallbackDir, EXTENSION_GAP_IN, EXTENSION_OVERSHOOT_IN),
          buildExtensionLine(end, dimEnd, fallbackDir, EXTENSION_GAP_IN, EXTENSION_OVERSHOOT_IN),
        ],
        dimensionLine: { from: dimStart, to: dimEnd },
        tickStyle: kind === 'architectural' ? 'slash' : 'arrow',
        labelPoint: mid,
        labelAngleDeg,
        labelText,
        controlPoint: mid,
      };
    }

    case 'radius':
    case 'diameter': {
      const dx = end.x - begin.x;
      const dy = end.y - begin.y;
      const len = Math.hypot(dx, dy);
      const nx = len < EPSILON ? 0 : -dy / len;
      const ny = len < EPSILON ? 1 : dx / len;
      const mid = midpoint(begin, end);
      const labelAngleDeg =
        len < EPSILON ? 0 : normalizeUprightAngleDeg((Math.atan2(dy, dx) * 180) / Math.PI);

      return {
        kind,
        begin,
        end,
        dimStart: { x: begin.x, y: begin.y },
        dimEnd: { x: end.x, y: end.y },
        extensionLines: [],
        dimensionLine: { from: begin, to: end },
        tickStyle: 'arrow',
        labelPoint: { x: mid.x + nx * 0.14, y: mid.y + ny * 0.14 },
        labelAngleDeg,
        labelText,
        controlPoint: { x: mid.x + nx * offset, y: mid.y + ny * offset },
      };
    }

    case 'angle': {
      const span = Math.hypot(end.x - begin.x, end.y - begin.y);
      const hasCustomOffset =
        overrides?.offset !== undefined || Math.abs(offset - DEFAULT_OFFSET_IN) > 1e-4;
      const radius = hasCustomOffset
        ? Math.max(0.2, Math.abs(offset))
        : Math.max(0.25, span * 0.5);

      const theta = Math.atan2(end.y - begin.y, end.x - begin.x);
      const arcPathPoints: Point2D[] = [];
      for (let i = 0; i <= ARC_SEGMENTS; i += 1) {
        const a = (theta * i) / ARC_SEGMENTS;
        arcPathPoints.push({
          x: begin.x + radius * Math.cos(a),
          y: begin.y + radius * Math.sin(a),
        });
      }

      const dimStart = arcPathPoints[0];
      const dimEnd = arcPathPoints[arcPathPoints.length - 1];
      const midAngle = theta * 0.5;
      const actualGap = radius > EXTENSION_GAP_IN ? EXTENSION_GAP_IN : 0;

      const extensionLines: DimensionSegment[] = [
        {
          from: { x: begin.x + actualGap, y: begin.y },
          to: { x: begin.x + radius + EXTENSION_OVERSHOOT_IN, y: begin.y },
        },
        {
          from: {
            x: begin.x + Math.cos(theta) * actualGap,
            y: begin.y + Math.sin(theta) * actualGap,
          },
          to: {
            x: begin.x + Math.cos(theta) * (radius + EXTENSION_OVERSHOOT_IN),
            y: begin.y + Math.sin(theta) * (radius + EXTENSION_OVERSHOOT_IN),
          },
        },
      ];

      return {
        kind,
        begin,
        end,
        dimStart,
        dimEnd,
        extensionLines,
        arcPathPoints,
        tickStyle: 'arrow',
        labelPoint: {
          x: begin.x + (radius + 0.16) * Math.cos(midAngle),
          y: begin.y + (radius + 0.16) * Math.sin(midAngle),
        },
        labelAngleDeg: 0,
        labelText,
        controlPoint: {
          x: begin.x + radius * Math.cos(midAngle),
          y: begin.y + radius * Math.sin(midAngle),
        },
      };
    }

    case 'datum': {
      const hasExplicitLeader =
        overrides?.end !== undefined || Math.hypot(end.x - begin.x, end.y - begin.y) > 1e-4;
      const leaderEnd: Point2D = hasExplicitLeader
        ? { x: end.x, y: end.y }
        : { x: begin.x + 0.35, y: begin.y + offset };

      return {
        kind,
        begin,
        end: leaderEnd,
        dimStart: { x: begin.x, y: begin.y },
        dimEnd: leaderEnd,
        extensionLines: [],
        dimensionLine: { from: begin, to: leaderEnd },
        tickStyle: 'dot',
        labelPoint: {
          x: leaderEnd.x + (leaderEnd.x >= begin.x ? 0.08 : -0.08),
          y: leaderEnd.y,
        },
        labelAngleDeg: 0,
        labelText,
        controlPoint: { x: leaderEnd.x, y: leaderEnd.y },
        datumPoint: { x: begin.x, y: begin.y },
      };
    }
  }
}
