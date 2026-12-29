import { getShapeTransformParams, type Point2D } from '@/core/geometry/transforms';
import { resolveEffectiveSections } from '@/core/shapesheet/inheritance';
import { parseMeasurement } from '@/core/units/units';
import type { VCell, VDocument, VRow, VSection, VShape } from '@/types/visio';

/** Maps a point from Visio local shape inches into the target output coordinate space. */
export type PointMapper = (pt: Point2D) => Point2D;

/** SVG path data and Geometry section flags produced from a single Visio Geometry section. */
export interface BuiltGeometryPath {
  index: number;
  d: string;
  noFill: boolean;
  noLine: boolean;
  noShow: boolean;
  noSnap: boolean;
  closed: boolean;
  hasMoveTo: boolean;
}

/** Options controlling Visio Geometry section path generation. */
export interface BuildPathOptions {
  width?: number;
  height?: number;
  mapPoint?: PointMapper;
  curveSamples?: number;
  precision?: number;
  /** Optional corner fillet radius in Visio inches (e.g. from the `Rounding` cell). */
  cornerRadius?: number;
  /** Optional document context for resolving Master-inherited Geometry sections & dimensions. */
  doc?: VDocument;
}

interface MapTransformInfo {
  flipHandedness: boolean;
  isUniformSimilarity: boolean;
  scale: number;
  ux: Point2D;
  uy: Point2D;
}

const DEFAULT_CURVE_SAMPLES = 24;
const DEFAULT_PRECISION = 4;
const EPSILON = 1e-9;
const CLOSE_EPSILON = 1e-6;
const COLLINEAR_CROSS_EPS = 1e-5;

interface FilletCorner {
  entry: Point2D;
  exit: Point2D;
}

interface SubpathCmd {
  kind: 'line' | 'raw';
  rawCmd?: string;
  start: Point2D;
  end: Point2D;
  roundable: boolean;
}

function computeFillet(
  prev: Point2D,
  curr: Point2D,
  next: Point2D,
  cornerRadius: number,
): FilletCorner | null {
  const inX = curr.x - prev.x;
  const inY = curr.y - prev.y;
  const outX = next.x - curr.x;
  const outY = next.y - curr.y;
  const lenIn = Math.hypot(inX, inY);
  const lenOut = Math.hypot(outX, outY);
  if (lenIn <= EPSILON || lenOut <= EPSILON) {
    return null;
  }

  const uInX = inX / lenIn;
  const uInY = inY / lenIn;
  const uOutX = outX / lenOut;
  const uOutY = outY / lenOut;
  const cross = uInX * uOutY - uInY * uOutX;
  if (Math.abs(cross) < COLLINEAR_CROSS_EPS) {
    return null;
  }

  const r = Math.min(cornerRadius, lenIn * 0.5, lenOut * 0.5);
  if (r <= EPSILON) {
    return null;
  }

  return {
    entry: { x: curr.x - uInX * r, y: curr.y - uInY * r },
    exit: { x: curr.x + uOutX * r, y: curr.y + uOutY * r },
  };
}

function emitSubpathWithFillet(
  subpathStart: Point2D,
  cmds: readonly SubpathCmd[],
  closed: boolean,
  cornerRadius: number,
  fmtPt: (pt: Point2D) => string,
  out: string[],
): void {
  const n = cmds.length;
  if (n === 0) {
    out.push(`M ${fmtPt(subpathStart)}`);
    return;
  }

  // Fillet i sits at the corner between cmds[i - 1] and cmds[i] (or closing corner for i = 0).
  const fillets: Array<FilletCorner | null> = new Array(n).fill(null);

  for (let i = 0; i < n; i += 1) {
    const prevIdx = i === 0 ? (closed ? n - 1 : -1) : i - 1;
    if (prevIdx < 0) continue;
    const prevCmd = cmds[prevIdx];
    const nextCmd = cmds[i];
    if (!prevCmd.roundable || !nextCmd.roundable) continue;
    if (prevCmd.kind !== 'line' || nextCmd.kind !== 'line') continue;
    fillets[i] = computeFillet(prevCmd.start, nextCmd.start, nextCmd.end, cornerRadius);
  }

  const startFillet = closed ? fillets[0] : null;
  out.push(`M ${fmtPt(startFillet ? startFillet.exit : subpathStart)}`);

  for (let i = 0; i < n; i += 1) {
    const cmd = cmds[i];
    if (cmd.kind === 'raw') {
      if (cmd.rawCmd) out.push(cmd.rawCmd);
      continue;
    }

    const endIdx = i + 1 < n ? i + 1 : closed ? 0 : -1;
    const endFillet = endIdx >= 0 ? fillets[endIdx] : null;

    if (endFillet) {
      out.push(`L ${fmtPt(endFillet.entry)}`);
      out.push(`Q ${fmtPt(cmd.end)} ${fmtPt(endFillet.exit)}`);
    } else {
      out.push(`L ${fmtPt(cmd.end)}`);
    }
  }

  if (closed) {
    out.push('Z');
  }
}

const identityMapper: PointMapper = (pt) => pt;

function readNumeric(cell: VCell | undefined, fallback = 0): number {
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }
  return fallback;
}

function readOptionalNumeric(cell: VCell | undefined): number | undefined {
  if (!cell) return undefined;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }
  return undefined;
}

function readBoolean(cell: VCell | undefined): boolean {
  if (!cell) return false;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue !== 0;
  }
  const normalized = cell.value?.trim().toLowerCase() ?? '';
  if (normalized === '1' || normalized === 'true') return true;
  if (normalized === '0' || normalized === 'false' || normalized === '') return false;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) && parsed !== 0;
}

function formatNum(value: number, precision: number): string {
  if (!Number.isFinite(value)) return '0';
  const factor = 10 ** precision;
  let rounded = Math.round(value * factor) / factor;
  if (Object.is(rounded, -0) || rounded === 0) rounded = 0;
  let text = rounded.toFixed(precision);
  if (precision > 0) {
    text = text.replace(/\.?0+$/, '');
  }
  return text === '-0' ? '0' : text;
}

function pointsClose(a: Point2D, b: Point2D, eps = CLOSE_EPSILON): boolean {
  return Math.hypot(a.x - b.x, a.y - b.y) <= eps;
}

function analyzeMapper(mapPoint: PointMapper): MapTransformInfo {
  const o = mapPoint({ x: 0, y: 0 });
  const px = mapPoint({ x: 1, y: 0 });
  const py = mapPoint({ x: 0, y: 1 });
  const ux = { x: px.x - o.x, y: px.y - o.y };
  const uy = { x: py.x - o.x, y: py.y - o.y };
  const det = ux.x * uy.y - ux.y * uy.x;
  const lenX = Math.hypot(ux.x, ux.y);
  const lenY = Math.hypot(uy.x, uy.y);
  const dot = ux.x * uy.x + ux.y * uy.y;

  const isUniformSimilarity =
    lenX > EPSILON &&
    lenY > EPSILON &&
    Math.abs(lenX - lenY) <= 1e-6 * Math.max(lenX, lenY) &&
    Math.abs(dot) <= 1e-6 * lenX * lenY;

  return {
    flipHandedness: det < 0,
    isUniformSimilarity,
    scale: lenX,
    ux,
    uy,
  };
}

function parseFormulaArgs(raw: string | undefined, expectedFn: string): string[] | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  const re = new RegExp(`^${expectedFn}\\s*\\(([\\s\\S]*)\\)$`, 'i');
  const match = re.exec(trimmed);
  if (!match) return null;
  const inner = match[1].trim();
  if (!inner) return [];
  return inner.split(',').map((part) => part.trim());
}

function parseFormulaNumber(token: string | undefined): number {
  if (!token) return Number.NaN;
  const trimmed = token.trim();
  if (!trimmed) return Number.NaN;
  const direct = Number(trimmed);
  if (Number.isFinite(direct)) return direct;
  const parsed = parseMeasurement(trimmed, 'IN');
  return Number.isFinite(parsed.value) ? parsed.value : Number.NaN;
}

function getSectionIndex(section: VSection, key?: string): number {
  if (typeof section.index === 'number' && Number.isFinite(section.index)) {
    return section.index;
  }
  if (key) {
    const colonMatch = /:(\d+)$/.exec(key);
    if (colonMatch) return Number(colonMatch[1]);
    const suffixMatch = /^Geometry(\d+)$/i.exec(key);
    if (suffixMatch) return Number(suffixMatch[1]);
  }
  return 0;
}

function getSortedActiveRows(rows: readonly VRow[]): VRow[] {
  return rows
    .map((row, pos) => ({
      row,
      pos,
      sortKey: typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : pos + 1,
    }))
    .filter((entry) => !entry.row.del)
    .sort((a, b) => (a.sortKey !== b.sortKey ? a.sortKey - b.sortKey : a.pos - b.pos))
    .map((entry) => entry.row);
}

function ccwDelta(fromAngle: number, toAngle: number): number {
  const twoPi = Math.PI * 2;
  return (((toAngle - fromAngle) % twoPi) + twoPi) % twoPi;
}

function isNonDecreasing(values: readonly number[]): boolean {
  for (let i = 1; i < values.length; i += 1) {
    if (values[i] < values[i - 1] - 1e-12) {
      return false;
    }
  }
  return true;
}

function buildClampedUniformKnots(numControlPoints: number, degree: number): number[] {
  const knots: number[] = [];
  const total = numControlPoints + degree + 1;
  const internalCount = total - 2 * (degree + 1);
  for (let i = 0; i <= degree; i += 1) knots.push(0);
  for (let i = 1; i <= internalCount; i += 1) knots.push(i);
  const maxVal = Math.max(1, internalCount + 1);
  for (let i = 0; i <= degree; i += 1) knots.push(maxVal);
  return knots;
}

function normalizeKnotVector(
  rawKnots: readonly number[],
  numControlPoints: number,
  degree: number,
): number[] {
  const required = numControlPoints + degree + 1;
  const valid = rawKnots.every((k) => Number.isFinite(k));
  if (valid && rawKnots.length === required && isNonDecreasing(rawKnots)) {
    const first = rawKnots[degree];
    const last = rawKnots[numControlPoints];
    if (last - first > EPSILON) {
      return [...rawKnots];
    }
  }

  if (
    valid &&
    rawKnots.length >= 2 &&
    rawKnots.length < required &&
    isNonDecreasing(rawKnots) &&
    rawKnots[rawKnots.length - 1] - rawKnots[0] > EPSILON
  ) {
    const missing = required - rawKnots.length;
    const padLeft = Math.floor(missing / 2);
    const padRight = missing - padLeft;
    const first = rawKnots[0];
    const last = rawKnots[rawKnots.length - 1];
    const padded = [
      ...Array<number>(padLeft).fill(first),
      ...rawKnots,
      ...Array<number>(padRight).fill(last),
    ];
    if (padded[numControlPoints] - padded[degree] > EPSILON) {
      return padded;
    }
  }

  return buildClampedUniformKnots(numControlPoints, degree);
}

/**
 * Evaluate the Cox-de Boor basis functions `N_{i, degree}(u)` over `[0, numControlPoints - 1]`.
 */
function evaluateBSplineBasis(
  u: number,
  degree: number,
  knots: readonly number[],
  numControlPoints: number,
): number[] {
  const basis = new Array<number>(numControlPoints).fill(0);

  // Degree 0 basis functions.
  for (let i = 0; i < numControlPoints; i += 1) {
    if (u >= knots[i] && u < knots[i + 1]) {
      basis[i] = 1;
    }
  }

  // Handle exact right endpoint of the knot domain.
  if (Math.abs(u - knots[numControlPoints]) <= 1e-12) {
    basis[numControlPoints - 1] = 1;
  }

  for (let p = 1; p <= degree; p += 1) {
    const next = new Array<number>(numControlPoints).fill(0);
    for (let i = 0; i < numControlPoints; i += 1) {
      let val = 0;
      const denom1 = knots[i + p] - knots[i];
      if (denom1 > 1e-12) {
        val += ((u - knots[i]) / denom1) * basis[i];
      }
      if (i + 1 < numControlPoints) {
        const denom2 = knots[i + p + 1] - knots[i + 1];
        if (denom2 > 1e-12) {
          val += ((knots[i + p + 1] - u) / denom2) * basis[i + 1];
        }
      }
      next[i] = val;
    }
    for (let i = 0; i < numControlPoints; i += 1) {
      basis[i] = next[i];
    }
  }

  return basis;
}

function sampleRationalBSpline(
  controlPoints: readonly Point2D[],
  weights: readonly number[],
  knots: readonly number[],
  degree: number,
  samples: number,
): Point2D[] {
  const n = controlPoints.length;
  if (n === 0) return [];
  if (n === 1) return [controlPoints[0]];

  const p = Math.min(Math.max(1, Math.round(degree)), n - 1);
  const resolvedKnots = normalizeKnotVector(knots, n, p);
  const uStart = resolvedKnots[p];
  const uEnd = resolvedKnots[n];
  if (uEnd - uStart <= EPSILON) {
    return [...controlPoints];
  }

  const out: Point2D[] = [];
  const stepCount = Math.max(4, samples);

  for (let s = 1; s <= stepCount; s += 1) {
    if (s === stepCount) {
      out.push(controlPoints[n - 1]);
      continue;
    }
    const u = uStart + ((uEnd - uStart) * s) / stepCount;
    const basis = evaluateBSplineBasis(u, p, resolvedKnots, n);
    let numX = 0;
    let numY = 0;
    let denom = 0;

    for (let i = 0; i < n; i += 1) {
      const w = weights[i] !== undefined && Number.isFinite(weights[i]) ? weights[i] : 1;
      const bw = basis[i] * w;
      numX += bw * controlPoints[i].x;
      numY += bw * controlPoints[i].y;
      denom += bw;
    }

    if (Math.abs(denom) > EPSILON) {
      out.push({ x: numX / denom, y: numY / denom });
    }
  }

  return out;
}

/** Build an SVG path and flags from a single Visio Geometry `VSection`. */
export function buildGeometryPath(
  section: VSection,
  options?: BuildPathOptions,
): BuiltGeometryPath {
  const width = options?.width ?? 1;
  const height = options?.height ?? 1;
  const mapPoint = options?.mapPoint ?? identityMapper;
  const curveSamples = Math.max(4, options?.curveSamples ?? DEFAULT_CURVE_SAMPLES);
  const precision = options?.precision ?? DEFAULT_PRECISION;
  const rawCornerRadius = options?.cornerRadius;
  const cornerRadius =
    typeof rawCornerRadius === 'number' &&
    Number.isFinite(rawCornerRadius) &&
    rawCornerRadius > CLOSE_EPSILON
      ? rawCornerRadius
      : 0;
  const mapInfo = analyzeMapper(mapPoint);

  const noFill = readBoolean(section.cells.NoFill);
  const noLine = readBoolean(section.cells.NoLine);
  const noShow = readBoolean(section.cells.NoShow);
  const noSnap = readBoolean(section.cells.NoSnap);
  const index = getSectionIndex(section);

  const rows = getSortedActiveRows(section.rows);
  const commands: string[] = [];
  let subpathCmds: SubpathCmd[] = [];

  const fmt = (v: number): string => formatNum(v, precision);
  const fmtPt = (localPt: Point2D): string => {
    const mapped = mapPoint(localPt);
    return `${fmt(mapped.x)} ${fmt(mapped.y)}`;
  };

  let current: Point2D | null = null;
  let subpathStart: Point2D | null = null;
  let subpathSegments = 0;
  let hasMoveTo = false;
  let closed = false;
  let subpathActive = false;

  const closeCurrentIfNeeded = (): void => {
    const shouldClose = Boolean(
      subpathStart && current && subpathSegments > 0 && pointsClose(current, subpathStart),
    );
    if (cornerRadius > 0 && subpathActive && subpathStart) {
      emitSubpathWithFillet(subpathStart, subpathCmds, shouldClose, cornerRadius, fmtPt, commands);
      subpathCmds = [];
      subpathActive = false;
    }
    if (shouldClose) {
      if (cornerRadius === 0) {
        commands.push('Z');
      }
      closed = true;
    }
    subpathSegments = 0;
  };

  const emitMoveTo = (pt: Point2D): void => {
    closeCurrentIfNeeded();
    if (cornerRadius === 0) {
      commands.push(`M ${fmtPt(pt)}`);
    } else {
      subpathCmds = [];
      subpathActive = true;
    }
    current = pt;
    subpathStart = pt;
    subpathSegments = 0;
    hasMoveTo = true;
  };

  const emitLineTo = (pt: Point2D, roundable = true): void => {
    if (!current) {
      emitMoveTo(pt);
      return;
    }
    if (cornerRadius === 0) {
      commands.push(`L ${fmtPt(pt)}`);
    } else {
      subpathCmds.push({
        kind: 'line',
        start: current,
        end: pt,
        roundable,
      });
    }
    current = pt;
    subpathSegments += 1;
  };

  const emitRaw = (rawCmd: string, end: Point2D): void => {
    if (cornerRadius === 0) {
      commands.push(rawCmd);
    } else if (current) {
      subpathCmds.push({
        kind: 'raw',
        rawCmd,
        start: current,
        end,
        roundable: false,
      });
    }
    current = end;
    subpathSegments += 1;
  };

  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    const rowType = (row.type ?? '').trim();
    const cells = row.cells;

    switch (rowType) {
      case 'MoveTo': {
        emitMoveTo({ x: readNumeric(cells.X), y: readNumeric(cells.Y) });
        break;
      }

      case 'LineTo': {
        emitLineTo({ x: readNumeric(cells.X), y: readNumeric(cells.Y) });
        break;
      }

      case 'RelMoveTo': {
        emitMoveTo({ x: readNumeric(cells.X) * width, y: readNumeric(cells.Y) * height });
        break;
      }

      case 'RelLineTo': {
        emitLineTo({ x: readNumeric(cells.X) * width, y: readNumeric(cells.Y) * height });
        break;
      }

      case 'RelCubBezTo': {
        const c1: Point2D = { x: readNumeric(cells.A) * width, y: readNumeric(cells.B) * height };
        const c2: Point2D = { x: readNumeric(cells.C) * width, y: readNumeric(cells.D) * height };
        const end: Point2D = { x: readNumeric(cells.X) * width, y: readNumeric(cells.Y) * height };
        if (!current) {
          emitMoveTo(end);
          break;
        }
        emitRaw(`C ${fmtPt(c1)} ${fmtPt(c2)} ${fmtPt(end)}`, end);
        break;
      }

      case 'RelQuadBezTo': {
        const c1: Point2D = { x: readNumeric(cells.A) * width, y: readNumeric(cells.B) * height };
        const end: Point2D = { x: readNumeric(cells.X) * width, y: readNumeric(cells.Y) * height };
        if (!current) {
          emitMoveTo(end);
          break;
        }
        emitRaw(`Q ${fmtPt(c1)} ${fmtPt(end)}`, end);
        break;
      }

      case 'ArcTo': {
        const end: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        const sagitta = readNumeric(cells.A);
        if (!current) {
          emitMoveTo(end);
          break;
        }

        const dx = end.x - current.x;
        const dy = end.y - current.y;
        const chordLen = Math.hypot(dx, dy);

        if (chordLen < EPSILON || Math.abs(sagitta) < EPSILON) {
          emitLineTo(end, false);
          break;
        }

        const absA = Math.abs(sagitta);
        const radius = (chordLen * chordLen * 0.25 + absA * absA) / (2 * absA);
        const largeArcFlag = absA > chordLen * 0.5 ? 1 : 0;

        // In Visio Y-up space, positive sagitta bulges right/CW of the chord vector,
        // which sweeps in the positive angle direction (sweep=1) in Y-up.
        const visioSweep = sagitta > 0 ? 1 : 0;
        const sweepFlag = mapInfo.flipHandedness ? 1 - visioSweep : visioSweep;

        if (mapInfo.isUniformSimilarity) {
          const rScaled = radius * mapInfo.scale;
          emitRaw(
            `A ${fmt(rScaled)} ${fmt(rScaled)} 0 ${largeArcFlag} ${sweepFlag} ${fmtPt(end)}`,
            end,
          );
        } else {
          // Sample circular arc in Visio space for non-uniform/skewed transforms.
          const midX = (current.x + end.x) * 0.5;
          const midY = (current.y + end.y) * 0.5;
          const nx = -dy / chordLen;
          const ny = dx / chordLen;
          const distToCenter = Math.sign(sagitta) * (radius - absA);
          const cx = midX + nx * distToCenter;
          const cy = midY + ny * distToCenter;
          const aStart = Math.atan2(current.y - cy, current.x - cx);
          const aEnd = Math.atan2(end.y - cy, end.x - cx);
          const span =
            sagitta > 0 ? ccwDelta(aStart, aEnd) : -ccwDelta(aEnd, aStart);

          for (let s = 1; s <= curveSamples; s += 1) {
            if (s === curveSamples) {
              emitLineTo(end, false);
            } else {
              const t = aStart + (span * s) / curveSamples;
              emitLineTo({ x: cx + radius * Math.cos(t), y: cy + radius * Math.sin(t) }, false);
            }
          }
        }
        break;
      }

      case 'EllipticalArcTo': {
        const end: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        const ctrl: Point2D = { x: readNumeric(cells.A), y: readNumeric(cells.B) };
        const axisAngle = readNumeric(cells.C, 0);
        const rawRatio = readNumeric(cells.D, 1);
        const ratio = Math.abs(rawRatio) > EPSILON ? Math.abs(rawRatio) : 1;

        if (!current) {
          emitMoveTo(end);
          break;
        }

        const cosA = Math.cos(axisAngle);
        const sinA = Math.sin(axisAngle);

        // Rotate by -axisAngle and scale Y by ratio so the ellipse becomes a circle of radius rx.
        const toCircle = (pt: Point2D): Point2D => ({
          x: pt.x * cosA + pt.y * sinA,
          y: (-pt.x * sinA + pt.y * cosA) * ratio,
        });

        const q0 = toCircle(current);
        const qc = toCircle(ctrl);
        const q1 = toCircle(end);

        const denom =
          2 * (q0.x * (qc.y - q1.y) + qc.x * (q1.y - q0.y) + q1.x * (q0.y - qc.y));

        if (!Number.isFinite(denom) || Math.abs(denom) < 1e-12) {
          emitLineTo(end, false);
          break;
        }

        const q0s = q0.x * q0.x + q0.y * q0.y;
        const qcs = qc.x * qc.x + qc.y * qc.y;
        const q1s = q1.x * q1.x + q1.y * q1.y;

        const cx = (q0s * (qc.y - q1.y) + qcs * (q1.y - q0.y) + q1s * (q0.y - qc.y)) / denom;
        const cy = (q0s * (q1.x - qc.x) + qcs * (q0.x - q1.x) + q1s * (qc.x - q0.x)) / denom;
        const rx = Math.hypot(q0.x - cx, q0.y - cy);
        const ry = rx / ratio;

        if (!Number.isFinite(rx) || !Number.isFinite(ry) || rx < EPSILON || ry < EPSILON) {
          emitLineTo(end, false);
          break;
        }

        const t0 = Math.atan2(q0.y - cy, q0.x - cx);
        const tc = Math.atan2(qc.y - cy, qc.x - cx);
        const t1 = Math.atan2(q1.y - cy, q1.x - cx);

        const isCcw = ccwDelta(t0, tc) < ccwDelta(t0, t1);
        const span = isCcw ? ccwDelta(t0, t1) : -ccwDelta(t1, t0);
        const largeArcFlag = Math.abs(span) > Math.PI ? 1 : 0;

        if (mapInfo.isUniformSimilarity) {
          const visioSweep = isCcw ? 1 : 0;
          const sweepFlag = mapInfo.flipHandedness ? 1 - visioSweep : visioSweep;
          const axisX = mapInfo.ux.x * cosA + mapInfo.uy.x * sinA;
          const axisY = mapInfo.ux.y * cosA + mapInfo.uy.y * sinA;
          const rotDeg = (Math.atan2(axisY, axisX) * 180) / Math.PI;
          emitRaw(
            `A ${fmt(rx * mapInfo.scale)} ${fmt(ry * mapInfo.scale)} ${fmt(rotDeg)} ${largeArcFlag} ${sweepFlag} ${fmtPt(end)}`,
            end,
          );
        } else {
          const cyEllipse = cy / ratio;
          for (let s = 1; s <= curveSamples; s += 1) {
            if (s === curveSamples) {
              emitLineTo(end, false);
            } else {
              const t = t0 + (span * s) / curveSamples;
              const lx = cx + rx * Math.cos(t);
              const ly = cyEllipse + ry * Math.sin(t);
              emitLineTo(
                {
                  x: lx * cosA - ly * sinA,
                  y: lx * sinA + ly * cosA,
                },
                false,
              );
            }
          }
        }
        break;
      }

      case 'Ellipse': {
        const center: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        const axis1Pt: Point2D = { x: readNumeric(cells.A), y: readNumeric(cells.B) };
        const axis2Pt: Point2D = { x: readNumeric(cells.C), y: readNumeric(cells.D) };

        const u: Point2D = { x: axis1Pt.x - center.x, y: axis1Pt.y - center.y };
        const v: Point2D = { x: axis2Pt.x - center.x, y: axis2Pt.y - center.y };
        const rx = Math.hypot(u.x, u.y);
        const ry = Math.hypot(v.x, v.y);

        if (rx < EPSILON || ry < EPSILON) {
          break;
        }

        const opp: Point2D = { x: center.x - u.x, y: center.y - u.y };
        const dot = u.x * v.x + u.y * v.y;
        const isOrthogonal = Math.abs(dot) <= 1e-6 * rx * ry;

        closeCurrentIfNeeded();
        commands.push(`M ${fmtPt(axis1Pt)}`);
        hasMoveTo = true;

        if (isOrthogonal && mapInfo.isUniformSimilarity) {
          const mappedU: Point2D = {
            x: mapInfo.ux.x * u.x + mapInfo.uy.x * u.y,
            y: mapInfo.ux.y * u.x + mapInfo.uy.y * u.y,
          };
          const rotDeg = (Math.atan2(mappedU.y, mappedU.x) * 180) / Math.PI;
          const cross = u.x * v.y - u.y * v.x;
          const visioSweep = cross >= 0 ? 1 : 0;
          const sweepFlag = mapInfo.flipHandedness ? 1 - visioSweep : visioSweep;
          const r1 = fmt(rx * mapInfo.scale);
          const r2 = fmt(ry * mapInfo.scale);
          const rot = fmt(rotDeg);
          commands.push(`A ${r1} ${r2} ${rot} 0 ${sweepFlag} ${fmtPt(opp)}`);
          commands.push(`A ${r1} ${r2} ${rot} 0 ${sweepFlag} ${fmtPt(axis1Pt)}`);
          commands.push('Z');
        } else {
          const samples = Math.max(curveSamples, 32);
          for (let s = 1; s < samples; s += 1) {
            const t = (Math.PI * 2 * s) / samples;
            const cosT = Math.cos(t);
            const sinT = Math.sin(t);
            commands.push(
              `L ${fmtPt({
                x: center.x + u.x * cosT + v.x * sinT,
                y: center.y + u.y * cosT + v.y * sinT,
              })}`,
            );
          }
          commands.push('Z');
        }

        current = axis1Pt;
        subpathStart = axis1Pt;
        subpathSegments = 0;
        closed = true;
        break;
      }

      case 'PolylineTo': {
        const end: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        const formula = cells.A?.formula ?? cells.A?.value;
        const args = parseFormulaArgs(formula, 'POLYLINE');
        if (args && args.length >= 4) {
          const xType = parseFormulaNumber(args[0]);
          const yType = parseFormulaNumber(args[1]);
          const sx = xType === 1 ? width : 1;
          const sy = yType === 1 ? height : 1;

          for (let j = 2; j + 1 < args.length; j += 2) {
            const px = parseFormulaNumber(args[j]);
            const py = parseFormulaNumber(args[j + 1]);
            if (Number.isFinite(px) && Number.isFinite(py)) {
              emitLineTo({ x: px * sx, y: py * sy });
            }
          }
        }
        emitLineTo(end);
        break;
      }

      case 'SplineStart': {
        const controlPoints: Point2D[] = [];
        const knots: number[] = [];

        if (current) {
          controlPoints.push(current);
        }

        const startPt: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        controlPoints.push(startPt);

        const degree = readNumeric(cells.D, 3);
        const knotA = readOptionalNumeric(cells.A);
        const knotC = readOptionalNumeric(cells.C);
        if (knotC !== undefined) knots.push(knotC);
        if (knotA !== undefined) knots.push(knotA);

        // Consume consecutive SplineKnot rows.
        while (i + 1 < rows.length && (rows[i + 1].type ?? '').trim() === 'SplineKnot') {
          i += 1;
          const knotRow = rows[i];
          controlPoints.push({
            x: readNumeric(knotRow.cells.X),
            y: readNumeric(knotRow.cells.Y),
          });
          const kn = readOptionalNumeric(knotRow.cells.A);
          if (kn !== undefined) knots.push(kn);
        }

        const weights = new Array<number>(controlPoints.length).fill(1);
        const sampled = sampleRationalBSpline(
          controlPoints,
          weights,
          knots,
          degree,
          Math.max(curveSamples, controlPoints.length * 8),
        );

        for (const pt of sampled) {
          emitLineTo(pt, false);
        }
        break;
      }

      case 'SplineKnot': {
        // Standalone orphan SplineKnot without a preceding SplineStart.
        emitLineTo({ x: readNumeric(cells.X), y: readNumeric(cells.Y) }, false);
        break;
      }

      case 'NURBSTo': {
        const end: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        const knotSecondLast = readOptionalNumeric(cells.A);
        const weightLast = readNumeric(cells.B, 1);
        const knotFirst = readOptionalNumeric(cells.C);
        const weightFirst = readNumeric(cells.D, 1);
        const formula = cells.E?.formula ?? cells.E?.value;
        const args = parseFormulaArgs(formula, 'NURBS');

        if (!args || args.length < 4 || !current) {
          emitLineTo(end, false);
          break;
        }

        const knotLast = parseFormulaNumber(args[0]);
        const degree = parseFormulaNumber(args[1]);
        const xType = parseFormulaNumber(args[2]);
        const yType = parseFormulaNumber(args[3]);
        const sx = xType === 1 ? width : 1;
        const sy = yType === 1 ? height : 1;

        const controlPoints: Point2D[] = [current];
        const weights: number[] = [weightFirst];
        const knots: number[] = [];
        if (knotFirst !== undefined) knots.push(knotFirst);

        for (let j = 4; j + 3 < args.length; j += 4) {
          const px = parseFormulaNumber(args[j]);
          const py = parseFormulaNumber(args[j + 1]);
          const ki = parseFormulaNumber(args[j + 2]);
          const wi = parseFormulaNumber(args[j + 3]);
          if (Number.isFinite(px) && Number.isFinite(py)) {
            controlPoints.push({ x: px * sx, y: py * sy });
            weights.push(Number.isFinite(wi) ? wi : 1);
            if (Number.isFinite(ki)) knots.push(ki);
          }
        }

        controlPoints.push(end);
        weights.push(weightLast);
        if (knotSecondLast !== undefined) knots.push(knotSecondLast);
        if (Number.isFinite(knotLast)) knots.push(knotLast);

        const resolvedDegree = Number.isFinite(degree) ? degree : 3;
        const sampled = sampleRationalBSpline(
          controlPoints,
          weights,
          knots,
          resolvedDegree,
          Math.max(curveSamples, controlPoints.length * 8),
        );

        for (const pt of sampled) {
          emitLineTo(pt, false);
        }
        break;
      }

      case 'InfiniteLine': {
        const p0: Point2D = { x: readNumeric(cells.X), y: readNumeric(cells.Y) };
        const p1: Point2D = { x: readNumeric(cells.A), y: readNumeric(cells.B) };
        const dx = p1.x - p0.x;
        const dy = p1.y - p0.y;
        const len = Math.hypot(dx, dy);
        if (len < EPSILON) break;

        const ux = dx / len;
        const uy = dy / len;
        const span = Math.max(width, height, 100) * 10;
        const startPt: Point2D = { x: p0.x - ux * span, y: p0.y - uy * span };
        const endPt: Point2D = { x: p0.x + ux * span, y: p0.y + uy * span };

        emitMoveTo(startPt);
        emitLineTo(endPt);
        break;
      }

      default:
        break;
    }
  }

  closeCurrentIfNeeded();

  return {
    index,
    d: commands.join(' '),
    noFill,
    noLine,
    noShow,
    noSnap,
    closed,
    hasMoveTo,
  };
}

/**
 * Build SVG path descriptors for all Geometry sections on a shape,
 * sorted by section index and skipping hidden (`NoShow`) sections.
 */
export function buildShapePaths(
  shape: VShape,
  options?: Omit<BuildPathOptions, 'width' | 'height'>,
): BuiltGeometryPath[] {
  const doc = options?.doc;
  const { width, height } = getShapeTransformParams(shape, doc);
  const sections: Record<string, VSection> = doc
    ? Object.fromEntries(
        Object.entries(resolveEffectiveSections(doc, shape)).map(([k, entry]) => [k, entry.section]),
      )
    : shape.sheet.sections;

  const geometryEntries = Object.entries(sections)
    .filter(([key, section]) => section.name === 'Geometry' || /^Geometry(?::\d+|\d+)$/i.test(key))
    .map(([key, section]) => ({
      section,
      index: getSectionIndex(section, key),
    }))
    .sort((a, b) => a.index - b.index);

  const built: BuiltGeometryPath[] = [];
  for (const entry of geometryEntries) {
    const path = buildGeometryPath(entry.section, {
      ...options,
      width,
      height,
    });
    if (!path.noShow) {
      built.push({ ...path, index: entry.index });
    }
  }

  return built;
}
