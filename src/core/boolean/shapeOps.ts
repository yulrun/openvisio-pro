/**
 * Developer Boolean Operations on Visio 2D Shapes powered by `polybooljs`.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP,
 * angles in Radians (RAD), counter-clockwise.
 */

// @ts-expect-error polybooljs v1.2.2 ships without bundled TypeScript declarations
import PolyBoolRaw from 'polybooljs';

import { cloneCell, createCell, createShape } from '@/core/document/factory';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import {
  applyMatrix,
  getShapeLocalToPageMatrix,
  type Point2D,
} from '@/core/geometry/transforms';
import type { VCell, VRow, VSection, VShape } from '@/types/visio';

/** Visio Developer tab boolean shape operations. */
export type BooleanOp = 'union' | 'combine' | 'fragment' | 'intersect' | 'subtract';

/** Options controlling boolean flattening and output shape numbering. */
export interface BooleanOpOptions {
  /** Starting ID assigned to generated shapes (defaults to `maxInputId + 1`). */
  startId?: number;
  /** Number of line segments used to sample each Bezier/arc curve (defaults to 24). */
  samplesPerCurve?: number;
}

type PolyPoint = [number, number];
type PolyRegion = PolyPoint[];

interface PolyBoolPolygon {
  regions: PolyRegion[];
  inverted: boolean;
}

interface PolyBoolApi {
  union(a: PolyBoolPolygon, b: PolyBoolPolygon): PolyBoolPolygon;
  intersect(a: PolyBoolPolygon, b: PolyBoolPolygon): PolyBoolPolygon;
  difference(a: PolyBoolPolygon, b: PolyBoolPolygon): PolyBoolPolygon;
  xor(a: PolyBoolPolygon, b: PolyBoolPolygon): PolyBoolPolygon;
}

const PolyBool = PolyBoolRaw as unknown as PolyBoolApi;

const DEFAULT_SAMPLES_PER_CURVE = 24;
const POINT_EPS = 1e-8;
const AREA_EPS = 1e-9;

const VISUAL_STYLE_CELL_NAMES: readonly string[] = [
  'FillForegnd',
  'FillBkgnd',
  'FillPattern',
  'FillForegndTrans',
  'FillBkgndTrans',
  'LineColor',
  'LineWeight',
  'LinePattern',
  'LineColorTrans',
  'LineCap',
  'Rounding',
  'ShdwForegnd',
  'ShdwBkgnd',
  'ShdwPattern',
  'ShapeShdwOffsetX',
  'ShapeShdwOffsetY',
  'ShapeShdwBlur',
  'ShapeShdwType',
];

function roundVal(n: number): number {
  const normalized = Object.is(n, -0) ? 0 : n;
  return Number(normalized.toFixed(6));
}

function fmt(n: number): string {
  const r = roundVal(n);
  return Number.isInteger(r) ? String(r) : String(r);
}

function pointsClose(a: PolyPoint, b: PolyPoint, eps = POINT_EPS): boolean {
  return Math.hypot(a[0] - b[0], a[1] - b[1]) <= eps;
}

/** Signed shoelace area: positive = CCW, negative = CW (in Y-up space). */
function signedArea(ring: readonly PolyPoint[]): number {
  const n = ring.length;
  if (n < 3) return 0;
  let sum = 0;
  for (let i = 0; i < n; i += 1) {
    const [x1, y1] = ring[i];
    const [x2, y2] = ring[(i + 1) % n];
    sum += x1 * y2 - x2 * y1;
  }
  return sum * 0.5;
}

function ensureOrientation(ring: PolyRegion, ccw: boolean): PolyRegion {
  const area = signedArea(ring);
  if ((ccw && area < 0) || (!ccw && area > 0)) {
    return [...ring].reverse();
  }
  return [...ring];
}

function cleanRing(raw: readonly PolyPoint[]): PolyRegion {
  const cleaned: PolyRegion = [];
  for (const pt of raw) {
    if (!Number.isFinite(pt[0]) || !Number.isFinite(pt[1])) continue;
    if (cleaned.length === 0 || !pointsClose(cleaned[cleaned.length - 1], pt)) {
      cleaned.push([pt[0], pt[1]]);
    }
  }
  while (cleaned.length > 1 && pointsClose(cleaned[0], cleaned[cleaned.length - 1])) {
    cleaned.pop();
  }
  return cleaned;
}

function polygonHasArea(poly: PolyBoolPolygon): boolean {
  for (const region of poly.regions) {
    if (region.length >= 3 && Math.abs(signedArea(region)) > AREA_EPS) {
      return true;
    }
  }
  return false;
}

/** Standard ray-casting point-in-polygon check. */
function pointInRing(pt: PolyPoint, ring: readonly PolyPoint[]): boolean {
  const [px, py] = pt;
  let inside = false;
  for (let i = 0, j = ring.length - 1; i < ring.length; j = i, i += 1) {
    const [xi, yi] = ring[i];
    const [xj, yj] = ring[j];
    const intersects =
      yi > py !== yj > py &&
      px < ((xj - xi) * (py - yi)) / (yj - yi) + xi;
    if (intersects) {
      inside = !inside;
    }
  }
  return inside;
}

function isPointOnRingBoundary(pt: PolyPoint, ring: readonly PolyPoint[], eps = 1e-6): boolean {
  const [px, py] = pt;
  for (let i = 0; i < ring.length; i += 1) {
    const [x1, y1] = ring[i];
    const [x2, y2] = ring[(i + 1) % ring.length];
    const dx = x2 - x1;
    const dy = y2 - y1;
    const lenSq = dx * dx + dy * dy;
    if (lenSq < eps * eps) {
      if (Math.hypot(px - x1, py - y1) <= eps) return true;
      continue;
    }
    const t = Math.max(0, Math.min(1, ((px - x1) * dx + (py - y1) * dy) / lenSq));
    if (Math.hypot(px - (x1 + t * dx), py - (y1 + t * dy)) <= eps) {
      return true;
    }
  }
  return false;
}

function pickTestPointInside(inner: readonly PolyPoint[], outer: readonly PolyPoint[]): PolyPoint {
  // Prefer a vertex of `inner` that does not lie on `outer`'s boundary.
  for (const v of inner) {
    if (!isPointOnRingBoundary(v, outer)) {
      return v;
    }
  }
  // Fallback to edge midpoints of `inner`.
  for (let i = 0; i < inner.length; i += 1) {
    const a = inner[i];
    const b = inner[(i + 1) % inner.length];
    const mid: PolyPoint = [(a[0] + b[0]) * 0.5, (a[1] + b[1]) * 0.5];
    if (!isPointOnRingBoundary(mid, outer)) {
      return mid;
    }
  }
  // Final fallback: arithmetic centroid.
  let cx = 0;
  let cy = 0;
  for (const v of inner) {
    cx += v[0];
    cy += v[1];
  }
  return [cx / inner.length, cy / inner.length];
}

function ringContainsRing(outer: readonly PolyPoint[], inner: readonly PolyPoint[]): boolean {
  if (Math.abs(signedArea(outer)) <= Math.abs(signedArea(inner)) + AREA_EPS) {
    return false;
  }
  const probe = pickTestPointInside(inner, outer);
  return pointInRing(probe, outer);
}

// ============================================================================
// SVG Path Flattener (M, L, H, V, C, Q, A, Z + lowercase relative forms)
// ============================================================================

const PATH_TOKEN_RE = /([MmLlHhVvCcQqSsTtAaZz])|([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)/g;

function sampleCubicBezier(
  p0: PolyPoint,
  p1: PolyPoint,
  p2: PolyPoint,
  p3: PolyPoint,
  samples: number,
  out: PolyRegion,
): void {
  const n = Math.max(2, samples);
  for (let i = 1; i <= n; i += 1) {
    const t = i / n;
    const mt = 1 - t;
    const mt2 = mt * mt;
    const t2 = t * t;
    const x = mt2 * mt * p0[0] + 3 * mt2 * t * p1[0] + 3 * mt * t2 * p2[0] + t2 * t * p3[0];
    const y = mt2 * mt * p0[1] + 3 * mt2 * t * p1[1] + 3 * mt * t2 * p2[1] + t2 * t * p3[1];
    out.push([x, y]);
  }
}

function sampleQuadBezier(
  p0: PolyPoint,
  p1: PolyPoint,
  p2: PolyPoint,
  samples: number,
  out: PolyRegion,
): void {
  const n = Math.max(2, samples);
  for (let i = 1; i <= n; i += 1) {
    const t = i / n;
    const mt = 1 - t;
    const x = mt * mt * p0[0] + 2 * mt * t * p1[0] + t * t * p2[0];
    const y = mt * mt * p0[1] + 2 * mt * t * p1[1] + t * t * p2[1];
    out.push([x, y]);
  }
}

/**
 * Sample an SVG elliptical arc command using W3C SVG 1.1 Appendix F.6.5
 * endpoint-to-center parameterization.
 */
function sampleSvgArc(
  start: PolyPoint,
  rxRaw: number,
  ryRaw: number,
  xAxisRotationDeg: number,
  largeArcFlag: number,
  sweepFlag: number,
  end: PolyPoint,
  samples: number,
  out: PolyRegion,
): void {
  if (pointsClose(start, end)) return;

  let rx = Math.abs(rxRaw);
  let ry = Math.abs(ryRaw);
  if (rx < POINT_EPS || ry < POINT_EPS) {
    out.push([end[0], end[1]]);
    return;
  }

  const phi = (xAxisRotationDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinSin = Math.sin(phi);

  const dx = (start[0] - end[0]) * 0.5;
  const dy = (start[1] - end[1]) * 0.5;
  const x1p = cosPhi * dx + sinSin * dy;
  const y1p = -sinSin * dx + cosPhi * dy;

  // Scale radii up if endpoints are farther apart than ellipse diameter.
  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
  if (lambda > 1) {
    const sqrtLambda = Math.sqrt(lambda);
    rx *= sqrtLambda;
    ry *= sqrtLambda;
  }

  const rxSq = rx * rx;
  const rySq = ry * ry;
  const x1pSq = x1p * x1p;
  const y1pSq = y1p * y1p;

  const num = Math.max(0, rxSq * rySq - rxSq * y1pSq - rySq * x1pSq);
  const den = rxSq * y1pSq + rySq * x1pSq;
  const coefSign = largeArcFlag === sweepFlag ? -1 : 1;
  const coef = den > 1e-18 ? coefSign * Math.sqrt(num / den) : 0;

  const cxp = (coef * rx * y1p) / ry;
  const cyp = (coef * -ry * x1p) / rx;

  const cx = cosPhi * cxp - sinSin * cyp + (start[0] + end[0]) * 0.5;
  const cy = sinSin * cxp + cosPhi * cyp + (start[1] + end[1]) * 0.5;

  const vecAngle = (ux: number, uy: number, vx: number, vy: number): number => {
    const dot = ux * vx + uy * vy;
    const cross = ux * vy - uy * vx;
    return Math.atan2(cross, dot);
  };

  const ux = (x1p - cxp) / rx;
  const uy = (y1p - cyp) / ry;
  const vx = (-x1p - cxp) / rx;
  const vy = (-y1p - cyp) / ry;

  const theta1 = vecAngle(1, 0, ux, uy);
  let deltaTheta = vecAngle(ux, uy, vx, vy);

  if (!sweepFlag && deltaTheta > 0) {
    deltaTheta -= Math.PI * 2;
  } else if (sweepFlag && deltaTheta < 0) {
    deltaTheta += Math.PI * 2;
  }

  const n = Math.max(4, Math.ceil((Math.abs(deltaTheta) / (Math.PI * 2)) * samples * 2));
  for (let i = 1; i <= n; i += 1) {
    if (i === n) {
      out.push([end[0], end[1]]);
      break;
    }
    const theta = theta1 + (deltaTheta * i) / n;
    const cosT = Math.cos(theta);
    const sinT = Math.sin(theta);
    const x = cosPhi * rx * cosT - sinSin * ry * sinT + cx;
    const y = sinSin * rx * cosT + cosPhi * ry * sinT + cy;
    out.push([x, y]);
  }
}

function flattenSvgPathToRings(d: string, samplesPerCurve: number): PolyRegion[] {
  const tokens: string[] = [];
  let match: RegExpExecArray | null;
  PATH_TOKEN_RE.lastIndex = 0;
  while ((match = PATH_TOKEN_RE.exec(d)) !== null) {
    tokens.push(match[0]);
  }

  const rings: PolyRegion[] = [];
  let currentRing: PolyRegion | null = null;
  let currentPt: PolyPoint = [0, 0];
  let startPt: PolyPoint = [0, 0];
  let lastCmd = '';
  let lastCtrl: PolyPoint | null = null;
  let idx = 0;

  const isCommand = (tok: string): boolean => /^[A-Za-z]$/.test(tok);
  const nextNum = (): number => {
    const val = Number(tokens[idx]);
    idx += 1;
    return val;
  };

  const flushRing = (): void => {
    if (currentRing) {
      const cleaned = cleanRing(currentRing);
      if (cleaned.length >= 3 && Math.abs(signedArea(cleaned)) > AREA_EPS) {
        rings.push(cleaned);
      }
      currentRing = null;
    }
  };

  let cmd = '';
  while (idx < tokens.length) {
    if (isCommand(tokens[idx])) {
      cmd = tokens[idx];
      idx += 1;
    } else if (!cmd) {
      break;
    }

    switch (cmd) {
      case 'M':
      case 'm': {
        flushRing();
        const x = nextNum();
        const y = nextNum();
        const pt: PolyPoint = cmd === 'm' ? [currentPt[0] + x, currentPt[1] + y] : [x, y];
        currentRing = [pt];
        currentPt = pt;
        startPt = pt;
        lastCtrl = null;
        lastCmd = cmd;
        // Subsequent coordinate pairs after M/m are implicit L/l.
        cmd = cmd === 'm' ? 'l' : 'L';
        break;
      }

      case 'L':
      case 'l': {
        const x = nextNum();
        const y = nextNum();
        const pt: PolyPoint = cmd === 'l' ? [currentPt[0] + x, currentPt[1] + y] : [x, y];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        currentRing.push(pt);
        currentPt = pt;
        lastCtrl = null;
        lastCmd = cmd;
        break;
      }

      case 'H':
      case 'h': {
        const x = nextNum();
        const pt: PolyPoint = cmd === 'h' ? [currentPt[0] + x, currentPt[1]] : [x, currentPt[1]];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        currentRing.push(pt);
        currentPt = pt;
        lastCtrl = null;
        lastCmd = cmd;
        break;
      }

      case 'V':
      case 'v': {
        const y = nextNum();
        const pt: PolyPoint = cmd === 'v' ? [currentPt[0], currentPt[1] + y] : [currentPt[0], y];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        currentRing.push(pt);
        currentPt = pt;
        lastCtrl = null;
        lastCmd = cmd;
        break;
      }

      case 'C':
      case 'c': {
        const rel = cmd === 'c';
        const ox = rel ? currentPt[0] : 0;
        const oy = rel ? currentPt[1] : 0;
        const p1: PolyPoint = [ox + nextNum(), oy + nextNum()];
        const p2: PolyPoint = [ox + nextNum(), oy + nextNum()];
        const p3: PolyPoint = [ox + nextNum(), oy + nextNum()];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        sampleCubicBezier(currentPt, p1, p2, p3, samplesPerCurve, currentRing);
        currentPt = p3;
        lastCtrl = p2;
        lastCmd = cmd;
        break;
      }

      case 'S':
      case 's': {
        const rel = cmd === 's';
        const ox = rel ? currentPt[0] : 0;
        const oy = rel ? currentPt[1] : 0;
        const prevIsCubic = lastCmd === 'C' || lastCmd === 'c' || lastCmd === 'S' || lastCmd === 's';
        const p1: PolyPoint =
          prevIsCubic && lastCtrl
            ? [2 * currentPt[0] - lastCtrl[0], 2 * currentPt[1] - lastCtrl[1]]
            : currentPt;
        const p2: PolyPoint = [ox + nextNum(), oy + nextNum()];
        const p3: PolyPoint = [ox + nextNum(), oy + nextNum()];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        sampleCubicBezier(currentPt, p1, p2, p3, samplesPerCurve, currentRing);
        currentPt = p3;
        lastCtrl = p2;
        lastCmd = cmd;
        break;
      }

      case 'Q':
      case 'q': {
        const rel = cmd === 'q';
        const ox = rel ? currentPt[0] : 0;
        const oy = rel ? currentPt[1] : 0;
        const p1: PolyPoint = [ox + nextNum(), oy + nextNum()];
        const p2: PolyPoint = [ox + nextNum(), oy + nextNum()];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        sampleQuadBezier(currentPt, p1, p2, samplesPerCurve, currentRing);
        currentPt = p2;
        lastCtrl = p1;
        lastCmd = cmd;
        break;
      }

      case 'T':
      case 't': {
        const rel = cmd === 't';
        const ox = rel ? currentPt[0] : 0;
        const oy = rel ? currentPt[1] : 0;
        const prevIsQuad = lastCmd === 'Q' || lastCmd === 'q' || lastCmd === 'T' || lastCmd === 't';
        const p1: PolyPoint =
          prevIsQuad && lastCtrl
            ? [2 * currentPt[0] - lastCtrl[0], 2 * currentPt[1] - lastCtrl[1]]
            : currentPt;
        const p2: PolyPoint = [ox + nextNum(), oy + nextNum()];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        sampleQuadBezier(currentPt, p1, p2, samplesPerCurve, currentRing);
        currentPt = p2;
        lastCtrl = p1;
        lastCmd = cmd;
        break;
      }

      case 'A':
      case 'a': {
        const rel = cmd === 'a';
        const rx = nextNum();
        const ry = nextNum();
        const xAxisRot = nextNum();
        const largeArc = nextNum();
        const sweep = nextNum();
        const ex = nextNum();
        const ey = nextNum();
        const end: PolyPoint = rel ? [currentPt[0] + ex, currentPt[1] + ey] : [ex, ey];
        if (!currentRing) {
          currentRing = [currentPt];
          startPt = currentPt;
        }
        sampleSvgArc(currentPt, rx, ry, xAxisRot, largeArc, sweep, end, samplesPerCurve, currentRing);
        currentPt = end;
        lastCtrl = null;
        lastCmd = cmd;
        break;
      }

      case 'Z':
      case 'z': {
        flushRing();
        currentPt = startPt;
        lastCtrl = null;
        lastCmd = cmd;
        cmd = '';
        break;
      }

      default:
        // Unknown token: skip to avoid infinite loop.
        idx += 1;
        break;
    }
  }

  flushRing();
  return rings;
}

function shapeToPolygon(shape: VShape, samplesPerCurve: number): PolyBoolPolygon {
  const matrix = getShapeLocalToPageMatrix([shape]);
  const mapPoint = (pt: Point2D): Point2D => applyMatrix(matrix, pt);
  const paths = buildShapePaths(shape, {
    mapPoint,
    curveSamples: samplesPerCurve,
    precision: 6,
  });

  const regions: PolyRegion[] = [];
  for (const path of paths) {
    if (path.noFill || path.noShow || !path.d) continue;
    const rings = flattenSvgPathToRings(path.d, samplesPerCurve);
    for (const ring of rings) {
      regions.push(ring);
    }
  }

  if (regions.length === 0) {
    return { regions: [], inverted: false };
  }

  // Normalize single-shape rings via even-odd depth (outer CCW, holes CW)
  // before feeding them into PolyBool.
  const depths = computeNestingDepths(regions);
  const normalized: PolyRegion[] = regions.map((ring, i) =>
    ensureOrientation(ring, depths[i] % 2 === 0),
  );

  return { regions: normalized, inverted: false };
}

interface RegionComponent {
  outer: PolyRegion;
  holes: PolyRegion[];
  depth: number;
}

function computeNestingDepths(regions: readonly PolyRegion[]): number[] {
  const depths = new Array<number>(regions.length).fill(0);
  for (let i = 0; i < regions.length; i += 1) {
    for (let j = 0; j < regions.length; j += 1) {
      if (i === j) continue;
      if (ringContainsRing(regions[j], regions[i])) {
        depths[i] += 1;
      }
    }
  }
  return depths;
}

/**
 * Group PolyBool regions into connected components where each component is
 * an outer ring (CCW) paired with its direct hole rings (CW).
 */
function decomposePolygonComponents(poly: PolyBoolPolygon): RegionComponent[] {
  const validRegions = poly.regions
    .map(cleanRing)
    .filter((ring) => ring.length >= 3 && Math.abs(signedArea(ring)) > AREA_EPS);

  if (validRegions.length === 0) return [];

  const depths = computeNestingDepths(validRegions);
  const components: RegionComponent[] = [];
  const componentByRegionIndex = new Map<number, RegionComponent>();

  // Create components for all even-depth outer shells first.
  for (let i = 0; i < validRegions.length; i += 1) {
    if (depths[i] % 2 === 0) {
      const comp: RegionComponent = {
        outer: ensureOrientation(validRegions[i], true),
        holes: [],
        depth: depths[i],
      };
      components.push(comp);
      componentByRegionIndex.set(i, comp);
    }
  }

  // Attach each odd-depth hole to its smallest enclosing parent shell (`depth - 1`).
  for (let i = 0; i < validRegions.length; i += 1) {
    if (depths[i] % 2 === 1) {
      let bestParentIdx = -1;
      let bestParentArea = Number.POSITIVE_INFINITY;

      for (let j = 0; j < validRegions.length; j += 1) {
        if (depths[j] !== depths[i] - 1) continue;
        if (!ringContainsRing(validRegions[j], validRegions[i])) continue;
        const area = Math.abs(signedArea(validRegions[j]));
        if (area < bestParentArea) {
          bestParentArea = area;
          bestParentIdx = j;
        }
      }

      if (bestParentIdx !== -1) {
        const parentComp = componentByRegionIndex.get(bestParentIdx);
        if (parentComp) {
          parentComp.holes.push(ensureOrientation(validRegions[i], false));
        }
      }
    }
  }

  // Sort outer shells first (shallower nesting depth first) for predictable painting order.
  components.sort((a, b) => a.depth - b.depth);
  return components;
}

function buildGeometrySectionFromComponent(
  comp: RegionComponent,
  index: number,
  minX: number,
  minY: number,
  width: number,
  height: number,
): VSection {
  const rows: VRow[] = [];
  let rowIndex = 1;

  const appendSubpath = (ring: readonly PolyPoint[]): void => {
    for (let i = 0; i < ring.length; i += 1) {
      const lx = ring[i][0] - minX;
      const ly = ring[i][1] - minY;
      const fx = width > POINT_EPS ? lx / width : 0;
      const fy = height > POINT_EPS ? ly / height : 0;
      rows.push({
        index: rowIndex,
        type: i === 0 ? 'MoveTo' : 'LineTo',
        cells: {
          X: createCell('X', roundVal(lx), { unit: 'IN', formula: `Width*${fmt(fx)}` }),
          Y: createCell('Y', roundVal(ly), { unit: 'IN', formula: `Height*${fmt(fy)}` }),
        },
      });
      rowIndex += 1;
    }
    // Close the subpath explicitly back to its starting vertex.
    const lx0 = ring[0][0] - minX;
    const ly0 = ring[0][1] - minY;
    const fx0 = width > POINT_EPS ? lx0 / width : 0;
    const fy0 = height > POINT_EPS ? ly0 / height : 0;
    rows.push({
      index: rowIndex,
      type: 'LineTo',
      cells: {
        X: createCell('X', roundVal(lx0), { unit: 'IN', formula: `Width*${fmt(fx0)}` }),
        Y: createCell('Y', roundVal(ly0), { unit: 'IN', formula: `Height*${fmt(fy0)}` }),
      },
    });
    rowIndex += 1;
  };

  appendSubpath(comp.outer);
  for (const hole of comp.holes) {
    appendSubpath(hole);
  }

  return {
    name: 'Geometry',
    index,
    cells: {
      NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
    },
    rows,
  };
}

function componentsToShape(
  components: readonly RegionComponent[],
  id: number,
  namePrefix: string,
  primaryShape: VShape,
): VShape | null {
  if (components.length === 0) return null;

  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;

  for (const comp of components) {
    for (const [x, y] of comp.outer) {
      if (x < minX) minX = x;
      if (x > maxX) maxX = x;
      if (y < minY) minY = y;
      if (y > maxY) maxY = y;
    }
    for (const hole of comp.holes) {
      for (const [x, y] of hole) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }

  const width = maxX - minX;
  const height = maxY - minY;
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= POINT_EPS || height <= POINT_EPS) {
    return null;
  }

  const pinX = minX + width * 0.5;
  const pinY = minY + height * 0.5;

  const sections: Record<string, VSection> = {};
  components.forEach((comp, idx) => {
    sections[`Geometry:${idx}`] = buildGeometrySectionFromComponent(
      comp,
      idx,
      minX,
      minY,
      width,
      height,
    );
  });

  const inheritedCells: Record<string, VCell> = {};
  for (const cellName of VISUAL_STYLE_CELL_NAMES) {
    const src = primaryShape.sheet.cells[cellName];
    if (src) {
      inheritedCells[cellName] = cloneCell(src);
    }
  }

  return createShape({
    id,
    name: `${namePrefix}.${id}`,
    nameU: `${namePrefix}.${id}`,
    type: 'Shape',
    pinX: roundVal(pinX),
    pinY: roundVal(pinY),
    width: roundVal(width),
    height: roundVal(height),
    angle: 0,
    geometry: 'none',
    lineStyle: primaryShape.lineStyle,
    fillStyle: primaryShape.fillStyle,
    textStyle: primaryShape.textStyle,
    cells: inheritedCells,
    sections,
  });
}

function fragmentPolygons(polys: readonly PolyBoolPolygon[]): PolyBoolPolygon[] {
  let pieces: PolyBoolPolygon[] = [];

  for (const poly of polys) {
    if (!polygonHasArea(poly)) continue;
    let remainder: PolyBoolPolygon = poly;
    const nextPieces: PolyBoolPolygon[] = [];

    for (const existing of pieces) {
      if (!polygonHasArea(remainder)) {
        nextPieces.push(existing);
        continue;
      }

      const inter = PolyBool.intersect(existing, remainder);
      if (polygonHasArea(inter)) {
        nextPieces.push(inter);

        const onlyExisting = PolyBool.difference(existing, remainder);
        if (polygonHasArea(onlyExisting)) {
          nextPieces.push(onlyExisting);
        }

        remainder = PolyBool.difference(remainder, existing);
      } else {
        nextPieces.push(existing);
      }
    }

    if (polygonHasArea(remainder)) {
      nextPieces.push(remainder);
    }

    pieces = nextPieces;
  }

  return pieces;
}

/**
 * Apply a Visio Developer boolean shape operation (`union`, `combine`, `fragment`,
 * `intersect`, or `subtract`) to two or more `VShape`s.
 *
 * Returns newly created `VShape`s in Visio page inches inheriting fill and line styles
 * from the primary (first) shape.
 */
export function applyBooleanOperation(
  shapes: readonly VShape[],
  op: BooleanOp,
  options?: BooleanOpOptions,
): VShape[] {
  if (shapes.length < 2) {
    throw new Error(
      `Boolean operation "${op}" requires at least 2 shapes, got ${shapes.length}.`,
    );
  }

  const samplesPerCurve = Math.max(4, options?.samplesPerCurve ?? DEFAULT_SAMPLES_PER_CURVE);
  const maxInputId = shapes.reduce((max, s) => (s.id > max ? s.id : max), 0);
  let nextId = options?.startId ?? maxInputId + 1;
  const primary = shapes[0];

  const polys = shapes.map((shape) => shapeToPolygon(shape, samplesPerCurve));

  if (op === 'fragment') {
    const pieces = fragmentPolygons(polys);
    const out: VShape[] = [];
    for (const piece of pieces) {
      const components = decomposePolygonComponents(piece);
      for (const comp of components) {
        const created = componentsToShape([comp], nextId, 'Fragment', primary);
        if (created) {
          out.push(created);
          nextId += 1;
        }
      }
    }
    return out;
  }

  let result: PolyBoolPolygon = polys[0];
  switch (op) {
    case 'union': {
      for (let i = 1; i < polys.length; i += 1) {
        result = PolyBool.union(result, polys[i]);
      }
      break;
    }

    case 'combine': {
      for (let i = 1; i < polys.length; i += 1) {
        result = PolyBool.xor(result, polys[i]);
      }
      break;
    }

    case 'intersect': {
      for (let i = 1; i < polys.length; i += 1) {
        if (!polygonHasArea(result)) {
          return [];
        }
        result = PolyBool.intersect(result, polys[i]);
      }
      break;
    }

    case 'subtract': {
      for (let i = 1; i < polys.length; i += 1) {
        if (!polygonHasArea(result)) {
          return [];
        }
        result = PolyBool.difference(result, polys[i]);
      }
      break;
    }

    default: {
      const exhaustive: never = op;
      throw new Error(`Unsupported boolean operation: ${String(exhaustive)}`);
    }
  }

  if (!polygonHasArea(result)) {
    return [];
  }

  const label = op.charAt(0).toUpperCase() + op.slice(1);
  const components = decomposePolygonComponents(result);
  const created = componentsToShape(components, nextId, label, primary);
  return created ? [created] : [];
}
