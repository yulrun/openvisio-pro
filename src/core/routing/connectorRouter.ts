import type { Point2D, Rect2D } from '@/core/geometry/transforms';

export type RouteStyle = 'orthogonal' | 'straight' | 'curved';

export interface RouteOptions {
  style?: RouteStyle;
  obstacles?: readonly Rect2D[];
  padding?: number;
  gridStep?: number;
  beginDir?: Point2D;
  endDir?: Point2D;
  cornerRadius?: number;
  maxIterations?: number;
}

export interface LineJump {
  segmentIndex: number;
  point: Point2D;
  orientation: 'horizontal' | 'vertical' | 'diagonal';
  radius: number;
}

export interface RoutedPathSvgOptions {
  style?: RouteStyle;
  mapPoint?: (pt: Point2D) => Point2D;
  cornerRadius?: number;
  jumps?: readonly LineJump[];
  jumpStyle?: 'arc' | 'gap';
}

interface NormalizedBox {
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
}

const EPS = 1e-6;
const DEDUPE_EPS = 1e-4;
const DEFAULT_PADDING = 0.25;
const DEFAULT_GRID_STEP = 0.25;
const DEFAULT_JUMP_RADIUS = 0.08;
const DEFAULT_MAX_ASTAR_ITERATIONS = 1200;
const JUMP_AABB_PAD = 1e-5;

function copyPoint(pt: Point2D): Point2D {
  return { x: pt.x, y: pt.y };
}

function normalizeBox(rect: Rect2D, pad = 0): NormalizedBox {
  const x2 = rect.x + rect.width;
  const y2 = rect.y + rect.height;
  return {
    minX: Math.min(rect.x, x2) - pad,
    minY: Math.min(rect.y, y2) - pad,
    maxX: Math.max(rect.x, x2) + pad,
    maxY: Math.max(rect.y, y2) + pad,
  };
}

function normalizeVec(v: Point2D): Point2D | null {
  const len = Math.hypot(v.x, v.y);
  if (!Number.isFinite(len) || len < EPS) return null;
  return { x: v.x / len, y: v.y / len };
}

function pointStrictlyInsideBox(pt: Point2D, box: NormalizedBox): boolean {
  return (
    pt.x > box.minX + EPS &&
    pt.x < box.maxX - EPS &&
    pt.y > box.minY + EPS &&
    pt.y < box.maxY - EPS
  );
}

/**
 * Check whether a segment intersects the strict interior of an axis-aligned box.
 * Touching the boundary edge is permitted so padded obstacle perimeters form valid corridors.
 */
function segmentIntersectsBoxInterior(a: Point2D, b: Point2D, box: NormalizedBox): boolean {
  const isHoriz = Math.abs(a.y - b.y) < EPS;
  if (isHoriz) {
    const y = (a.y + b.y) * 0.5;
    if (y <= box.minY + EPS || y >= box.maxY - EPS) return false;
    const minX = Math.min(a.x, b.x);
    const maxX = Math.max(a.x, b.x);
    return maxX > box.minX + EPS && minX < box.maxX - EPS;
  }

  const isVert = Math.abs(a.x - b.x) < EPS;
  if (isVert) {
    const x = (a.x + b.x) * 0.5;
    if (x <= box.minX + EPS || x >= box.maxX - EPS) return false;
    const minY = Math.min(a.y, b.y);
    const maxY = Math.max(a.y, b.y);
    return maxY > box.minY + EPS && minY < box.maxY - EPS;
  }

  // General fallback via Liang-Barsky against shrunk box
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  let t0 = 0;
  let t1 = 1;
  const checks: ReadonlyArray<[number, number]> = [
    [-dx, a.x - (box.minX + EPS)],
    [dx, (box.maxX - EPS) - a.x],
    [-dy, a.y - (box.minY + EPS)],
    [dy, (box.maxY - EPS) - a.y],
  ];
  for (const [p, q] of checks) {
    if (Math.abs(p) < EPS) {
      if (q <= 0) return false;
    } else {
      const r = q / p;
      if (p < 0) {
        if (r > t1) return false;
        if (r > t0) t0 = r;
      } else {
        if (r < t0) return false;
        if (r < t1) t1 = r;
      }
    }
  }
  return t0 < t1;
}

function pathIsClear(pts: readonly Point2D[], boxes: readonly NormalizedBox[]): boolean {
  for (let i = 0; i < pts.length - 1; i += 1) {
    const a = pts[i];
    const b = pts[i + 1];
    if (Math.hypot(b.x - a.x, b.y - a.y) < EPS) continue;
    for (const box of boxes) {
      if (segmentIntersectsBoxInterior(a, b, box)) {
        return false;
      }
    }
  }
  return true;
}

function simplifyOrthogonalPath(pts: readonly Point2D[]): Point2D[] {
  if (pts.length === 0) return [];
  const deduped: Point2D[] = [copyPoint(pts[0])];
  for (let i = 1; i < pts.length; i += 1) {
    const prev = deduped[deduped.length - 1];
    const curr = pts[i];
    if (Math.hypot(curr.x - prev.x, curr.y - prev.y) > EPS) {
      deduped.push(copyPoint(curr));
    }
  }
  if (deduped.length <= 2) return deduped;

  const simplified: Point2D[] = [deduped[0]];
  for (let i = 1; i < deduped.length - 1; i += 1) {
    const prev = simplified[simplified.length - 1];
    const curr = deduped[i];
    const next = deduped[i + 1];
    const sameX = Math.abs(prev.x - curr.x) < EPS && Math.abs(curr.x - next.x) < EPS;
    const sameY = Math.abs(prev.y - curr.y) < EPS && Math.abs(curr.y - next.y) < EPS;
    if (!sameX && !sameY) {
      simplified.push(curr);
    }
  }
  simplified.push(deduped[deduped.length - 1]);
  return simplified;
}

function pathHonorsBeginDir(pts: readonly Point2D[], beginDir: Point2D | null): boolean {
  if (!beginDir || pts.length < 2) return true;
  const vx = pts[1].x - pts[0].x;
  const vy = pts[1].y - pts[0].y;
  const len = Math.hypot(vx, vy);
  if (len < EPS) return true;
  return (vx * beginDir.x + vy * beginDir.y) / len > 0.25;
}

function pathHonorsEndDir(pts: readonly Point2D[], endDir: Point2D | null): boolean {
  if (!endDir || pts.length < 2) return true;
  const last = pts[pts.length - 1];
  const prev = pts[pts.length - 2];
  // endDir points outward from the target shape (toward the incoming connector segment)
  const vx = prev.x - last.x;
  const vy = prev.y - last.y;
  const len = Math.hypot(vx, vy);
  if (len < EPS) return true;
  return (vx * endDir.x + vy * endDir.y) / len > 0.25;
}

function routeCurved(
  begin: Point2D,
  end: Point2D,
  beginDir: Point2D | null,
  endDir: Point2D | null,
): Point2D[] {
  const dx = end.x - begin.x;
  const dy = end.y - begin.y;
  const dist = Math.hypot(dx, dy);

  if (dist < EPS) {
    return [copyPoint(begin), copyPoint(begin), copyPoint(end), copyPoint(end)];
  }

  const tangentLen = Math.max(dist * 0.4, 0.25);
  let cp1: Point2D;
  let cp2: Point2D;

  if (beginDir) {
    cp1 = { x: begin.x + beginDir.x * tangentLen, y: begin.y + beginDir.y * tangentLen };
  } else if (Math.abs(dx) >= Math.abs(dy)) {
    cp1 = { x: begin.x + dx * 0.5, y: begin.y };
  } else {
    cp1 = { x: begin.x, y: begin.y + dy * 0.5 };
  }

  if (endDir) {
    cp2 = { x: end.x + endDir.x * tangentLen, y: end.y + endDir.y * tangentLen };
  } else if (Math.abs(dx) >= Math.abs(dy)) {
    cp2 = { x: end.x - dx * 0.5, y: end.y };
  } else {
    cp2 = { x: end.x, y: end.y - dy * 0.5 };
  }

  return [copyPoint(begin), cp1, cp2, copyPoint(end)];
}

function dedupeSortedCoords(coords: number[]): number[] {
  coords.sort((a, b) => a - b);
  const out: number[] = [];
  for (const c of coords) {
    if (!Number.isFinite(c)) continue;
    if (out.length === 0 || c - out[out.length - 1] > DEDUPE_EPS) {
      out.push(c);
    }
  }
  return out;
}

function findNearestCoordIndex(sorted: readonly number[], target: number): number {
  let bestIdx = 0;
  let bestDiff = Math.abs(sorted[0] - target);
  for (let i = 1; i < sorted.length; i += 1) {
    const diff = Math.abs(sorted[i] - target);
    if (diff < bestDiff) {
      bestDiff = diff;
      bestIdx = i;
    }
  }
  return bestIdx;
}

interface HeapItem {
  key: number;
  f: number;
}

class MinHeap {
  private readonly items: HeapItem[] = [];

  get size(): number {
    return this.items.length;
  }

  push(item: HeapItem): void {
    this.items.push(item);
    this.siftUp(this.items.length - 1);
  }

  pop(): HeapItem | undefined {
    if (this.items.length === 0) return undefined;
    const top = this.items[0];
    const last = this.items.pop()!;
    if (this.items.length > 0) {
      this.items[0] = last;
      this.siftDown(0);
    }
    return top;
  }

  private siftUp(idx: number): void {
    while (idx > 0) {
      const parent = (idx - 1) >> 1;
      if (this.items[idx].f >= this.items[parent].f) break;
      const tmp = this.items[idx];
      this.items[idx] = this.items[parent];
      this.items[parent] = tmp;
      idx = parent;
    }
  }

  private siftDown(idx: number): void {
    const n = this.items.length;
    while (true) {
      let smallest = idx;
      const left = idx * 2 + 1;
      const right = left + 1;
      if (left < n && this.items[left].f < this.items[smallest].f) smallest = left;
      if (right < n && this.items[right].f < this.items[smallest].f) smallest = right;
      if (smallest === idx) break;
      const tmp = this.items[idx];
      this.items[idx] = this.items[smallest];
      this.items[smallest] = tmp;
      idx = smallest;
    }
  }
}

const DIRS: ReadonlyArray<{ dx: number; dy: number }> = [
  { dx: 1, dy: 0 },  // 0: East
  { dx: -1, dy: 0 }, // 1: West
  { dx: 0, dy: 1 },  // 2: North
  { dx: 0, dy: -1 }, // 3: South
];

function dirMatchesHint(dirIdx: number, hint: Point2D | null): boolean {
  if (!hint) return true;
  const d = DIRS[dirIdx];
  return d.dx * hint.x + d.dy * hint.y > 0.25;
}

function runOrthogonalAStar(
  begin: Point2D,
  end: Point2D,
  blockingBoxes: readonly NormalizedBox[],
  padding: number,
  gridStep: number,
  beginDir: Point2D | null,
  endDir: Point2D | null,
  maxIterations: number,
): Point2D[] | null {
  const margin = Math.max(padding, gridStep, 0.25);
  const rawXs: number[] = [begin.x, end.x, (begin.x + end.x) * 0.5];
  const rawYs: number[] = [begin.y, end.y, (begin.y + end.y) * 0.5];

  if (beginDir) {
    if (Math.abs(beginDir.x) > EPS) rawXs.push(begin.x + Math.sign(beginDir.x) * margin);
    if (Math.abs(beginDir.y) > EPS) rawYs.push(begin.y + Math.sign(beginDir.y) * margin);
  }
  if (endDir) {
    if (Math.abs(endDir.x) > EPS) rawXs.push(end.x + Math.sign(endDir.x) * margin);
    if (Math.abs(endDir.y) > EPS) rawYs.push(end.y + Math.sign(endDir.y) * margin);
  }

  let globalMinX = Math.min(begin.x, end.x);
  let globalMaxX = Math.max(begin.x, end.x);
  let globalMinY = Math.min(begin.y, end.y);
  let globalMaxY = Math.max(begin.y, end.y);

  for (const box of blockingBoxes) {
    rawXs.push(box.minX, box.maxX);
    rawYs.push(box.minY, box.maxY);
    if (box.minX < globalMinX) globalMinX = box.minX;
    if (box.maxX > globalMaxX) globalMaxX = box.maxX;
    if (box.minY < globalMinY) globalMinY = box.minY;
    if (box.maxY > globalMaxY) globalMaxY = box.maxY;
  }

  // Outer escape frame ensures routing around any obstacle configuration
  rawXs.push(globalMinX - margin, globalMaxX + margin);
  rawYs.push(globalMinY - margin, globalMaxY + margin);

  const xs = dedupeSortedCoords(rawXs);
  const ys = dedupeSortedCoords(rawYs);
  const nx = xs.length;
  const ny = ys.length;

  const startIx = findNearestCoordIndex(xs, begin.x);
  const startIy = findNearestCoordIndex(ys, begin.y);
  const endIx = findNearestCoordIndex(xs, end.x);
  const endIy = findNearestCoordIndex(ys, end.y);

  const bendPenalty = Math.max(padding * 2, 0.5);
  const bboxSpan = (globalMaxX - globalMinX) + (globalMaxY - globalMinY);
  const hintPenalty = Math.max(bendPenalty * 10, bboxSpan * 2 + 10);

  // State encoding: ((iy * nx + ix) * 5 + dirState), dirState = 0..3 or 4 (start/none)
  const stride = 5;
  const totalStates = nx * ny * stride;
  const encode = (ix: number, iy: number, d: number): number => (iy * nx + ix) * stride + d;

  const gScore = new Float64Array(totalStates);
  gScore.fill(Infinity);
  const cameFrom = new Int32Array(totalStates);
  cameFrom.fill(-1);
  const closed = new Uint8Array(totalStates);

  const heap = new MinHeap();
  const startKey = encode(startIx, startIy, 4);
  gScore[startKey] = 0;
  const startH = Math.abs(xs[startIx] - xs[endIx]) + Math.abs(ys[startIy] - ys[endIy]);
  heap.push({ key: startKey, f: startH });

  let goalKey = -1;
  let iterations = 0;

  while (heap.size > 0 && iterations < maxIterations) {
    iterations += 1;
    const current = heap.pop()!;
    const curKey = current.key;
    if (closed[curKey]) continue;
    closed[curKey] = 1;

    const dirState = curKey % stride;
    const cellIdx = (curKey - dirState) / stride;
    const ix = cellIdx % nx;
    const iy = (cellIdx - ix) / nx;

    if (ix === endIx && iy === endIy) {
      goalKey = curKey;
      break;
    }

    const curPt: Point2D = { x: xs[ix], y: ys[iy] };
    const curG = gScore[curKey];

    for (let d = 0; d < 4; d += 1) {
      const nextIx = ix + DIRS[d].dx;
      const nextIy = iy + DIRS[d].dy;
      if (nextIx < 0 || nextIx >= nx || nextIy < 0 || nextIy >= ny) continue;

      const nextPt: Point2D = { x: xs[nextIx], y: ys[nextIy] };
      let blocked = false;
      for (const box of blockingBoxes) {
        if (segmentIntersectsBoxInterior(curPt, nextPt, box)) {
          blocked = true;
          break;
        }
      }
      if (blocked) continue;

      const segLen = Math.abs(nextPt.x - curPt.x) + Math.abs(nextPt.y - curPt.y);
      let stepCost = segLen;

      if (dirState !== 4 && dirState !== d) {
        stepCost += bendPenalty;
      }
      if (dirState === 4 && beginDir && !dirMatchesHint(d, beginDir)) {
        stepCost += hintPenalty;
      }
      if (nextIx === endIx && nextIy === endIy && endDir) {
        // Incoming segment enters target along DIRS[d]; outward from target is opposite (-DIRS[d])
        const opp = d ^ 1;
        if (!dirMatchesHint(opp, endDir)) {
          stepCost += hintPenalty;
        }
      }

      const nextKey = encode(nextIx, nextIy, d);
      if (closed[nextKey]) continue;

      const tentativeG = curG + stepCost;
      if (tentativeG < gScore[nextKey]) {
        gScore[nextKey] = tentativeG;
        cameFrom[nextKey] = curKey;
        const h = Math.abs(nextPt.x - xs[endIx]) + Math.abs(nextPt.y - ys[endIy]);
        heap.push({ key: nextKey, f: tentativeG + h });
      }
    }
  }

  if (goalKey === -1) return null;

  const path: Point2D[] = [];
  let cursor = goalKey;
  while (cursor !== -1) {
    const dirState = cursor % stride;
    const cellIdx = (cursor - dirState) / stride;
    const ix = cellIdx % nx;
    const iy = (cellIdx - ix) / nx;
    path.push({ x: xs[ix], y: ys[iy] });
    cursor = cameFrom[cursor];
  }
  path.reverse();
  if (path.length > 0) {
    path[0] = copyPoint(begin);
    path[path.length - 1] = copyPoint(end);
  }
  return simplifyOrthogonalPath(path);
}

/**
 * Compute connector route waypoints in Visio page inches (bottom-left Y-up).
 * - `straight`: `[begin, end]`
 * - `curved`: 4 cubic-bezier waypoints `[begin, cp1, cp2, end]`
 * - `orthogonal`: right-angle Manhattan routing with fast L/Z check and sparse A* obstacle avoidance
 */
export function routeConnector(
  begin: Point2D,
  end: Point2D,
  options?: RouteOptions,
): Point2D[] {
  const style: RouteStyle = options?.style ?? 'orthogonal';
  const beginDir = options?.beginDir ? normalizeVec(options.beginDir) : null;
  const endDir = options?.endDir ? normalizeVec(options.endDir) : null;

  if (style === 'straight') {
    return [copyPoint(begin), copyPoint(end)];
  }

  if (style === 'curved') {
    return routeCurved(begin, end, beginDir, endDir);
  }

  if (Math.hypot(end.x - begin.x, end.y - begin.y) < EPS) {
    return [copyPoint(begin), copyPoint(end)];
  }

  const padding = Math.max(0, options?.padding ?? DEFAULT_PADDING);
  const gridStep = Math.max(0.05, options?.gridStep ?? DEFAULT_GRID_STEP);
  const maxIterations =
    typeof options?.maxIterations === 'number' && Number.isFinite(options.maxIterations)
      ? Math.max(1, Math.floor(options.maxIterations))
      : DEFAULT_MAX_ASTAR_ITERATIONS;
  const rawObstacles = options?.obstacles ?? [];

  // Filter padded obstacles: if start/end lies strictly inside a padded obstacle,
  // fall back to the unpadded box (or drop if start/end lies inside the shape itself)
  // so endpoints inside a padding margin remain routable.
  const paddedBoxes: NormalizedBox[] = [];
  for (const obs of rawObstacles) {
    const padded = normalizeBox(obs, padding);
    if (pointStrictlyInsideBox(begin, padded) || pointStrictlyInsideBox(end, padded)) {
      const unpadded = normalizeBox(obs, 0);
      if (!pointStrictlyInsideBox(begin, unpadded) && !pointStrictlyInsideBox(end, unpadded)) {
        paddedBoxes.push(unpadded);
      }
      continue;
    }
    paddedBoxes.push(padded);
  }

  // Fast L / Z candidate check before A*
  const midX = (begin.x + end.x) * 0.5;
  const midY = (begin.y + end.y) * 0.5;
  const candidates: Point2D[][] = [];

  if (Math.abs(begin.x - end.x) < EPS || Math.abs(begin.y - end.y) < EPS) {
    candidates.push([copyPoint(begin), copyPoint(end)]);
  } else {
    // 1-bend L paths
    candidates.push([copyPoint(begin), { x: end.x, y: begin.y }, copyPoint(end)]);
    candidates.push([copyPoint(begin), { x: begin.x, y: end.y }, copyPoint(end)]);
  }
  // 2-bend Z paths
  candidates.push([
    copyPoint(begin),
    { x: midX, y: begin.y },
    { x: midX, y: end.y },
    copyPoint(end),
  ]);
  candidates.push([
    copyPoint(begin),
    { x: begin.x, y: midY },
    { x: end.x, y: midY },
    copyPoint(end),
  ]);

  let fallbackClear: Point2D[] | null = null;
  for (const candidate of candidates) {
    const simplified = simplifyOrthogonalPath(candidate);
    if (!pathIsClear(simplified, paddedBoxes)) continue;

    if (pathHonorsBeginDir(simplified, beginDir) && pathHonorsEndDir(simplified, endDir)) {
      return simplified;
    }
    if (fallbackClear === null) {
      fallbackClear = simplified;
    }
  }

  // If direction hints prevented accepting the fast candidates, let A* route cleanly
  if (fallbackClear !== null && !beginDir && !endDir) {
    return fallbackClear;
  }

  const aStarPath = runOrthogonalAStar(
    begin,
    end,
    paddedBoxes,
    padding,
    gridStep,
    beginDir,
    endDir,
    maxIterations,
  );
  if (aStarPath) {
    return aStarPath;
  }

  if (fallbackClear) {
    return fallbackClear;
  }

  // Last resort when endpoints are enclosed or A* hits its iteration budget
  return simplifyOrthogonalPath([copyPoint(begin), { x: end.x, y: begin.y }, copyPoint(end)]);
}

function computePolylineBounds(pts: readonly Point2D[]): NormalizedBox {
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (let i = 0; i < pts.length; i += 1) {
    const p = pts[i];
    if (p.x < minX) minX = p.x;
    if (p.x > maxX) maxX = p.x;
    if (p.y < minY) minY = p.y;
    if (p.y > maxY) maxY = p.y;
  }
  return {
    minX: minX - JUMP_AABB_PAD,
    minY: minY - JUMP_AABB_PAD,
    maxX: maxX + JUMP_AABB_PAD,
    maxY: maxY + JUMP_AABB_PAD,
  };
}

function boxesOverlap(a: NormalizedBox, b: NormalizedBox): boolean {
  return a.minX <= b.maxX && a.maxX >= b.minX && a.minY <= b.maxY && a.maxY >= b.minY;
}

/**
 * Detect general 2-D segment-segment intersections between `targetPoints`
 * and segments in `otherPaths`, skipping segment endpoints and collinear overlaps.
 */
export function detectLineJumps(
  targetPoints: readonly Point2D[],
  otherPaths: readonly (readonly Point2D[])[],
  radius = DEFAULT_JUMP_RADIUS,
): LineJump[] {
  if (targetPoints.length < 2 || otherPaths.length === 0) {
    return [];
  }

  const safeRadius = Math.max(0.01, radius);
  const endpointTol = Math.max(1e-4, Math.min(safeRadius * 0.25, 0.02));
  const jumps: LineJump[] = [];

  // Precompute expanded AABB for target polyline and filter non-overlapping candidate polylines.
  const targetBox = computePolylineBounds(targetPoints);
  const overlappingOthers: Array<{ path: readonly Point2D[]; box: NormalizedBox }> = [];
  for (let k = 0; k < otherPaths.length; k += 1) {
    const other = otherPaths[k];
    if (other.length < 2) continue;
    const box = computePolylineBounds(other);
    if (boxesOverlap(targetBox, box)) {
      overlappingOthers.push({ path: other, box });
    }
  }
  if (overlappingOthers.length === 0) {
    return [];
  }

  const epsSq = EPS * EPS;

  for (let i = 0; i < targetPoints.length - 1; i += 1) {
    const a = targetPoints[i];
    const b = targetPoints[i + 1];
    const rx = b.x - a.x;
    const ry = b.y - a.y;
    const rLenSq = rx * rx + ry * ry;
    if (rLenSq < epsSq) continue;
    const rLen = Math.sqrt(rLenSq);

    const tTol = endpointTol / rLen;
    if (tTol >= 0.5) continue;

    const segBox: NormalizedBox = {
      minX: (a.x < b.x ? a.x : b.x) - JUMP_AABB_PAD,
      minY: (a.y < b.y ? a.y : b.y) - JUMP_AABB_PAD,
      maxX: (a.x > b.x ? a.x : b.x) + JUMP_AABB_PAD,
      maxY: (a.y > b.y ? a.y : b.y) + JUMP_AABB_PAD,
    };

    const aHoriz = Math.abs(ry) < EPS;
    const aVert = Math.abs(rx) < EPS;
    const orientation: LineJump['orientation'] = aHoriz
      ? 'horizontal'
      : aVert
        ? 'vertical'
        : 'diagonal';

    const segJumps: LineJump[] = [];

    for (let k = 0; k < overlappingOthers.length; k += 1) {
      const candidate = overlappingOthers[k];
      if (!boxesOverlap(segBox, candidate.box)) continue;
      const other = candidate.path;

      for (let j = 0; j < other.length - 1; j += 1) {
        const c = other[j];
        const d = other[j + 1];

        const oMinX = (c.x < d.x ? c.x : d.x) - JUMP_AABB_PAD;
        const oMaxX = (c.x > d.x ? c.x : d.x) + JUMP_AABB_PAD;
        if (oMaxX < segBox.minX || oMinX > segBox.maxX) continue;
        const oMinY = (c.y < d.y ? c.y : d.y) - JUMP_AABB_PAD;
        const oMaxY = (c.y > d.y ? c.y : d.y) + JUMP_AABB_PAD;
        if (oMaxY < segBox.minY || oMinY > segBox.maxY) continue;

        const sx = d.x - c.x;
        const sy = d.y - c.y;
        const sLenSq = sx * sx + sy * sy;
        if (sLenSq < epsSq) continue;
        const sLen = Math.sqrt(sLenSq);

        const uTol = endpointTol / sLen;
        if (uTol >= 0.5) continue;

        // 2-D cross product (b - a) × (d - c); skip parallel / collinear segments
        const denom = rx * sy - ry * sx;
        if (Math.abs(denom) <= 1e-9) continue;

        const acx = c.x - a.x;
        const acy = c.y - a.y;
        const t = (acx * sy - acy * sx) / denom;
        const u = (acx * ry - acy * rx) / denom;

        if (t <= tTol || t >= 1 - tTol || u <= uTol || u >= 1 - uTol) {
          continue;
        }

        const oHoriz = Math.abs(sy) < EPS;
        const oVert = Math.abs(sx) < EPS;
        const ix = aHoriz && oVert ? (c.x + d.x) * 0.5 : aVert ? (a.x + b.x) * 0.5 : a.x + t * rx;
        const iy = aVert && oHoriz ? (c.y + d.y) * 0.5 : aHoriz ? (a.y + b.y) * 0.5 : a.y + t * ry;

        const dup = segJumps.some(
          (jp) => Math.hypot(jp.point.x - ix, jp.point.y - iy) < DEDUPE_EPS,
        );
        if (!dup) {
          segJumps.push({
            segmentIndex: i,
            point: { x: ix, y: iy },
            orientation,
            radius: safeRadius,
          });
        }
      }
    }

    // Order jumps along the direction of travel on segment i
    if (segJumps.length > 1) {
      segJumps.sort((j1, j2) => {
        const t1 = (j1.point.x - a.x) * rx + (j1.point.y - a.y) * ry;
        const t2 = (j2.point.x - a.x) * rx + (j2.point.y - a.y) * ry;
        return t1 - t2;
      });
    }

    for (let m = 0; m < segJumps.length; m += 1) {
      jumps.push(segJumps[m]);
    }
  }

  return jumps;
}

function fmt(n: number): string {
  if (!Number.isFinite(n) || Math.abs(n) < 1e-8) return '0';
  const rounded = Number(n.toFixed(4));
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

/**
 * Convert routed connector waypoints (in Visio inches) into an SVG path string,
 * optionally applying `mapPoint` (e.g. Visio-to-screen transform), rounded corners,
 * and line jump arcs or gaps.
 */
export function buildRoutedConnectorSvgPath(
  points: readonly Point2D[],
  options?: RoutedPathSvgOptions,
): string {
  if (points.length === 0) return '';
  const mapPoint = options?.mapPoint ?? copyPoint;
  const style: RouteStyle = options?.style ?? 'orthogonal';
  const cornerRadius = Math.max(0, options?.cornerRadius ?? 0);
  const jumpStyle = options?.jumpStyle ?? 'arc';
  const jumps = options?.jumps ?? [];

  const move = (pt: Point2D): string => {
    const m = mapPoint(pt);
    return `M ${fmt(m.x)} ${fmt(m.y)}`;
  };
  const line = (pt: Point2D): string => {
    const m = mapPoint(pt);
    return `L ${fmt(m.x)} ${fmt(m.y)}`;
  };

  if (points.length === 1) {
    return move(points[0]);
  }

  if (style === 'curved' && points.length >= 4) {
    const cmds: string[] = [move(points[0])];
    let i = 1;
    while (i + 2 < points.length) {
      const c1 = mapPoint(points[i]);
      const c2 = mapPoint(points[i + 1]);
      const p = mapPoint(points[i + 2]);
      cmds.push(`C ${fmt(c1.x)} ${fmt(c1.y)} ${fmt(c2.x)} ${fmt(c2.y)} ${fmt(p.x)} ${fmt(p.y)}`);
      i += 3;
    }
    while (i < points.length) {
      cmds.push(line(points[i]));
      i += 1;
    }
    return cmds.join(' ');
  }

  // Group jumps by segmentIndex
  const jumpsBySegment = new Map<number, LineJump[]>();
  for (const jump of jumps) {
    if (jump.segmentIndex < 0 || jump.segmentIndex >= points.length - 1) continue;
    let list = jumpsBySegment.get(jump.segmentIndex);
    if (!list) {
      list = [];
      jumpsBySegment.set(jump.segmentIndex, list);
    }
    list.push(jump);
  }

  // Precompute rounded corner trims at interior vertices
  const cornerStartTrim = new Float64Array(points.length);
  const cornerEndTrim = new Float64Array(points.length);
  if (
    cornerRadius > EPS &&
    (style === 'orthogonal' || (style === 'straight' && points.length >= 3)) &&
    points.length >= 3
  ) {
    for (let i = 1; i < points.length - 1; i += 1) {
      const prev = points[i - 1];
      const curr = points[i];
      const next = points[i + 1];
      const lenIn = Math.hypot(curr.x - prev.x, curr.y - prev.y);
      const lenOut = Math.hypot(next.x - curr.x, next.y - curr.y);
      if (lenIn < EPS || lenOut < EPS) continue;

      const uInX = (prev.x - curr.x) / lenIn;
      const uInY = (prev.y - curr.y) / lenIn;
      const uOutX = (next.x - curr.x) / lenOut;
      const uOutY = (next.y - curr.y) / lenOut;
      const cross = Math.abs(uInX * uOutY - uInY * uOutX);
      if (cross < EPS) continue; // Collinear

      const r = Math.min(cornerRadius, lenIn * 0.5, lenOut * 0.5);
      cornerStartTrim[i] = r;
      cornerEndTrim[i] = r;
    }
  }

  const cmds: string[] = [move(points[0])];

  for (let i = 0; i < points.length - 1; i += 1) {
    const a = points[i];
    const b = points[i + 1];
    const dx = b.x - a.x;
    const dy = b.y - a.y;
    const segLen = Math.hypot(dx, dy);
    if (segLen < EPS) continue;

    const ux = dx / segLen;
    const uy = dy / segLen;

    const tStart = cornerEndTrim[i];
    const tEnd = segLen - cornerStartTrim[i + 1];
    const segEndPt: Point2D = { x: a.x + ux * tEnd, y: a.y + uy * tEnd };

    const segJumps = jumpsBySegment.get(i);
    if (segJumps && segJumps.length > 0) {
      // Sort along segment direction
      const ordered = [...segJumps].sort((j1, j2) => {
        const d1 = (j1.point.x - a.x) * ux + (j1.point.y - a.y) * uy;
        const d2 = (j2.point.x - a.x) * ux + (j2.point.y - a.y) * uy;
        return d1 - d2;
      });

      // Unit outward perpendicular normal in Visio Y-up:
      // - horizontal: (0, 1) upward bump
      // - vertical: (1, 0) rightward bump
      // - diagonal: (-uy, ux) normalized, oriented with ny > 0 (or nx > 0 if vertical-ish)
      let nx: number;
      let ny: number;
      if (Math.abs(uy) < 0.05) {
        nx = 0;
        ny = 1;
      } else if (Math.abs(ux) < 0.05) {
        nx = 1;
        ny = 0;
      } else {
        const pLen = Math.hypot(-uy, ux);
        nx = -uy / pLen;
        ny = ux / pLen;
        if (ny < -EPS || (Math.abs(ny) <= EPS && nx < 0)) {
          nx = -nx;
          ny = -ny;
        }
      }

      let cursorT = tStart;
      for (const jump of ordered) {
        const centerT = (jump.point.x - a.x) * ux + (jump.point.y - a.y) * uy;
        const r = Math.max(0.001, jump.radius);
        const jStartT = Math.max(cursorT, centerT - r);
        const jEndT = Math.min(tEnd, centerT + r);
        if (jEndT <= jStartT + EPS) continue;

        const jStartPt: Point2D = { x: a.x + ux * jStartT, y: a.y + uy * jStartT };
        const jEndPt: Point2D = { x: a.x + ux * jEndT, y: a.y + uy * jEndT };
        const actualR = (jEndT - jStartT) * 0.5;

        if (jStartT > cursorT + EPS) {
          cmds.push(line(jStartPt));
        }

        if (jumpStyle === 'gap') {
          cmds.push(move(jEndPt));
        } else {
          const jMidPt: Point2D = {
            x: a.x + ux * ((jStartT + jEndT) * 0.5),
            y: a.y + uy * ((jStartT + jEndT) * 0.5),
          };
          const apexPt: Point2D = { x: jMidPt.x + nx * actualR, y: jMidPt.y + ny * actualR };
          const mStart = mapPoint(jStartPt);
          const mEnd = mapPoint(jEndPt);
          const mMid = mapPoint(jMidPt);
          const mApex = mapPoint(apexPt);
          const mPlusX = mapPoint({ x: jMidPt.x + actualR, y: jMidPt.y });
          const mPlusY = mapPoint({ x: jMidPt.x, y: jMidPt.y + actualR });
          const rx = Math.hypot(mPlusX.x - mMid.x, mPlusX.y - mMid.y);
          const ry = Math.hypot(mPlusY.x - mMid.x, mPlusY.y - mMid.y);
          const cross =
            (mEnd.x - mStart.x) * (mApex.y - mStart.y) -
            (mEnd.y - mStart.y) * (mApex.x - mStart.x);
          const sweep = cross < 0 ? 1 : 0;

          cmds.push(`A ${fmt(rx)} ${fmt(ry)} 0 0 ${sweep} ${fmt(mEnd.x)} ${fmt(mEnd.y)}`);
        }

        cursorT = jEndT;
      }

      if (tEnd > cursorT + EPS) {
        cmds.push(line(segEndPt));
      }
    } else {
      cmds.push(line(segEndPt));
    }

    // Emit rounded corner curve into next segment
    if (cornerStartTrim[i + 1] > EPS) {
      const next = points[i + 2];
      const nextDx = next.x - b.x;
      const nextDy = next.y - b.y;
      const nextLen = Math.hypot(nextDx, nextDy);
      if (nextLen > EPS) {
        const afterCorner: Point2D = {
          x: b.x + (nextDx / nextLen) * cornerEndTrim[i + 1],
          y: b.y + (nextDy / nextLen) * cornerEndTrim[i + 1],
        };
        const mCtrl = mapPoint(b);
        const mEnd = mapPoint(afterCorner);
        cmds.push(`Q ${fmt(mCtrl.x)} ${fmt(mCtrl.y)} ${fmt(mEnd.x)} ${fmt(mEnd.y)}`);
      }
    }
  }

  return cmds.join(' ');
}

function simplifyPreservingEndpoints(
  pts: readonly Point2D[],
  begin: Point2D,
  end: Point2D,
): Point2D[] {
  const simplified = simplifyOrthogonalPath(pts);
  if (simplified.length === 0) {
    return [copyPoint(begin), copyPoint(end)];
  }
  if (simplified.length === 1) {
    return [copyPoint(begin), copyPoint(end)];
  }
  simplified[0] = copyPoint(begin);
  simplified[simplified.length - 1] = copyPoint(end);
  return simplified;
}

/**
 * Slide an orthogonal connector segment perpendicular to its orientation to `targetCoord`.
 * Leaves glued `begin` and `end` endpoints untouched by inserting a dogleg stub when
 * dragging the first or last segment, and splits a 2-point straight orthogonal segment
 * into a 4-point Z-path.
 */
export function adjustOrthogonalSegment(
  waypoints: readonly Point2D[],
  segmentIndex: number,
  targetCoord: number,
): Point2D[] {
  if (
    waypoints.length < 2 ||
    segmentIndex < 0 ||
    segmentIndex >= waypoints.length - 1 ||
    !Number.isFinite(targetCoord)
  ) {
    return waypoints.map(copyPoint);
  }

  const begin = copyPoint(waypoints[0]);
  const end = copyPoint(waypoints[waypoints.length - 1]);
  const a = waypoints[segmentIndex];
  const b = waypoints[segmentIndex + 1];
  const dx = Math.abs(b.x - a.x);
  const dy = Math.abs(b.y - a.y);

  if (Math.hypot(dx, dy) < EPS) {
    return waypoints.map(copyPoint);
  }

  const isHoriz = dy <= dx;
  let nextPts: Point2D[];

  if (waypoints.length === 2) {
    nextPts = isHoriz
      ? [begin, { x: begin.x, y: targetCoord }, { x: end.x, y: targetCoord }, end]
      : [begin, { x: targetCoord, y: begin.y }, { x: targetCoord, y: end.y }, end];
  } else if (segmentIndex === 0) {
    const rest = waypoints.slice(2).map(copyPoint);
    nextPts = isHoriz
      ? [begin, { x: begin.x, y: targetCoord }, { x: b.x, y: targetCoord }, ...rest]
      : [begin, { x: targetCoord, y: begin.y }, { x: targetCoord, y: b.y }, ...rest];
  } else if (segmentIndex === waypoints.length - 2) {
    const prefix = waypoints.slice(0, waypoints.length - 2).map(copyPoint);
    nextPts = isHoriz
      ? [...prefix, { x: a.x, y: targetCoord }, { x: end.x, y: targetCoord }, end]
      : [...prefix, { x: targetCoord, y: a.y }, { x: targetCoord, y: end.y }, end];
  } else {
    nextPts = waypoints.map(copyPoint);
    if (isHoriz) {
      nextPts[segmentIndex].y = targetCoord;
      nextPts[segmentIndex + 1].y = targetCoord;
    } else {
      nextPts[segmentIndex].x = targetCoord;
      nextPts[segmentIndex + 1].x = targetCoord;
    }
  }

  return simplifyPreservingEndpoints(nextPts, begin, end);
}

/**
 * Re-anchor existing orthogonal connector waypoints to updated `begin` and `end`
 * positions while keeping the user's manual interior bend positions intact.
 */
export function reanchorOrthogonalWaypoints(
  waypoints: readonly Point2D[],
  begin: Point2D,
  end: Point2D,
): Point2D[] {
  if (waypoints.length < 2) {
    return [copyPoint(begin), copyPoint(end)];
  }

  if (waypoints.length === 2) {
    if (Math.abs(begin.x - end.x) < EPS || Math.abs(begin.y - end.y) < EPS) {
      return [copyPoint(begin), copyPoint(end)];
    }
    const firstHoriz = Math.abs(waypoints[0].y - waypoints[1].y) < EPS;
    if (firstHoriz) {
      const midX = (begin.x + end.x) * 0.5;
      return simplifyPreservingEndpoints(
        [begin, { x: midX, y: begin.y }, { x: midX, y: end.y }, end],
        begin,
        end,
      );
    }
    const midY = (begin.y + end.y) * 0.5;
    return simplifyPreservingEndpoints(
      [begin, { x: begin.x, y: midY }, { x: end.x, y: midY }, end],
      begin,
      end,
    );
  }

  const firstHoriz = Math.abs(waypoints[0].y - waypoints[1].y) < EPS;

  if (waypoints.length === 3) {
    const corner: Point2D = firstHoriz
      ? { x: end.x, y: begin.y }
      : { x: begin.x, y: end.y };
    return simplifyPreservingEndpoints([begin, corner, end], begin, end);
  }

  const lastIdx = waypoints.length - 1;
  const lastHoriz = Math.abs(waypoints[lastIdx].y - waypoints[lastIdx - 1].y) < EPS;

  const pts = waypoints.map(copyPoint);
  pts[0] = copyPoint(begin);
  if (firstHoriz) {
    pts[1].y = begin.y;
  } else {
    pts[1].x = begin.x;
  }

  pts[lastIdx] = copyPoint(end);
  if (lastHoriz) {
    pts[lastIdx - 1].y = end.y;
  } else {
    pts[lastIdx - 1].x = end.x;
  }

  return simplifyPreservingEndpoints(pts, begin, end);
}

/**
 * Serialize connector waypoints to `"x1,y1;x2,y2;..."` rounded cleanly to 4 decimal places.
 */
export function serializeStoredWaypoints(pts: readonly Point2D[]): string {
  return pts.map((pt) => `${fmt(pt.x)},${fmt(pt.y)}`).join(';');
}

/**
 * Parse connector waypoints stored in `"x1,y1;x2,y2;..."` format.
 * Returns `null` if the string is missing, malformed, or contains fewer than 2 finite points.
 */
export function parseStoredWaypoints(raw?: string): Point2D[] | null {
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (trimmed.length === 0) return null;

  const segments = trimmed.split(';');
  const pts: Point2D[] = [];

  for (const seg of segments) {
    const pairText = seg.trim();
    if (pairText.length === 0) return null;
    const parts = pairText.split(',');
    if (parts.length !== 2) return null;
    const xStr = parts[0].trim();
    const yStr = parts[1].trim();
    if (xStr.length === 0 || yStr.length === 0) return null;
    const x = Number(xStr);
    const y = Number(yStr);
    if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
    pts.push({ x, y });
  }

  return pts.length >= 2 ? pts : null;
}
