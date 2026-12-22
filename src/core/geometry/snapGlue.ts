import type { Point2D, Rect2D } from '@/core/geometry/transforms';
import {
  applyMatrix,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
} from '@/core/geometry/transforms';
import type { VCell, VSection, VShape } from '@/types/visio';

export interface GuideLine {
  id: number;
  orientation: 'horizontal' | 'vertical';
  position: number;
}

export interface SnapOptions {
  snapGrid?: boolean;
  gridSpacing?: number;
  snapGuides?: boolean;
  snapConnectionPoints?: boolean;
  snapVertices?: boolean;
  snapAlignmentBox?: boolean;
  snapDynamicGuides?: boolean;
  threshold?: number;
  excludeShapeIds?: ReadonlySet<number>;
  guides?: readonly GuideLine[];
}

export interface GlueTarget {
  shapeId: number;
  toPart: number;
  toCell: string;
  point: Point2D;
  kind: 'connectionPoint' | 'center' | 'vertex';
  localRatio?: Point2D;
}

export interface DynamicGuide {
  orientation: 'horizontal' | 'vertical';
  position: number;
  from: Point2D;
  to: Point2D;
  label?: string;
}

export interface SnapResult {
  point: Point2D;
  snappedX: boolean;
  snappedY: boolean;
  snapKindX?: 'grid' | 'guide' | 'connectionPoint' | 'alignment';
  snapKindY?: 'grid' | 'guide' | 'connectionPoint' | 'alignment';
  glueTarget?: GlueTarget;
  dynamicGuides: DynamicGuide[];
}

export interface ConnectionPointInPage {
  index: number;
  point: Point2D;
  cellName: string;
  toPart: number;
  rowName?: string;
}

const DEFAULT_THRESHOLD_IN = 0.15;
const DEFAULT_GRID_SPACING_IN = 0.25;

function normalizeZero(value: number): number {
  return Object.is(value, -0) ? 0 : value;
}

function readNumericCell(cells: Record<string, VCell>, name: string): number | null {
  const cell = cells[name];
  if (!cell) return null;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (!trimmed) return null;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? parsed : null;
}

function findConnectionSection(shape: VShape): VSection | null {
  const sections = shape.sheet.sections;
  if (sections['Connection']) {
    return sections['Connection'];
  }
  for (const section of Object.values(sections)) {
    if (section.name === 'Connection') {
      return section;
    }
  }
  return null;
}

/**
 * Extract all active connection points from the target shape in `shapeChain`
 * and transform them from local shape inches into Visio page inches (Y-up).
 */
export function getShapeConnectionPointsInPage(
  shapeChain: readonly VShape[],
): ConnectionPointInPage[] {
  if (shapeChain.length === 0) return [];
  const target = shapeChain[shapeChain.length - 1];
  const section = findConnectionSection(target);
  if (!section || section.rows.length === 0) return [];

  const matrix = getShapeLocalToPageMatrix(shapeChain);
  const result: ConnectionPointInPage[] = [];

  for (let i = 0; i < section.rows.length; i += 1) {
    const row = section.rows[i];
    if (row.del) continue;

    const x = readNumericCell(row.cells, 'X');
    const y = readNumericCell(row.cells, 'Y');
    if (x === null || y === null) continue;

    const rowIndex = typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : i + 1;
    const point = applyMatrix(matrix, { x, y });
    const entry: ConnectionPointInPage = {
      index: rowIndex,
      point: { x: normalizeZero(point.x), y: normalizeZero(point.y) },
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

interface AlignmentMatch {
  dist: number;
  position: number;
  bbox: Rect2D;
  label: string;
}

/**
 * Snap a point in Visio page inches (Y-up) against page features in strict priority order:
 * 1. Connection Point glue (2D lock, produces `glueTarget`)
 * 2. Guide lines (independent X / Y)
 * 3. Shape alignment box edges & centers (independent X / Y, emits `dynamicGuides`)
 * 4. Grid (independent X / Y)
 */
export function snapPoint(
  point: Point2D,
  shapes: readonly VShape[],
  options?: SnapOptions,
): SnapResult {
  const threshold = Math.max(0, options?.threshold ?? DEFAULT_THRESHOLD_IN);
  const gridSpacing = options?.gridSpacing ?? DEFAULT_GRID_SPACING_IN;
  const snapConnectionPoints = options?.snapConnectionPoints ?? true;
  const snapVertices = options?.snapVertices ?? false;
  const snapGuides = options?.snapGuides ?? true;
  const snapAlignmentBox = options?.snapAlignmentBox ?? true;
  const snapDynamicGuides = options?.snapDynamicGuides ?? true;
  const snapGrid = options?.snapGrid ?? true;
  const exclude = options?.excludeShapeIds;
  const guides = options?.guides ?? [];

  // 1. Priority: Connection point & optional vertex corner glue (2D snap)
  if (snapConnectionPoints || snapVertices) {
    let bestDist = threshold;
    let bestTarget: GlueTarget | null = null;

    const LOCAL_CORNERS: ReadonlyArray<{ fx: number; fy: number }> = [
      { fx: 0, fy: 0 },
      { fx: 1, fy: 0 },
      { fx: 1, fy: 1 },
      { fx: 0, fy: 1 },
    ];

    const visitForConnections = (list: readonly VShape[], ancestors: readonly VShape[]): void => {
      for (const shape of list) {
        if (shape.type === 'Guide' || exclude?.has(shape.id)) continue;
        const chain = ancestors.length === 0 ? [shape] : [...ancestors, shape];

        if (snapConnectionPoints) {
          const cps = getShapeConnectionPointsInPage(chain);
          for (const cp of cps) {
            const dist = Math.hypot(cp.point.x - point.x, cp.point.y - point.y);
            const beatsCurrent =
              bestTarget === null
                ? dist <= bestDist
                : bestTarget.kind === 'vertex'
                  ? dist <= bestDist
                  : dist < bestDist;
            if (beatsCurrent) {
              bestDist = dist;
              bestTarget = {
                shapeId: shape.id,
                toPart: cp.toPart,
                toCell: cp.cellName,
                point: cp.point,
                kind: 'connectionPoint',
              };
            }
          }
        }

        if (snapVertices && readNumericCell(shape.sheet.cells, 'ObjType') !== 2) {
          const params = getShapeTransformParams(shape);
          const matrix = getShapeLocalToPageMatrix(chain);
          for (const corner of LOCAL_CORNERS) {
            const rawPt = applyMatrix(matrix, {
              x: corner.fx * params.width,
              y: corner.fy * params.height,
            });
            if (!Number.isFinite(rawPt.x) || !Number.isFinite(rawPt.y)) continue;
            const cornerPagePt: Point2D = {
              x: normalizeZero(rawPt.x),
              y: normalizeZero(rawPt.y),
            };
            const dist = Math.hypot(cornerPagePt.x - point.x, cornerPagePt.y - point.y);
            const beatsCurrent = bestTarget === null ? dist <= bestDist : dist < bestDist;
            if (beatsCurrent) {
              bestDist = dist;
              bestTarget = {
                shapeId: shape.id,
                toPart: 1,
                toCell: 'PinX',
                point: cornerPagePt,
                kind: 'vertex',
                localRatio: { x: corner.fx, y: corner.fy },
              };
            }
          }
        }

        if (shape.shapes.length > 0) {
          visitForConnections(shape.shapes, chain);
        }
      }
    };

    visitForConnections(shapes, []);

    if (bestTarget !== null) {
      const target: GlueTarget = bestTarget;
      return {
        point: { x: target.point.x, y: target.point.y },
        snappedX: true,
        snappedY: true,
        snapKindX: 'connectionPoint',
        snapKindY: 'connectionPoint',
        glueTarget: target,
        dynamicGuides: [],
      };
    }
  }

  let outX = point.x;
  let outY = point.y;
  let snappedX = false;
  let snappedY = false;
  let snapKindX: SnapResult['snapKindX'];
  let snapKindY: SnapResult['snapKindY'];
  const dynamicGuides: DynamicGuide[] = [];

  // 2. Priority: Guide lines (independent X/Y)
  if (snapGuides && guides.length > 0) {
    let bestDistX = threshold;
    let bestGuideX: number | null = null;
    let bestDistY = threshold;
    let bestGuideY: number | null = null;

    for (const guide of guides) {
      if (!Number.isFinite(guide.position)) continue;
      if (guide.orientation === 'vertical') {
        const dist = Math.abs(guide.position - point.x);
        if (dist <= bestDistX) {
          bestDistX = dist;
          bestGuideX = guide.position;
        }
      } else {
        const dist = Math.abs(guide.position - point.y);
        if (dist <= bestDistY) {
          bestDistY = dist;
          bestGuideY = guide.position;
        }
      }
    }

    if (bestGuideX !== null) {
      outX = bestGuideX;
      snappedX = true;
      snapKindX = 'guide';
    }
    if (bestGuideY !== null) {
      outY = bestGuideY;
      snappedY = true;
      snapKindY = 'guide';
    }
  }

  // 3. Priority: Shape alignment box edges & centers (independent X/Y)
  let alignMatchX: AlignmentMatch | null = null;
  let alignMatchY: AlignmentMatch | null = null;

  if (snapAlignmentBox && (!snappedX || !snappedY)) {
    let bestDistX = threshold;
    let bestDistY = threshold;

    for (const shape of shapes) {
      if (shape.type === 'Guide' || exclude?.has(shape.id)) continue;
      const bbox = getShapeBoundingBoxInPage([shape]);
      if (
        !Number.isFinite(bbox.x) ||
        !Number.isFinite(bbox.y) ||
        !Number.isFinite(bbox.width) ||
        !Number.isFinite(bbox.height)
      ) {
        continue;
      }

      if (!snappedX) {
        const xCandidates: ReadonlyArray<{ pos: number; label: string }> = [
          { pos: bbox.x, label: 'left' },
          { pos: bbox.x + bbox.width * 0.5, label: 'center' },
          { pos: bbox.x + bbox.width, label: 'right' },
        ];
        for (const cand of xCandidates) {
          const dist = Math.abs(cand.pos - point.x);
          if (dist <= bestDistX) {
            bestDistX = dist;
            alignMatchX = { dist, position: cand.pos, bbox, label: cand.label };
          }
        }
      }

      if (!snappedY) {
        const yCandidates: ReadonlyArray<{ pos: number; label: string }> = [
          { pos: bbox.y, label: 'bottom' },
          { pos: bbox.y + bbox.height * 0.5, label: 'center' },
          { pos: bbox.y + bbox.height, label: 'top' },
        ];
        for (const cand of yCandidates) {
          const dist = Math.abs(cand.pos - point.y);
          if (dist <= bestDistY) {
            bestDistY = dist;
            alignMatchY = { dist, position: cand.pos, bbox, label: cand.label };
          }
        }
      }
    }

    if (alignMatchX !== null) {
      const m: AlignmentMatch = alignMatchX;
      outX = m.position;
      snappedX = true;
      snapKindX = 'alignment';
    }
    if (alignMatchY !== null) {
      const m: AlignmentMatch = alignMatchY;
      outY = m.position;
      snappedY = true;
      snapKindY = 'alignment';
    }
  }

  // 4. Priority: Grid (independent X/Y)
  if (snapGrid && Number.isFinite(gridSpacing) && gridSpacing > 0) {
    if (!snappedX) {
      const gx = Math.round(point.x / gridSpacing) * gridSpacing;
      if (Math.abs(gx - point.x) <= threshold) {
        outX = gx;
        snappedX = true;
        snapKindX = 'grid';
      }
    }
    if (!snappedY) {
      const gy = Math.round(point.y / gridSpacing) * gridSpacing;
      if (Math.abs(gy - point.y) <= threshold) {
        outY = gy;
        snappedY = true;
        snapKindY = 'grid';
      }
    }
  }

  outX = normalizeZero(outX);
  outY = normalizeZero(outY);

  // Build dynamic alignment guides after both X and Y are finalized
  if (snapDynamicGuides) {
    if (alignMatchX !== null) {
      const m: AlignmentMatch = alignMatchX;
      const minY = Math.min(m.bbox.y, outY);
      const maxY = Math.max(m.bbox.y + m.bbox.height, outY);
      dynamicGuides.push({
        orientation: 'vertical',
        position: normalizeZero(m.position),
        from: { x: normalizeZero(m.position), y: normalizeZero(minY) },
        to: { x: normalizeZero(m.position), y: normalizeZero(maxY) },
        label: m.label,
      });
    }
    if (alignMatchY !== null) {
      const m: AlignmentMatch = alignMatchY;
      const minX = Math.min(m.bbox.x, outX);
      const maxX = Math.max(m.bbox.x + m.bbox.width, outX);
      dynamicGuides.push({
        orientation: 'horizontal',
        position: normalizeZero(m.position),
        from: { x: normalizeZero(minX), y: normalizeZero(m.position) },
        to: { x: normalizeZero(maxX), y: normalizeZero(m.position) },
        label: m.label,
      });
    }
  }

  const result: SnapResult = {
    point: { x: outX, y: outY },
    snappedX,
    snappedY,
    dynamicGuides,
  };
  if (snapKindX !== undefined) {
    result.snapKindX = snapKindX;
  }
  if (snapKindY !== undefined) {
    result.snapKindY = snapKindY;
  }
  return result;
}
