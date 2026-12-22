import RBush from 'rbush';
import type { Point2D, Rect2D } from '@/core/geometry/transforms';
import { getShapeBoundingBoxInPage } from '@/core/geometry/transforms';
import type { VShape } from '@/types/visio';

/** Entry indexed in the 2D R-tree, stored in Visio page inches (bottom-left Y-up). */
export interface SpatialEntry {
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
  shapeId: number;
  parentGroupId?: number;
  zIndex: number;
  shapeType: VShape['type'];
}

export interface HitTestOptions {
  tolerance?: number;
  includeGroups?: boolean;
  includeSubShapes?: boolean;
}

export interface QueryRectOptions {
  mode?: 'intersects' | 'contained';
  includeSubShapes?: boolean;
}

function normalizeRect(rect: Rect2D): { minX: number; minY: number; maxX: number; maxY: number } {
  const x2 = rect.x + rect.width;
  const y2 = rect.y + rect.height;
  return {
    minX: Math.min(rect.x, x2),
    minY: Math.min(rect.y, y2),
    maxX: Math.max(rect.x, x2),
    maxY: Math.max(rect.y, y2),
  };
}

/**
 * Pure TypeScript 2D spatial index backed by `RBush` for fast hit-testing,
 * marquee selection, and connector obstacle queries in Visio page inches.
 */
export class SpatialIndex {
  private readonly tree = new RBush<SpatialEntry>();
  private readonly entriesById = new Map<number, SpatialEntry>();

  /** Number of indexed shapes (including sub-shapes inside groups). */
  get size(): number {
    return this.entriesById.size;
  }

  /** Remove all entries from the spatial index. */
  clear(): void {
    this.tree.clear();
    this.entriesById.clear();
  }

  /**
   * Rebuild the index from the page's shape tree.
   * Records `zIndex` in draw order (parent groups precede their sub-shapes).
   */
  rebuild(shapes: readonly VShape[]): void {
    this.tree.clear();
    this.entriesById.clear();

    const entries: SpatialEntry[] = [];
    let nextZ = 0;

    const visit = (list: readonly VShape[], ancestors: readonly VShape[], parentGroupId?: number): void => {
      for (const shape of list) {
        const chain = ancestors.length === 0 ? [shape] : [...ancestors, shape];
        const bbox = getShapeBoundingBoxInPage(chain);
        const normalized = normalizeRect(bbox);

        if (
          Number.isFinite(normalized.minX) &&
          Number.isFinite(normalized.minY) &&
          Number.isFinite(normalized.maxX) &&
          Number.isFinite(normalized.maxY)
        ) {
          const entry: SpatialEntry = {
            minX: normalized.minX,
            minY: normalized.minY,
            maxX: normalized.maxX,
            maxY: normalized.maxY,
            shapeId: shape.id,
            zIndex: nextZ,
            shapeType: shape.type,
          };
          if (parentGroupId !== undefined) {
            entry.parentGroupId = parentGroupId;
          }
          nextZ += 1;
          entries.push(entry);
          this.entriesById.set(shape.id, entry);
        }

        if (shape.shapes.length > 0) {
          visit(shape.shapes, chain, shape.id);
        }
      }
    };

    visit(shapes, []);
    if (entries.length > 0) {
      this.tree.load(entries);
    }
  }

  /**
   * Find all shapes hitting a point (within optional tolerance in inches),
   * sorted with the topmost shape (`zIndex` descending) first.
   */
  hitTestPoint(pt: Point2D, options?: HitTestOptions): SpatialEntry[] {
    const tol = Math.max(0, options?.tolerance ?? 0);
    const includeGroups = options?.includeGroups ?? true;
    const includeSubShapes = options?.includeSubShapes ?? false;

    const hits = this.tree.search({
      minX: pt.x - tol,
      minY: pt.y - tol,
      maxX: pt.x + tol,
      maxY: pt.y + tol,
    });

    const filtered: SpatialEntry[] = [];
    for (const entry of hits) {
      if (!includeGroups && entry.shapeType === 'Group') continue;
      if (!includeSubShapes && entry.parentGroupId !== undefined) continue;
      filtered.push(entry);
    }

    filtered.sort((a, b) => b.zIndex - a.zIndex);
    return filtered;
  }

  /**
   * Query shapes intersecting or fully contained within a rectangle
   * (used for marquee drag selection). Results are sorted topmost first.
   */
  queryRect(rect: Rect2D, options?: QueryRectOptions): SpatialEntry[] {
    const mode = options?.mode ?? 'intersects';
    const includeSubShapes = options?.includeSubShapes ?? false;
    const box = normalizeRect(rect);

    const hits = this.tree.search(box);
    const filtered: SpatialEntry[] = [];

    for (const entry of hits) {
      if (!includeSubShapes && entry.parentGroupId !== undefined) continue;
      if (mode === 'contained') {
        if (
          entry.minX < box.minX ||
          entry.maxX > box.maxX ||
          entry.minY < box.minY ||
          entry.maxY > box.maxY
        ) {
          continue;
        }
      }
      filtered.push(entry);
    }

    filtered.sort((a, b) => b.zIndex - a.zIndex);
    return filtered;
  }

  /**
   * Return obstacle bounding rectangles intersecting `bounds` for connector routing.
   * Excludes guides, sub-shapes inside groups, and any IDs in `excludeShapeIds`.
   */
  findObstacles(bounds: Rect2D, excludeShapeIds?: ReadonlySet<number>): Rect2D[] {
    const box = normalizeRect(bounds);
    const hits = this.tree.search(box);
    const obstacles: Rect2D[] = [];

    for (const entry of hits) {
      if (entry.shapeType === 'Guide') continue;
      if (entry.parentGroupId !== undefined) continue;
      if (excludeShapeIds?.has(entry.shapeId)) continue;

      const width = entry.maxX - entry.minX;
      const height = entry.maxY - entry.minY;
      if (width <= 0 && height <= 0) continue;

      obstacles.push({
        x: entry.minX,
        y: entry.minY,
        width,
        height,
      });
    }

    return obstacles;
  }

  /** Return the indexed page-space bounding box for a shape ID, or `null` if absent. */
  getBounds(shapeId: number): Rect2D | null {
    const entry = this.entriesById.get(shapeId);
    if (!entry) return null;
    return {
      x: entry.minX,
      y: entry.minY,
      width: entry.maxX - entry.minX,
      height: entry.maxY - entry.minY,
    };
  }
}
