import { describe, expect, it } from 'vitest';
import { SpatialIndex } from '@/core/geometry/spatialIndex';
import type { VCell, VShape, VShapeType } from '@/types/visio';

function numCell(name: string, val: number): VCell {
  return { name, value: String(val), numericValue: val, unit: 'IN' };
}

function makeShape(
  id: number,
  pinX: number,
  pinY: number,
  width: number,
  height: number,
  options?: {
    type?: VShapeType;
    angle?: number;
    locPinX?: number;
    locPinY?: number;
    shapes?: VShape[];
  },
): VShape {
  return {
    id,
    name: `Sheet.${id}`,
    nameU: `Sheet.${id}`,
    type: options?.type ?? 'Shape',
    sheet: {
      cells: {
        PinX: numCell('PinX', pinX),
        PinY: numCell('PinY', pinY),
        Width: numCell('Width', width),
        Height: numCell('Height', height),
        LocPinX: numCell('LocPinX', options?.locPinX ?? width * 0.5),
        LocPinY: numCell('LocPinY', options?.locPinY ?? height * 0.5),
        Angle: numCell('Angle', options?.angle ?? 0),
      },
      sections: {},
    },
    shapes: options?.shapes ?? [],
  };
}

describe('SpatialIndex', () => {
  it('indexes shapes and reports size / clear / getBounds accurately', () => {
    const idx = new SpatialIndex();
    expect(idx.size).toBe(0);

    const a = makeShape(1, 2, 3, 2, 1); // [1..3] x [2.5..3.5]
    const b = makeShape(2, 6, 4, 1, 2); // [5.5..6.5] x [3..5]
    idx.rebuild([a, b]);

    expect(idx.size).toBe(2);
    expect(idx.getBounds(1)).toEqual({ x: 1, y: 2.5, width: 2, height: 1 });
    expect(idx.getBounds(2)).toEqual({ x: 5.5, y: 3, width: 1, height: 2 });
    expect(idx.getBounds(99)).toBeNull();

    idx.clear();
    expect(idx.size).toBe(0);
    expect(idx.getBounds(1)).toBeNull();
  });

  it('returns hitTestPoint results sorted topmost zIndex first', () => {
    const idx = new SpatialIndex();
    const bottom = makeShape(10, 3, 3, 4, 4);
    const middle = makeShape(20, 3, 3, 2, 2);
    const top = makeShape(30, 3, 3, 1, 1);

    idx.rebuild([bottom, middle, top]);

    const hits = idx.hitTestPoint({ x: 3, y: 3 });
    expect(hits.map((h) => h.shapeId)).toEqual([30, 20, 10]);
    expect(hits[0].zIndex).toBeGreaterThan(hits[1].zIndex);
    expect(hits[1].zIndex).toBeGreaterThan(hits[2].zIndex);
  });

  it('supports tolerance on hitTestPoint', () => {
    const idx = new SpatialIndex();
    idx.rebuild([makeShape(1, 2, 2, 2, 2)]); // [1..3] x [1..3]

    expect(idx.hitTestPoint({ x: 3.1, y: 2 })).toHaveLength(0);
    expect(idx.hitTestPoint({ x: 3.1, y: 2 }, { tolerance: 0.15 }).map((e) => e.shapeId)).toEqual([
      1,
    ]);
  });

  it('recursively indexes group sub-shapes using page-space transform', () => {
    const idx = new SpatialIndex();
    // Group centered at (5, 5), size 4x4 => local [0..4] maps to page [3..7]
    const sub = makeShape(101, 1, 1, 1, 1); // local [0.5..1.5] => page [3.5..4.5]
    const group = makeShape(100, 5, 5, 4, 4, { type: 'Group', shapes: [sub] });

    idx.rebuild([group]);
    expect(idx.size).toBe(2);

    expect(idx.getBounds(100)).toEqual({ x: 3, y: 3, width: 4, height: 4 });
    expect(idx.getBounds(101)).toEqual({ x: 3.5, y: 3.5, width: 1, height: 1 });

    // Default excludes sub-shapes and includes groups
    expect(idx.hitTestPoint({ x: 4, y: 4 }).map((e) => e.shapeId)).toEqual([100]);

    // Including sub-shapes returns sub-shape on top of group
    const withSubs = idx.hitTestPoint({ x: 4, y: 4 }, { includeSubShapes: true });
    expect(withSubs.map((e) => e.shapeId)).toEqual([101, 100]);
    expect(withSubs[0].parentGroupId).toBe(100);

    // Excluding groups returns only the sub-shape when includeSubShapes is true
    const onlySubs = idx.hitTestPoint(
      { x: 4, y: 4 },
      { includeGroups: false, includeSubShapes: true },
    );
    expect(onlySubs.map((e) => e.shapeId)).toEqual([101]);
  });

  it('supports rotated shapes in bounding box indexing', () => {
    const idx = new SpatialIndex();
    // 2x2 square rotated 45 deg around center (5, 5) => half-diagonal = sqrt(2)
    const rotated = makeShape(1, 5, 5, 2, 2, { angle: Math.PI / 4 });
    idx.rebuild([rotated]);

    const bounds = idx.getBounds(1)!;
    const expectedSize = 2 * Math.SQRT2;
    expect(bounds.width).toBeCloseTo(expectedSize, 6);
    expect(bounds.height).toBeCloseTo(expectedSize, 6);
    expect(bounds.x).toBeCloseTo(5 - Math.SQRT2, 6);
    expect(bounds.y).toBeCloseTo(5 - Math.SQRT2, 6);
  });

  it('supports queryRect in intersects and contained modes (including negative marquee drag)', () => {
    const idx = new SpatialIndex();
    const inside = makeShape(1, 2, 2, 1, 1);    // [1.5..2.5] x [1.5..2.5]
    const partial = makeShape(2, 4, 2, 2, 1);   // [3..5] x [1.5..2.5]
    const outside = makeShape(3, 8, 8, 1, 1);   // [7.5..8.5] x [7.5..8.5]
    idx.rebuild([inside, partial, outside]);

    // Dragging bottom-left to top-right
    const intersects = idx.queryRect({ x: 1, y: 1, width: 3, height: 3 }, { mode: 'intersects' });
    expect(intersects.map((e) => e.shapeId)).toEqual([2, 1]);

    const contained = idx.queryRect({ x: 1, y: 1, width: 3, height: 3 }, { mode: 'contained' });
    expect(contained.map((e) => e.shapeId)).toEqual([1]);

    // Dragging top-right to bottom-left (negative width/height)
    const negMarquee = idx.queryRect({ x: 4, y: 4, width: -3, height: -3 }, { mode: 'contained' });
    expect(negMarquee.map((e) => e.shapeId)).toEqual([1]);
  });

  it('findObstacles excludes guides, sub-shapes, and excludeShapeIds', () => {
    const idx = new SpatialIndex();
    const s1 = makeShape(1, 2, 2, 2, 2);
    const s2 = makeShape(2, 5, 2, 2, 2);
    const guide = makeShape(3, 3, 2, 0.01, 10, { type: 'Guide' });
    const sub = makeShape(11, 1, 1, 0.5, 0.5);
    const group = makeShape(10, 8, 2, 2, 2, { type: 'Group', shapes: [sub] });

    idx.rebuild([s1, s2, guide, group]);

    const obstacles = idx.findObstacles(
      { x: 0, y: 0, width: 12, height: 6 },
      new Set([1]),
    );
    expect(obstacles).toHaveLength(2);
    expect(obstacles).toContainEqual({ x: 4, y: 1, width: 2, height: 2 });
    expect(obstacles).toContainEqual({ x: 7, y: 1, width: 2, height: 2 });
  });
});
