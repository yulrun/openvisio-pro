import { describe, expect, it } from 'vitest';
import { createCell, createShape } from '@/core/document/factory';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import {
  applyMatrix,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
} from '@/core/geometry/transforms';
import type { VShape } from '@/types/visio';
import { applyBooleanOperation } from './shapeOps';

/** Compute total signed area magnitude of a shape's Geometry sections in page space (even-odd). */
function computeShapeTotalArea(shape: VShape): number {
  const mat = getShapeLocalToPageMatrix([shape]);
  const paths = buildShapePaths(shape, {
    mapPoint: (pt) => applyMatrix(mat, pt),
    precision: 6,
  });

  let total = 0;
  for (const path of paths) {
    if (path.noFill) continue;
    // Parse M/L subpaths produced by shapeOps output.
    const subpaths: Array<Array<[number, number]>> = [];
    let current: Array<[number, number]> | null = null;
    const re = /([MLZ])|([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)/g;
    const tokens: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = re.exec(path.d)) !== null) {
      tokens.push(m[0]);
    }
    let i = 0;
    while (i < tokens.length) {
      const t = tokens[i];
      if (t === 'M') {
        if (current) subpaths.push(current);
        current = [[Number(tokens[i + 1]), Number(tokens[i + 2])]];
        i += 3;
      } else if (t === 'L') {
        if (current) current.push([Number(tokens[i + 1]), Number(tokens[i + 2])]);
        i += 3;
      } else if (t === 'Z') {
        if (current) {
          subpaths.push(current);
          current = null;
        }
        i += 1;
      } else {
        i += 1;
      }
    }
    if (current) subpaths.push(current);

    for (const ring of subpaths) {
      let s = 0;
      for (let k = 0; k < ring.length; k += 1) {
        const [x1, y1] = ring[k];
        const [x2, y2] = ring[(k + 1) % ring.length];
        s += x1 * y2 - x2 * y1;
      }
      // Since outer rings are CCW (+) and holes are CW (-), summing signed areas gives net area!
      total += s * 0.5;
    }
  }
  return Math.abs(total);
}

describe('applyBooleanOperation', () => {
  it('throws a descriptive error if fewer than 2 shapes are provided', () => {
    const r = createShape({ id: 1, pinX: 1, pinY: 1, width: 2, height: 2 });
    expect(() => applyBooleanOperation([], 'union')).toThrow(/at least 2 shapes/i);
    expect(() => applyBooleanOperation([r], 'subtract')).toThrow(/at least 2 shapes/i);
  });

  it('computes union of two overlapping rectangles with tight bounding box and inherited style', () => {
    // A: [0, 2] x [0, 2] (area 4)
    const a = createShape({
      id: 1,
      pinX: 1,
      pinY: 1,
      width: 2,
      height: 2,
      fillForegnd: '#2B579A',
      lineColor: '#16457A',
      lineWeightPt: 1.5,
      fillStyle: 3,
    });
    // B: [1, 3] x [0, 2] (area 4), overlap = [1, 2] x [0, 2] (area 2)
    const b = createShape({
      id: 2,
      pinX: 2,
      pinY: 1,
      width: 2,
      height: 2,
      fillForegnd: '#FF0000',
    });

    const out = applyBooleanOperation([a, b], 'union', { startId: 100 });
    expect(out).toHaveLength(1);
    const merged = out[0];
    expect(merged.id).toBe(100);

    const bbox = getShapeBoundingBoxInPage([merged]);
    expect(bbox.x).toBeCloseTo(0, 4);
    expect(bbox.y).toBeCloseTo(0, 4);
    expect(bbox.width).toBeCloseTo(3, 4);
    expect(bbox.height).toBeCloseTo(2, 4);
    expect(computeShapeTotalArea(merged)).toBeCloseTo(6, 4);

    // Inherits style from primary (first) shape
    expect(merged.sheet.cells.FillForegnd?.value).toBe('#2B579A');
    expect(merged.sheet.cells.LineColor?.value).toBe('#16457A');
    expect(merged.fillStyle).toBe(3);
  });

  it('computes intersect of two overlapping rectangles and returns [] when disjoint', () => {
    const a = createShape({ id: 1, pinX: 1, pinY: 1, width: 2, height: 2 });
    const b = createShape({ id: 2, pinX: 2, pinY: 1, width: 2, height: 2 });

    const out = applyBooleanOperation([a, b], 'intersect');
    expect(out).toHaveLength(1);
    const bbox = getShapeBoundingBoxInPage([out[0]]);
    expect(bbox.x).toBeCloseTo(1, 4);
    expect(bbox.y).toBeCloseTo(0, 4);
    expect(bbox.width).toBeCloseTo(1, 4);
    expect(bbox.height).toBeCloseTo(2, 4);
    expect(computeShapeTotalArea(out[0])).toBeCloseTo(2, 4);

    const far = createShape({ id: 3, pinX: 10, pinY: 10, width: 2, height: 2 });
    expect(applyBooleanOperation([a, far], 'intersect')).toEqual([]);
  });

  it('computes subtract (difference) removing B from A', () => {
    const a = createShape({ id: 1, pinX: 1, pinY: 1, width: 2, height: 2 });
    const b = createShape({ id: 2, pinX: 2, pinY: 1, width: 2, height: 2 });

    const out = applyBooleanOperation([a, b], 'subtract');
    expect(out).toHaveLength(1);
    const bbox = getShapeBoundingBoxInPage([out[0]]);
    expect(bbox.x).toBeCloseTo(0, 4);
    expect(bbox.y).toBeCloseTo(0, 4);
    expect(bbox.width).toBeCloseTo(1, 4);
    expect(bbox.height).toBeCloseTo(2, 4);
    expect(computeShapeTotalArea(out[0])).toBeCloseTo(2, 4);
  });

  it('preserves interior holes using MoveTo/LineTo subpaths on subtract and combine (XOR)', () => {
    // Outer frame [0, 4] x [0, 4] (area 16)
    const outer = createShape({ id: 1, pinX: 2, pinY: 2, width: 4, height: 4 });
    // Inner square [1, 3] x [1, 3] (area 4)
    const inner = createShape({ id: 2, pinX: 2, pinY: 2, width: 2, height: 2 });

    const sub = applyBooleanOperation([outer, inner], 'subtract');
    expect(sub).toHaveLength(1);
    const subGeom = sub[0].sheet.sections['Geometry:0'];
    const subMoveTos = subGeom.rows.filter((r) => r.type === 'MoveTo');
    expect(subMoveTos).toHaveLength(2); // outer subpath + hole subpath
    expect(computeShapeTotalArea(sub[0])).toBeCloseTo(12, 4);

    // Combine (XOR) of concentric outer + inner produces the exact same ring with hole
    const comb = applyBooleanOperation([outer, inner], 'combine');
    expect(comb).toHaveLength(1);
    const combMoveTos = comb[0].sheet.sections['Geometry:0'].rows.filter(
      (r) => r.type === 'MoveTo',
    );
    expect(combMoveTos).toHaveLength(2);
    expect(computeShapeTotalArea(comb[0])).toBeCloseTo(12, 4);
  });

  it('computes combine (XOR) of two overlapping rectangles excluding their overlap', () => {
    const a = createShape({ id: 1, pinX: 1, pinY: 1, width: 2, height: 2 }); // [0,2]x[0,2]
    const b = createShape({ id: 2, pinX: 2, pinY: 1, width: 2, height: 2 }); // [1,3]x[0,2]

    const out = applyBooleanOperation([a, b], 'combine');
    expect(out).toHaveLength(1);
    // Two disjoint islands [0,1]x[0,2] and [2,3]x[0,2] -> total area = 4
    expect(Object.keys(out[0].sheet.sections).filter((k) => k.startsWith('Geometry:'))).toHaveLength(2);
    expect(computeShapeTotalArea(out[0])).toBeCloseTo(4, 4);
  });

  it('computes fragment partitioning two overlapping rectangles into 3 non-overlapping shapes', () => {
    const a = createShape({ id: 1, pinX: 1, pinY: 1, width: 2, height: 2 }); // [0,2]x[0,2]
    const b = createShape({ id: 2, pinX: 2, pinY: 1, width: 2, height: 2 }); // [1,3]x[0,2]

    const frags = applyBooleanOperation([a, b], 'fragment', { startId: 10 });
    expect(frags).toHaveLength(3);
    expect(frags.map((f) => f.id)).toEqual([10, 11, 12]);

    const areas = frags.map(computeShapeTotalArea).sort((x, y) => x - y);
    expect(areas[0]).toBeCloseTo(2, 4);
    expect(areas[1]).toBeCloseTo(2, 4);
    expect(areas[2]).toBeCloseTo(2, 4);

    // Total area equals union area (6)
    const sumArea = areas.reduce((acc, v) => acc + v, 0);
    expect(sumArea).toBeCloseTo(6, 4);
  });

  it('handles ellipses (SVG A arcs) and rotated shapes accurately', () => {
    // Circle radius 1 centered at (2, 2), area = pi ≈ 3.14159
    const circle = createShape({
      id: 1,
      pinX: 2,
      pinY: 2,
      width: 2,
      height: 2,
      geometry: 'ellipse',
    });
    // Half-plane box covering right half of circle [2, 4] x [0, 4]
    const rightHalf = createShape({
      id: 2,
      pinX: 3,
      pinY: 2,
      width: 2,
      height: 4,
    });

    const clipped = applyBooleanOperation([circle, rightHalf], 'intersect', {
      samplesPerCurve: 32,
    });
    expect(clipped).toHaveLength(1);
    expect(computeShapeTotalArea(clipped[0])).toBeCloseTo(Math.PI * 0.5, 2);

    // Rotated square (45 deg) intersected with unrotated circle
    const diamond = createShape({
      id: 3,
      pinX: 2,
      pinY: 2,
      width: 2,
      height: 2,
      angle: Math.PI / 4,
    });
    const unionRes = applyBooleanOperation([circle, diamond], 'union', {
      samplesPerCurve: 32,
    });
    expect(unionRes).toHaveLength(1);
    expect(computeShapeTotalArea(unionRes[0])).toBeGreaterThan(Math.PI);
  });

  it('handles cubic Bezier (RelCubBezTo) shapes in boolean operations', () => {
    const rounded = createShape({
      id: 1,
      pinX: 1,
      pinY: 1,
      width: 2,
      height: 2,
      geometry: 'none',
      sections: {
        'Geometry:0': {
          name: 'Geometry',
          index: 0,
          cells: {
            NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
            NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
            NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
            NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
          },
          rows: [
            { index: 1, type: 'MoveTo', cells: { X: createCell('X', 0), Y: createCell('Y', 0) } },
            { index: 2, type: 'LineTo', cells: { X: createCell('X', 2), Y: createCell('Y', 0) } },
            {
              index: 3,
              type: 'RelCubBezTo',
              cells: {
                A: createCell('A', 1),
                B: createCell('B', 0.5),
                C: createCell('C', 1),
                D: createCell('D', 1),
                X: createCell('X', 0.5),
                Y: createCell('Y', 1),
              },
            },
            {
              index: 4,
              type: 'RelQuadBezTo',
              cells: {
                A: createCell('A', 0),
                B: createCell('B', 1),
                X: createCell('X', 0),
                Y: createCell('Y', 0),
              },
            },
          ],
        },
      },
    });
    const cutter = createShape({ id: 2, pinX: 1, pinY: 1, width: 1, height: 1 });
    const res = applyBooleanOperation([rounded, cutter], 'subtract');
    expect(res).toHaveLength(1);
    expect(computeShapeTotalArea(res[0])).toBeGreaterThan(0);
    expect(computeShapeTotalArea(res[0])).toBeLessThan(4);
  });
});
