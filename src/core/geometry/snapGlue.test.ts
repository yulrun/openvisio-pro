import { describe, expect, it } from 'vitest';
import {
  getShapeConnectionPointsInPage,
  snapPoint,
  type GuideLine,
} from '@/core/geometry/snapGlue';
import type { VCell, VRow, VShape } from '@/types/visio';

function numCell(name: string, val: number): VCell {
  return { name, value: String(val), numericValue: val, unit: 'IN' };
}

function makeShapeWithConnections(
  id: number,
  pinX: number,
  pinY: number,
  width: number,
  height: number,
  connections: Array<{ x: number; y: number; index?: number; name?: string; del?: boolean }> = [],
  options?: { angle?: number; shapes?: VShape[]; type?: VShape['type']; objType?: number },
): VShape {
  const rows: VRow[] = connections.map((c) => ({
    index: c.index,
    name: c.name,
    type: 'Row',
    del: c.del,
    cells: {
      X: numCell('X', c.x),
      Y: numCell('Y', c.y),
    },
  }));

  const sections: VShape['sheet']['sections'] =
    rows.length > 0
      ? {
          Connection: {
            name: 'Connection',
            cells: {},
            rows,
          },
        }
      : {};

  const cells: Record<string, VCell> = {
    PinX: numCell('PinX', pinX),
    PinY: numCell('PinY', pinY),
    Width: numCell('Width', width),
    Height: numCell('Height', height),
    LocPinX: numCell('LocPinX', width * 0.5),
    LocPinY: numCell('LocPinY', height * 0.5),
    Angle: numCell('Angle', options?.angle ?? 0),
  };
  if (options?.objType !== undefined) {
    cells['ObjType'] = { name: 'ObjType', value: String(options.objType), numericValue: options.objType };
  }

  return {
    id,
    name: `Sheet.${id}`,
    nameU: `Sheet.${id}`,
    type: options?.type ?? 'Shape',
    sheet: {
      cells,
      sections,
    },
    shapes: options?.shapes ?? [],
  };
}

describe('getShapeConnectionPointsInPage', () => {
  it('transforms local connection points to page inches and skips deleted rows', () => {
    // Center (4, 5), size 2x4 => bottom-left corner is (3, 3)
    const shape = makeShapeWithConnections(7, 4, 5, 2, 4, [
      { index: 1, x: 1, y: 0 },   // bottom center => (4, 3)
      { index: 2, x: 2, y: 2 },   // right center  => (5, 5)
      { index: 3, x: 1, y: 4, del: true }, // deleted, should be skipped
    ]);

    const cps = getShapeConnectionPointsInPage([shape]);
    expect(cps).toHaveLength(2);
    expect(cps[0]).toEqual({
      index: 1,
      point: { x: 4, y: 3 },
      cellName: 'Connections.X1',
      toPart: 101,
    });
    expect(cps[1]).toEqual({
      index: 2,
      point: { x: 5, y: 5 },
      cellName: 'Connections.X2',
      toPart: 102,
    });
  });

  it('handles rotated shapes and nested group chains', () => {
    // Shape at (5, 5), size 2x2 rotated 90 deg CCW
    // Local right-middle (2, 1) -> offset (+1, 0) rotated 90 deg -> (0, +1) -> page (5, 6)
    const rotated = makeShapeWithConnections(1, 5, 5, 2, 2, [{ index: 1, x: 2, y: 1 }], {
      angle: Math.PI / 2,
    });

    const cps = getShapeConnectionPointsInPage([rotated]);
    expect(cps[0].point.x).toBeCloseTo(5, 6);
    expect(cps[0].point.y).toBeCloseTo(6, 6);
  });

  it('populates rowName from Connection row.name when present', () => {
    const shape = makeShapeWithConnections(4, 3, 3, 2, 2, [
      { index: 1, name: 'LeftPort', x: 0, y: 1 },
      { index: 2, x: 2, y: 1 },
    ]);

    const cps = getShapeConnectionPointsInPage([shape]);
    expect(cps).toHaveLength(2);
    expect(cps[0].rowName).toBe('LeftPort');
    expect(cps[1].rowName).toBeUndefined();
    expect('rowName' in cps[1]).toBe(false);
  });

  it('returns empty array for empty chain or missing Connection section', () => {
    expect(getShapeConnectionPointsInPage([])).toEqual([]);
    const bare = makeShapeWithConnections(1, 2, 2, 2, 2);
    expect(getShapeConnectionPointsInPage([bare])).toEqual([]);
  });
});

describe('snapPoint', () => {
  it('prioritizes connection point glue over guides, alignment boxes, and grid', () => {
    const target = makeShapeWithConnections(5, 2, 2, 2, 2, [
      { index: 2, x: 2, y: 1 }, // right midpoint => (3, 2)
    ]);
    const guides: GuideLine[] = [
      { id: 1, orientation: 'vertical', position: 3.03 },
      { id: 2, orientation: 'horizontal', position: 2.04 },
    ];

    const res = snapPoint({ x: 3.05, y: 2.02 }, [target], {
      guides,
      gridSpacing: 0.25,
      threshold: 0.15,
    });

    expect(res.point).toEqual({ x: 3, y: 2 });
    expect(res.snappedX).toBe(true);
    expect(res.snappedY).toBe(true);
    expect(res.snapKindX).toBe('connectionPoint');
    expect(res.snapKindY).toBe('connectionPoint');
    expect(res.glueTarget).toEqual({
      shapeId: 5,
      toPart: 102,
      toCell: 'Connections.X2',
      point: { x: 3, y: 2 },
      kind: 'connectionPoint',
    });
    expect(res.dynamicGuides).toEqual([]);
  });

  it('snaps independently to guides, alignment box edges, and grid in priority order', () => {
    // Shape [1..3] x [4..6], center (2, 5)
    const refShape = makeShapeWithConnections(2, 2, 5, 2, 2);
    const guides: GuideLine[] = [
      { id: 1, orientation: 'vertical', position: 5.05 }, // beats grid at 5.0
    ];

    // X near vertical guide (5.05), Y near top edge of refShape (6.0)
    const res1 = snapPoint({ x: 5.02, y: 5.96 }, [refShape], {
      guides,
      gridSpacing: 0.25,
      threshold: 0.15,
    });
    expect(res1.point.x).toBeCloseTo(5.05, 6);
    expect(res1.point.y).toBeCloseTo(6, 6);
    expect(res1.snapKindX).toBe('guide');
    expect(res1.snapKindY).toBe('alignment');
    expect(res1.dynamicGuides).toHaveLength(1);
    expect(res1.dynamicGuides[0]).toMatchObject({
      orientation: 'horizontal',
      position: 6,
      label: 'top',
    });
    expect(res1.dynamicGuides[0].from.x).toBeCloseTo(1, 6);
    expect(res1.dynamicGuides[0].to.x).toBeCloseTo(5.05, 6);

    // X far from guides/shapes -> snaps to grid; Y near center of refShape -> alignment
    const res2 = snapPoint({ x: 6.22, y: 5.03 }, [refShape], {
      guides,
      gridSpacing: 0.25,
      threshold: 0.15,
    });
    expect(res2.point.x).toBeCloseTo(6.25, 6);
    expect(res2.point.y).toBeCloseTo(5, 6);
    expect(res2.snapKindX).toBe('grid');
    expect(res2.snapKindY).toBe('alignment');
    expect(res2.dynamicGuides).toHaveLength(1);
    expect(res2.dynamicGuides[0].label).toBe('center');
  });

  it('excludes shapes in excludeShapeIds and Guide shapes', () => {
    const selfShape = makeShapeWithConnections(1, 2, 2, 2, 2, [{ index: 1, x: 1, y: 1 }]);
    const guideShape = makeShapeWithConnections(9, 2, 2, 0.01, 10, [], { type: 'Guide' });

    const res = snapPoint({ x: 2.02, y: 2.02 }, [selfShape, guideShape], {
      excludeShapeIds: new Set([1]),
      snapGrid: false,
      threshold: 0.2,
    });

    expect(res.snappedX).toBe(false);
    expect(res.snappedY).toBe(false);
    expect(res.glueTarget).toBeUndefined();
    expect(res.point).toEqual({ x: 2.02, y: 2.02 });
  });

  it('respects disabled snap flags and returns unsnapped point', () => {
    const res = snapPoint({ x: 1.13, y: 2.37 }, [], {
      snapGrid: false,
      snapGuides: false,
      snapConnectionPoints: false,
      snapAlignmentBox: false,
    });

    expect(res.snappedX).toBe(false);
    expect(res.snappedY).toBe(false);
    expect(res.point).toEqual({ x: 1.13, y: 2.37 });
    expect(res.dynamicGuides).toEqual([]);
  });

  it('glues to axis-aligned and rotated shape corners when snapVertices is true', () => {
    // Axis-aligned shape at center (4, 5), size 2x4 => corners (3,3), (5,3), (5,7), (3,7)
    const box = makeShapeWithConnections(10, 4, 5, 2, 4);

    const resBox = snapPoint({ x: 4.94, y: 7.05 }, [box], {
      snapVertices: true,
      snapGrid: false,
      threshold: 0.15,
    });
    expect(resBox.snappedX).toBe(true);
    expect(resBox.snappedY).toBe(true);
    expect(resBox.point.x).toBeCloseTo(5, 6);
    expect(resBox.point.y).toBeCloseTo(7, 6);
    expect(resBox.glueTarget).toEqual({
      shapeId: 10,
      toPart: 1,
      toCell: 'PinX',
      point: { x: 5, y: 7 },
      kind: 'vertex',
      localRatio: { x: 1, y: 1 },
    });

    // Disabled by default (snapVertices omitted)
    const resDefault = snapPoint({ x: 4.94, y: 7.05 }, [box], {
      snapGrid: false,
      snapAlignmentBox: false,
      threshold: 0.15,
    });
    expect(resDefault.glueTarget).toBeUndefined();

    // Rotated 90 deg CCW around center (5, 5), size 4x2
    // Local (4, 0) -> offset (+2, -1) -> rotated (+1, +2) -> page (6, 7), localRatio (1, 0)
    const rotated = makeShapeWithConnections(11, 5, 5, 4, 2, [], { angle: Math.PI / 2 });
    const resRot = snapPoint({ x: 6.04, y: 6.96 }, [rotated], {
      snapVertices: true,
      snapGrid: false,
      threshold: 0.15,
    });
    expect(resRot.glueTarget).toBeDefined();
    expect(resRot.glueTarget?.kind).toBe('vertex');
    expect(resRot.glueTarget?.shapeId).toBe(11);
    expect(resRot.glueTarget?.toPart).toBe(1);
    expect(resRot.glueTarget?.toCell).toBe('PinX');
    expect(resRot.glueTarget?.localRatio).toEqual({ x: 1, y: 0 });
    expect(resRot.point.x).toBeCloseTo(6, 6);
    expect(resRot.point.y).toBeCloseTo(7, 6);

    // Connector shapes (ObjType === 2) are skipped for vertex snapping
    const connector = makeShapeWithConnections(12, 2, 2, 2, 2, [], { objType: 2 });
    const resConn = snapPoint({ x: 1.02, y: 1.02 }, [connector], {
      snapVertices: true,
      snapGrid: false,
      snapAlignmentBox: false,
      threshold: 0.15,
    });
    expect(resConn.glueTarget).toBeUndefined();
  });

  it('picks the closer of connection point vs vertex corner and prefers connection point on ties', () => {
    // Shape center (2, 2), size 2x2 => bottom-left corner (1, 1), top-left corner (1, 3)
    // Connection point at local (0.1, 0) => page (1.1, 1)
    const shape = makeShapeWithConnections(20, 2, 2, 2, 2, [
      { index: 1, name: 'NearBL', x: 0.1, y: 0 },
    ]);

    // Closer to vertex (1, 1) than CP (1.1, 1)
    const closerVertex = snapPoint({ x: 1.02, y: 1.0 }, [shape], {
      snapVertices: true,
      snapGrid: false,
      threshold: 0.2,
    });
    expect(closerVertex.glueTarget?.kind).toBe('vertex');
    expect(closerVertex.glueTarget?.localRatio).toEqual({ x: 0, y: 0 });
    expect(closerVertex.point.x).toBeCloseTo(1, 6);
    expect(closerVertex.point.y).toBeCloseTo(1, 6);

    // Closer to CP (1.1, 1) than vertex (1, 1)
    const closerCp = snapPoint({ x: 1.08, y: 1.0 }, [shape], {
      snapVertices: true,
      snapGrid: false,
      threshold: 0.2,
    });
    expect(closerCp.glueTarget?.kind).toBe('connectionPoint');
    expect(closerCp.glueTarget?.toCell).toBe('Connections.X1');
    expect(closerCp.point.x).toBeCloseTo(1.1, 6);
    expect(closerCp.point.y).toBeCloseTo(1, 6);

    // Exact tie at (1.05, 1.0) => connection point wins
    const tie = snapPoint({ x: 1.05, y: 1.0 }, [shape], {
      snapVertices: true,
      snapGrid: false,
      threshold: 0.2,
    });
    expect(tie.glueTarget?.kind).toBe('connectionPoint');
  });

  it('snaps to nested Group sub-shape vertices with exact localRatio', () => {
    // Child at group local (2, 2), size 2x2 => child local (0, 0) is group local (1, 1)
    const child = makeShapeWithConnections(31, 2, 2, 2, 2);
    // Group at page (5, 5), size 6x6 => group local (0, 0) is page (2, 2), so child local (0, 0) is page (3, 3)
    const group = makeShapeWithConnections(30, 5, 5, 6, 6, [], {
      type: 'Group',
      shapes: [child],
    });

    const res = snapPoint({ x: 3.03, y: 3.02 }, [group], {
      snapVertices: true,
      snapGrid: false,
      threshold: 0.15,
    });
    expect(res.glueTarget).toBeDefined();
    expect(res.glueTarget?.shapeId).toBe(31);
    expect(res.glueTarget?.kind).toBe('vertex');
    expect(res.glueTarget?.point.x).toBeCloseTo(3, 6);
    expect(res.glueTarget?.point.y).toBeCloseTo(3, 6);
    expect(res.glueTarget?.localRatio).toEqual({ x: 0, y: 0 });
  });
});
