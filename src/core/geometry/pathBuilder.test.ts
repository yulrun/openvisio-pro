import { describe, expect, it } from 'vitest';

import { buildGeometryPath, buildShapePaths } from '@/core/geometry/pathBuilder';
import { visioToScreen } from '@/core/units/units';
import type { VCell, VRow, VSection, VShape } from '@/types/visio';

function num(name: string, value: number): VCell {
  return { name, value: String(value), numericValue: value };
}

function str(name: string, value: string, formula?: string): VCell {
  return { name, value, formula };
}

function makeSection(
  rows: VRow[],
  cells: Record<string, VCell> = {},
  index = 0,
): VSection {
  return {
    name: 'Geometry',
    index,
    cells,
    rows,
  };
}

function parseCommands(d: string): Array<{ cmd: string; nums: number[] }> {
  const tokens = d.match(/[MLCQAZ]|-?\d+(?:\.\d+)?/g) ?? [];
  const result: Array<{ cmd: string; nums: number[] }> = [];
  let current: { cmd: string; nums: number[] } | null = null;
  for (const tok of tokens) {
    if (/^[MLCQAZ]$/.test(tok)) {
      current = { cmd: tok, nums: [] };
      result.push(current);
    } else if (current) {
      current.nums.push(Number(tok));
    }
  }
  return result;
}

describe('buildGeometryPath basic rows', () => {
  it('builds a closed rectangle from MoveTo/LineTo rows and skips deleted rows', () => {
    const section = makeSection(
      [
        { index: 4, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 1) } },
        { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
        { index: 2, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
        { index: 3, type: 'LineTo', del: true, cells: { X: num('X', 9), Y: num('Y', 9) } },
        { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
        { index: 5, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      ],
      { NoFill: str('NoFill', '0'), NoLine: str('NoLine', '0'), NoSnap: str('NoSnap', '1') },
    );

    const built = buildGeometryPath(section);
    expect(built.d).toBe('M 0 0 L 2 0 L 2 1 L 0 1 L 0 0 Z');
    expect(built.closed).toBe(true);
    expect(built.hasMoveTo).toBe(true);
    expect(built.noFill).toBe(false);
    expect(built.noLine).toBe(false);
    expect(built.noShow).toBe(false);
    expect(built.noSnap).toBe(true);
  });

  it('scales relative MoveTo, LineTo, CubBezTo, and QuadBezTo by shape width/height', () => {
    const section = makeSection([
      { index: 1, type: 'RelMoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'RelLineTo', cells: { X: num('X', 0.5), Y: num('Y', 0) } },
      {
        index: 3,
        type: 'RelCubBezTo',
        cells: {
          A: num('A', 0.75),
          B: num('B', 0),
          C: num('C', 1),
          D: num('D', 0.5),
          X: num('X', 1),
          Y: num('Y', 1),
        },
      },
      {
        index: 4,
        type: 'RelQuadBezTo',
        cells: {
          A: num('A', 0.5),
          B: num('B', 1),
          X: num('X', 0),
          Y: num('Y', 0.5),
        },
      },
    ]);

    const built = buildGeometryPath(section, { width: 4, height: 2 });
    expect(built.d).toBe('M 0 0 L 2 0 C 3 0 4 1 4 2 Q 2 2 0 1');
    expect(built.closed).toBe(false);
  });
});

describe('buildGeometryPath ArcTo', () => {
  it('computes exact radius, flags, and flips sweepFlag under Y-down mapper', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'ArcTo', cells: { X: num('X', 2), Y: num('Y', 0), A: num('A', 1) } },
    ]);

    // In Visio Y-up: chord (0,0)->(2,0), positive sagitta +1 bulges RIGHT/DOWN through (1,-1) -> sweep=1.
    const yUp = buildGeometryPath(section);
    expect(yUp.d).toBe('M 0 0 A 1 1 0 0 1 2 0');

    // Under Y-down screen mapping, handedness flips -> sweep=0 (curves visually DOWN).
    const pageH = 4;
    const yDown = buildGeometryPath(section, {
      mapPoint: (pt) => visioToScreen(pt.x, pt.y, pageH, 1),
      precision: 2,
    });
    const cmds = parseCommands(yDown.d);
    expect(cmds[1].cmd).toBe('A');
    expect(cmds[1].nums[0]).toBeCloseTo(96, 2); // radius 1in -> 96px
    expect(cmds[1].nums[3]).toBe(0); // largeArcFlag
    expect(cmds[1].nums[4]).toBe(0); // flipped sweepFlag
  });

  it('sets largeArcFlag for major arcs and emits L for zero sagitta', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'ArcTo', cells: { X: num('X', 2), Y: num('Y', 0), A: num('A', 1.5) } },
      { index: 3, type: 'ArcTo', cells: { X: num('X', 4), Y: num('Y', 0), A: num('A', 0) } },
    ]);

    const cmds = parseCommands(buildGeometryPath(section).d);
    expect(cmds[1].cmd).toBe('A');
    expect(cmds[1].nums[0]).toBeCloseTo(1.0833, 3); // (1 + 2.25) / 3
    expect(cmds[1].nums[3]).toBe(1); // major arc (|1.5| > 1.0)
    expect(cmds[2]).toEqual({ cmd: 'L', nums: [4, 0] });
  });

  it('samples ArcTo when mapPoint has anisotropic scaling', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'ArcTo', cells: { X: num('X', 2), Y: num('Y', 0), A: num('A', 1) } },
    ]);

    const built = buildGeometryPath(section, {
      mapPoint: (pt) => ({ x: pt.x * 2, y: pt.y }),
      curveSamples: 8,
    });
    const cmds = parseCommands(built.d);
    expect(cmds.some((c) => c.cmd === 'A')).toBe(false);
    expect(cmds[0]).toEqual({ cmd: 'M', nums: [0, 0] });
    // Midpoint sample should pass through (1, -1) mapped -> (2, -1)
    expect(cmds[4].nums[0]).toBeCloseTo(2, 3);
    expect(cmds[4].nums[1]).toBeCloseTo(-1, 3);
    expect(cmds[cmds.length - 1]).toEqual({ cmd: 'L', nums: [4, 0] });
  });
});

describe('buildGeometryPath EllipticalArcTo & Ellipse', () => {
  it('solves EllipticalArcTo radii and orientation accurately', () => {
    // Axis-aligned ellipse center (0,0), rx=2, ry=1.
    // Start (2, 0), midpoint on upper arc (0, 1), end (-2, 0).
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      {
        index: 2,
        type: 'EllipticalArcTo',
        cells: {
          X: num('X', -2),
          Y: num('Y', 0),
          A: num('A', 0),
          B: num('B', 1),
          C: num('C', 0),
          D: num('D', 2),
        },
      },
    ]);

    const cmds = parseCommands(buildGeometryPath(section).d);
    expect(cmds[1].cmd).toBe('A');
    expect(cmds[1].nums[0]).toBeCloseTo(2, 3); // rx
    expect(cmds[1].nums[1]).toBeCloseTo(1, 3); // ry
    expect(cmds[1].nums[2]).toBeCloseTo(0, 3); // rotation deg
    expect(cmds[1].nums[3]).toBe(0); // half ellipse -> not large arc
    expect(cmds[1].nums[4]).toBe(1); // CCW in Y-up
  });

  it('builds closed Ellipse paths with two half-arcs and handles rotated axes', () => {
    const angle = Math.PI / 4;
    const cx = 3;
    const cy = 2;
    const rx = 2;
    const ry = 1;
    const section = makeSection([
      {
        index: 1,
        type: 'Ellipse',
        cells: {
          X: num('X', cx),
          Y: num('Y', cy),
          A: num('A', cx + rx * Math.cos(angle)),
          B: num('B', cy + rx * Math.sin(angle)),
          C: num('C', cx - ry * Math.sin(angle)),
          D: num('D', cy + ry * Math.cos(angle)),
        },
      },
    ]);

    const built = buildGeometryPath(section);
    expect(built.closed).toBe(true);
    expect(built.hasMoveTo).toBe(true);
    const cmds = parseCommands(built.d);
    expect(cmds.map((c) => c.cmd)).toEqual(['M', 'A', 'A', 'Z']);
    expect(cmds[1].nums[0]).toBeCloseTo(2, 3);
    expect(cmds[1].nums[1]).toBeCloseTo(1, 3);
    expect(cmds[1].nums[2]).toBeCloseTo(45, 2);
  });
});

describe('buildGeometryPath PolylineTo, Spline, NURBS, InfiniteLine', () => {
  it('parses relative POLYLINE formula strings with units', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      {
        index: 2,
        type: 'PolylineTo',
        cells: {
          X: num('X', 4),
          Y: num('Y', 2),
          A: str('A', '0', 'POLYLINE(1, 1, 0.25, 0.5, 0.75, 0.25)'),
        },
      },
    ]);

    const built = buildGeometryPath(section, { width: 4, height: 2 });
    expect(built.d).toBe('M 0 0 L 1 1 L 3 0.5 L 4 2');
  });

  it('evaluates SplineStart + SplineKnot sequences smoothly', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      {
        index: 2,
        type: 'SplineStart',
        cells: {
          X: num('X', 1),
          Y: num('Y', 2),
          A: num('A', 0),
          B: num('B', 0),
          C: num('C', 0),
          D: num('D', 3),
        },
      },
      { index: 3, type: 'SplineKnot', cells: { X: num('X', 3), Y: num('Y', 2), A: num('A', 0.5) } },
      { index: 4, type: 'SplineKnot', cells: { X: num('X', 4), Y: num('Y', 0), A: num('A', 1) } },
    ]);

    const built = buildGeometryPath(section, { curveSamples: 12 });
    const cmds = parseCommands(built.d);
    expect(cmds[0]).toEqual({ cmd: 'M', nums: [0, 0] });
    expect(cmds.length).toBeGreaterThan(10);
    // Ends precisely at final knot point (4, 0)
    const last = cmds[cmds.length - 1];
    expect(last.nums[0]).toBeCloseTo(4, 3);
    expect(last.nums[1]).toBeCloseTo(0, 3);
    // Arch peak lies strictly between y=0 and control point y=2
    const mid = cmds[Math.floor(cmds.length / 2)];
    expect(mid.nums[1]).toBeGreaterThan(1);
    expect(mid.nums[1]).toBeLessThan(2);
  });

  it('evaluates rational NURBS quarter circle accurately using Cox-de Boor', () => {
    const w = Math.SQRT1_2;
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 1), Y: num('Y', 0) } },
      {
        index: 2,
        type: 'NURBSTo',
        cells: {
          X: num('X', 0),
          Y: num('Y', 1),
          A: num('A', 1),
          B: num('B', 1),
          C: num('C', 0),
          D: num('D', 1),
          E: str('E', '0', `NURBS(1, 2, 0, 0, 1, 1, 0, ${w})`),
        },
      },
    ]);

    const built = buildGeometryPath(section, { curveSamples: 16 });
    const cmds = parseCommands(built.d);
    // Every sampled point on the rational quadratic Bezier lies on the unit circle!
    for (const c of cmds) {
      expect(Math.hypot(c.nums[0], c.nums[1])).toBeCloseTo(1, 3);
    }
    expect(cmds[cmds.length - 1].nums[0]).toBeCloseTo(0, 3);
    expect(cmds[cmds.length - 1].nums[1]).toBeCloseTo(1, 3);
  });

  it('builds InfiniteLine across a generous span', () => {
    const section = makeSection([
      {
        index: 1,
        type: 'InfiniteLine',
        cells: { X: num('X', 0), Y: num('Y', 1), A: num('A', 1), B: num('B', 1) },
      },
    ]);

    const cmds = parseCommands(buildGeometryPath(section, { width: 10, height: 10 }).d);
    expect(cmds.length).toBe(2);
    expect(cmds[0].cmd).toBe('M');
    expect(cmds[1].cmd).toBe('L');
    expect(cmds[0].nums[0]).toBeLessThan(-500);
    expect(cmds[1].nums[0]).toBeGreaterThan(500);
    expect(cmds[0].nums[1]).toBeCloseTo(1, 4);
    expect(cmds[1].nums[1]).toBeCloseTo(1, 4);
  });
});

describe('buildShapePaths', () => {
  it('sorts Geometry sections by index, scales relative coords, and skips NoShow', () => {
    const shape: VShape = {
      id: 7,
      name: 'MultiGeom',
      nameU: 'MultiGeom',
      type: 'Shape',
      sheet: {
        cells: {
          Width: num('Width', 5),
          Height: num('Height', 3),
        },
        sections: {
          'Geometry:2': makeSection(
            [
              { index: 1, type: 'RelMoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
              { index: 2, type: 'RelLineTo', cells: { X: num('X', 1), Y: num('Y', 1) } },
            ],
            {},
            2,
          ),
          'Geometry:1': makeSection(
            [
              { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
              { index: 2, type: 'LineTo', cells: { X: num('X', 1), Y: num('Y', 1) } },
            ],
            { NoShow: str('NoShow', '1') },
            1,
          ),
          'Geometry:0': makeSection(
            [
              { index: 1, type: 'RelMoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
              { index: 2, type: 'RelLineTo', cells: { X: num('X', 1), Y: num('Y', 0) } },
            ],
            {},
            0,
          ),
        },
      },
      shapes: [],
    };

    const paths = buildShapePaths(shape);
    expect(paths.map((p) => p.index)).toEqual([0, 2]);
    expect(paths[0].d).toBe('M 0 0 L 5 0');
    expect(paths[1].d).toBe('M 0 0 L 5 3');
  });
});

describe('buildGeometryPath cornerRadius fillet rounding', () => {
  it('rounds all 4 corners of a closed rectangle with Q commands and closes with Z', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
      { index: 4, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 1) } },
      { index: 5, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
    ]);

    const built = buildGeometryPath(section, { cornerRadius: 0.2 });
    expect(built.closed).toBe(true);
    expect(built.hasMoveTo).toBe(true);
    expect(built.d).toBe(
      'M 0.2 0 L 1.8 0 Q 2 0 2 0.2 L 2 0.8 Q 2 1 1.8 1 L 0.2 1 Q 0 1 0 0.8 L 0 0.2 Q 0 0 0.2 0 Z',
    );
    const cmds = parseCommands(built.d);
    expect(cmds.filter((c) => c.cmd === 'Q')).toHaveLength(4);
    expect(cmds[cmds.length - 1].cmd).toBe('Z');
  });

  it('rounds RelMoveTo/RelLineTo rectangles in scaled Visio inches before mapPoint', () => {
    const section = makeSection([
      { index: 1, type: 'RelMoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'RelLineTo', cells: { X: num('X', 1), Y: num('Y', 0) } },
      { index: 3, type: 'RelLineTo', cells: { X: num('X', 1), Y: num('Y', 1) } },
      { index: 4, type: 'RelLineTo', cells: { X: num('X', 0), Y: num('Y', 1) } },
      { index: 5, type: 'RelLineTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
    ]);

    const built = buildGeometryPath(section, {
      width: 4,
      height: 2,
      cornerRadius: 0.25,
      mapPoint: (pt) => visioToScreen(pt.x, pt.y, 4, 1),
      precision: 2,
    });
    const cmds = parseCommands(built.d);
    expect(cmds.filter((c) => c.cmd === 'Q')).toHaveLength(4);
    // Start point is exit of (0,0) -> (0.25in, 0in) => (24px, 384px)
    expect(cmds[0]).toEqual({ cmd: 'M', nums: [24, 384] });
    // First corner control point is (4in, 0in) => (384px, 384px), exit (4in, 0.25in) => (384px, 360px)
    expect(cmds[2]).toEqual({ cmd: 'Q', nums: [384, 384, 384, 360] });
    expect(cmds[cmds.length - 1].cmd).toBe('Z');
  });

  it('clamps oversized cornerRadius to half the shortest edge without loops or NaN', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
      { index: 4, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 1) } },
      { index: 5, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
    ]);

    const built = buildGeometryPath(section, { cornerRadius: 10 });
    expect(built.d).not.toContain('NaN');
    expect(built.d).not.toContain('Infinity');
    expect(built.closed).toBe(true);
    // Shortest edge is 1.0 -> max trim r = 0.5
    expect(built.d).toBe(
      'M 0.5 0 L 1.5 0 Q 2 0 2 0.5 L 2 0.5 Q 2 1 1.5 1 L 0.5 1 Q 0 1 0 0.5 L 0 0.5 Q 0 0 0.5 0 Z',
    );
    const cmds = parseCommands(built.d);
    for (const c of cmds) {
      for (const n of c.nums) {
        expect(Number.isFinite(n)).toBe(true);
      }
    }
  });

  it('rounds interior corners of open L and Z polylines while preserving start and end points', () => {
    const lSection = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
    ]);
    const lBuilt = buildGeometryPath(lSection, { cornerRadius: 0.15 });
    expect(lBuilt.closed).toBe(false);
    expect(lBuilt.d).toBe('M 0 0 L 1.85 0 Q 2 0 2 0.15 L 2 1');

    const zSection = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 1), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 1) } },
      { index: 4, type: 'LineTo', cells: { X: num('X', 1), Y: num('Y', 1) } },
    ]);
    const zBuilt = buildGeometryPath(zSection, { cornerRadius: 0.15 });
    expect(zBuilt.closed).toBe(false);
    const zCmds = parseCommands(zBuilt.d);
    expect(zCmds[0]).toEqual({ cmd: 'M', nums: [0, 0] });
    expect(zCmds[zCmds.length - 1]).toEqual({ cmd: 'L', nums: [1, 1] });
    expect(zCmds.filter((c) => c.cmd === 'Q')).toHaveLength(2);
    // Both interior corners use control points (1, 0) and (0, 1)
    const qCmds = zCmds.filter((c) => c.cmd === 'Q');
    expect(qCmds[0].nums.slice(0, 2)).toEqual([1, 0]);
    expect(qCmds[1].nums.slice(0, 2)).toEqual([0, 1]);
  });

  it('skips collinear vertices and preserves curve commands untouched in mixed subpaths', () => {
    const collinear = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 1), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      { index: 4, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
    ]);
    const colBuilt = buildGeometryPath(collinear, { cornerRadius: 0.2 });
    expect(colBuilt.d).toBe('M 0 0 L 1 0 L 1.8 0 Q 2 0 2 0.2 L 2 1');

    const mixed = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
      { index: 4, type: 'ArcTo', cells: { X: num('X', 0), Y: num('Y', 1), A: num('A', 0.5) } },
      { index: 5, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
    ]);
    const mixedBuilt = buildGeometryPath(mixed, { cornerRadius: 0.2 });
    const cmds = parseCommands(mixedBuilt.d);
    expect(cmds.filter((c) => c.cmd === 'A')).toHaveLength(1);
    // Only straight-to-straight corners (0,0) and (2,0) are rounded.
    expect(cmds.filter((c) => c.cmd === 'Q')).toHaveLength(2);
    expect(cmds[cmds.length - 1].cmd).toBe('Z');
  });

  it('leaves output identical when cornerRadius is omitted, 0, or negative', () => {
    const section = makeSection([
      { index: 1, type: 'MoveTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
      { index: 2, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 0) } },
      { index: 3, type: 'LineTo', cells: { X: num('X', 2), Y: num('Y', 1) } },
      { index: 4, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 1) } },
      { index: 5, type: 'LineTo', cells: { X: num('X', 0), Y: num('Y', 0) } },
    ]);

    const expected = 'M 0 0 L 2 0 L 2 1 L 0 1 L 0 0 Z';
    expect(buildGeometryPath(section).d).toBe(expected);
    expect(buildGeometryPath(section, { cornerRadius: 0 }).d).toBe(expected);
    expect(buildGeometryPath(section, { cornerRadius: -0.5 }).d).toBe(expected);
    expect(buildGeometryPath(section, { cornerRadius: 1e-7 }).d).toBe(expected);
  });
});
