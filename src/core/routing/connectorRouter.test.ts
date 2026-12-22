import { describe, expect, it } from 'vitest';
import {
  adjustOrthogonalSegment,
  buildRoutedConnectorSvgPath,
  detectLineJumps,
  parseStoredWaypoints,
  reanchorOrthogonalWaypoints,
  routeConnector,
  serializeStoredWaypoints,
} from '@/core/routing/connectorRouter';
import type { Point2D, Rect2D } from '@/core/geometry/transforms';

function assertAllSegmentsOrthogonal(points: readonly Point2D[]): void {
  for (let i = 0; i < points.length - 1; i += 1) {
    const dx = Math.abs(points[i + 1].x - points[i].x);
    const dy = Math.abs(points[i + 1].y - points[i].y);
    expect(dx < 1e-5 || dy < 1e-5).toBe(true);
  }
}

function assertPathAvoidsRect(points: readonly Point2D[], rect: Rect2D, eps = 1e-4): void {
  const minX = rect.x + eps;
  const maxX = rect.x + rect.width - eps;
  const minY = rect.y + eps;
  const maxY = rect.y + rect.height - eps;

  for (let i = 0; i < points.length - 1; i += 1) {
    const a = points[i];
    const b = points[i + 1];
    if (Math.abs(a.y - b.y) < 1e-5) {
      const y = a.y;
      const sx0 = Math.min(a.x, b.x);
      const sx1 = Math.max(a.x, b.x);
      const crosses = y > minY && y < maxY && sx1 > minX && sx0 < maxX;
      expect(crosses).toBe(false);
    } else if (Math.abs(a.x - b.x) < 1e-5) {
      const x = a.x;
      const sy0 = Math.min(a.y, b.y);
      const sy1 = Math.max(a.y, b.y);
      const crosses = x > minX && x < maxX && sy1 > minY && sy0 < maxY;
      expect(crosses).toBe(false);
    }
  }
}

describe('routeConnector', () => {
  it('routes straight connectors as [begin, end]', () => {
    const pts = routeConnector({ x: 1, y: 2 }, { x: 5, y: 6 }, { style: 'straight' });
    expect(pts).toEqual([
      { x: 1, y: 2 },
      { x: 5, y: 6 },
    ]);
  });

  it('routes curved connectors as 4 cubic-bezier control waypoints', () => {
    const pts = routeConnector(
      { x: 1, y: 2 },
      { x: 5, y: 4 },
      { style: 'curved', beginDir: { x: 1, y: 0 }, endDir: { x: -1, y: 0 } },
    );
    expect(pts).toHaveLength(4);
    expect(pts[0]).toEqual({ x: 1, y: 2 });
    expect(pts[3]).toEqual({ x: 5, y: 4 });
    expect(pts[1].x).toBeGreaterThan(1);
    expect(pts[1].y).toBeCloseTo(2, 6);
    expect(pts[2].x).toBeLessThan(5);
    expect(pts[2].y).toBeCloseTo(4, 6);
  });

  it('routes unobstructed orthogonal connectors cleanly and simplifies collinear points', () => {
    const aligned = routeConnector({ x: 0, y: 2 }, { x: 5, y: 2 }, { style: 'orthogonal' });
    expect(aligned).toEqual([
      { x: 0, y: 2 },
      { x: 5, y: 2 },
    ]);

    const diag = routeConnector({ x: 0, y: 0 }, { x: 4, y: 3 }, { style: 'orthogonal' });
    expect(diag[0]).toEqual({ x: 0, y: 0 });
    expect(diag[diag.length - 1]).toEqual({ x: 4, y: 3 });
    assertAllSegmentsOrthogonal(diag);
    expect(diag.length).toBeLessThanOrEqual(4);
  });

  it('routes orthogonal connectors around blocking obstacles with padding using A*', () => {
    const blocker: Rect2D = { x: 2, y: 1, width: 2, height: 2 };
    const pts = routeConnector({ x: 0, y: 2 }, { x: 6, y: 2 }, {
      style: 'orthogonal',
      obstacles: [blocker],
      padding: 0.25,
    });

    expect(pts[0]).toEqual({ x: 0, y: 2 });
    expect(pts[pts.length - 1]).toEqual({ x: 6, y: 2 });
    assertAllSegmentsOrthogonal(pts);
    assertPathAvoidsRect(pts, blocker);
    // Ensure it also respects the 0.25in padded rect interior
    assertPathAvoidsRect(pts, { x: 1.75, y: 0.75, width: 2.5, height: 2.5 });
    expect(pts.length).toBeGreaterThanOrEqual(4);
  });

  it('routes around multiple staggered obstacles forming a maze', () => {
    const obstacles: Rect2D[] = [
      { x: 2, y: 0, width: 1, height: 4 },
      { x: 4.5, y: 2, width: 1, height: 4 },
    ];
    const pts = routeConnector({ x: 0, y: 2 }, { x: 8, y: 4 }, {
      style: 'orthogonal',
      obstacles,
      padding: 0.25,
    });

    expect(pts[0]).toEqual({ x: 0, y: 2 });
    expect(pts[pts.length - 1]).toEqual({ x: 8, y: 4 });
    assertAllSegmentsOrthogonal(pts);
    for (const obs of obstacles) {
      assertPathAvoidsRect(pts, obs);
    }
  });

  it('respects beginDir and endDir hints when choosing orthogonal exit/entry sides', () => {
    const pts = routeConnector(
      { x: 1, y: 1 },
      { x: 5, y: 3 },
      {
        style: 'orthogonal',
        beginDir: { x: 0, y: 1 },  // leave straight UP
        endDir: { x: 1, y: 0 },    // enter from the RIGHT
      },
    );

    assertAllSegmentsOrthogonal(pts);
    // First segment leaves upward
    expect(pts[1].y).toBeGreaterThan(pts[0].y);
    // Last segment approaches from the right
    expect(pts[pts.length - 2].x).toBeGreaterThan(pts[pts.length - 1].x);
  });
});

describe('detectLineJumps', () => {
  it('detects orthogonal crossings and skips segment endpoints', () => {
    const target: Point2D[] = [
      { x: 0, y: 2 },
      { x: 6, y: 2 },
    ];
    const otherPaths: Point2D[][] = [
      [
        { x: 2, y: 0 },
        { x: 2, y: 4 },
      ], // crosses at (2, 2)
      [
        { x: 4, y: 0 },
        { x: 4, y: 5 },
      ], // crosses at (4, 2)
      [
        { x: 0, y: 0 },
        { x: 0, y: 4 },
      ], // touches endpoint (0, 2) -> skip
      [
        { x: 3, y: 2 },
        { x: 3, y: 5 },
      ], // T-junction at other's endpoint (3, 2) -> skip
    ];

    const jumps = detectLineJumps(target, otherPaths, 0.08);
    expect(jumps).toHaveLength(2);
    expect(jumps[0]).toEqual({
      segmentIndex: 0,
      point: { x: 2, y: 2 },
      orientation: 'horizontal',
      radius: 0.08,
    });
    expect(jumps[1]).toEqual({
      segmentIndex: 0,
      point: { x: 4, y: 2 },
      orientation: 'horizontal',
      radius: 0.08,
    });
  });

  it('detects vertical target segments crossing horizontal lines', () => {
    const target: Point2D[] = [
      { x: 3, y: 0 },
      { x: 3, y: 6 },
    ];
    const jumps = detectLineJumps(
      target,
      [
        [
          { x: 1, y: 4 },
          { x: 5, y: 4 },
        ],
      ],
      0.1,
    );
    expect(jumps).toHaveLength(1);
    expect(jumps[0].orientation).toBe('vertical');
    expect(jumps[0].point).toEqual({ x: 3, y: 4 });
  });

  it('detects diagonal-diagonal, diagonal-orthogonal, and horizontal-diagonal intersections', () => {
    const diagTarget: Point2D[] = [
      { x: 0, y: 0 },
      { x: 4, y: 4 },
    ];
    const jumps = detectLineJumps(
      diagTarget,
      [
        [
          { x: 0, y: 4 },
          { x: 4, y: 0 },
        ], // crosses at (2, 2)
        [
          { x: 1, y: 0 },
          { x: 1, y: 4 },
        ], // crosses at (1, 1)
        [
          { x: 0, y: 3 },
          { x: 6, y: 3 },
        ], // crosses at (3, 3)
      ],
      0.08,
    );

    expect(jumps).toHaveLength(3);
    // Ordered along travel direction (0,0) -> (4,4)
    expect(jumps.map((j) => j.orientation)).toEqual(['diagonal', 'diagonal', 'diagonal']);
    expect(jumps[0].point.x).toBeCloseTo(1, 6);
    expect(jumps[0].point.y).toBeCloseTo(1, 6);
    expect(jumps[1].point.x).toBeCloseTo(2, 6);
    expect(jumps[1].point.y).toBeCloseTo(2, 6);
    expect(jumps[2].point.x).toBeCloseTo(3, 6);
    expect(jumps[2].point.y).toBeCloseTo(3, 6);

    const horizTarget: Point2D[] = [
      { x: 0, y: 2 },
      { x: 6, y: 2 },
    ];
    const horizJumps = detectLineJumps(
      horizTarget,
      [
        [
          { x: 1, y: 0 },
          { x: 5, y: 4 },
        ],
      ],
      0.08,
    );
    expect(horizJumps).toHaveLength(1);
    expect(horizJumps[0].orientation).toBe('horizontal');
    expect(horizJumps[0].point.x).toBeCloseTo(3, 6);
    expect(horizJumps[0].point.y).toBeCloseTo(2, 6);
  });

  it('skips collinear overlaps, near-endpoint crossings, and deduplicates coincident crossings', () => {
    const target: Point2D[] = [
      { x: 0, y: 0 },
      { x: 4, y: 4 },
    ];
    const jumps = detectLineJumps(
      target,
      [
        // Collinear overlapping diagonal
        [
          { x: 1, y: 1 },
          { x: 5, y: 5 },
        ],
        // Parallel offset diagonal
        [
          { x: 0, y: 1 },
          { x: 4, y: 5 },
        ],
        // Near-endpoint crossing (0.01 in from start, radius=0.08 -> endpointTol=0.02)
        [
          { x: 0.01, y: -1 },
          { x: 0.01, y: 1 },
        ],
        // Two other segments crossing target at the exact same point (2, 2)
        [
          { x: 0, y: 4 },
          { x: 4, y: 0 },
        ],
        [
          { x: 2, y: 0 },
          { x: 2, y: 4 },
        ],
      ],
      0.08,
    );

    expect(jumps).toHaveLength(1);
    expect(jumps[0].point.x).toBeCloseTo(2, 6);
    expect(jumps[0].point.y).toBeCloseTo(2, 6);
  });
});

describe('buildRoutedConnectorSvgPath', () => {
  it('builds cubic bezier SVG path for curved style', () => {
    const d = buildRoutedConnectorSvgPath(
      [
        { x: 0, y: 0 },
        { x: 1, y: 0 },
        { x: 2, y: 2 },
        { x: 3, y: 2 },
      ],
      { style: 'curved' },
    );
    expect(d).toBe('M 0 0 C 1 0 2 2 3 2');
  });

  it('builds orthogonal path with rounded corners (Q commands)', () => {
    const d = buildRoutedConnectorSvgPath(
      [
        { x: 0, y: 0 },
        { x: 2, y: 0 },
        { x: 2, y: 2 },
      ],
      { style: 'orthogonal', cornerRadius: 0.2 },
    );
    expect(d).toContain('M 0 0');
    expect(d).toContain('L 1.8 0');
    expect(d).toContain('Q 2 0 2 0.2');
    expect(d).toContain('L 2 2');
  });

  it('builds line jump arcs (A commands) and gaps (M breaks) with mapPoint Y-flip', () => {
    const pts: Point2D[] = [
      { x: 0, y: 2 },
      { x: 4, y: 2 },
    ];
    const jumps = detectLineJumps(
      pts,
      [
        [
          { x: 2, y: 0 },
          { x: 2, y: 4 },
        ],
      ],
      0.1,
    );

    const arcPath = buildRoutedConnectorSvgPath(pts, {
      style: 'orthogonal',
      jumps,
      jumpStyle: 'arc',
      mapPoint: (p) => ({ x: p.x * 100, y: (10 - p.y) * 100 }),
    });
    expect(arcPath).toContain('M 0 800');
    expect(arcPath).toContain('L 190 800');
    expect(arcPath).toContain('A 10 10 0 0 1 210 800');
    expect(arcPath).toContain('L 400 800');

    const gapPath = buildRoutedConnectorSvgPath(pts, {
      style: 'orthogonal',
      jumps,
      jumpStyle: 'gap',
    });
    expect(gapPath).toBe('M 0 2 L 1.9 2 M 2.1 2 L 4 2');
  });

  it('handles empty and single-point arrays gracefully', () => {
    expect(buildRoutedConnectorSvgPath([])).toBe('');
    expect(buildRoutedConnectorSvgPath([{ x: 1, y: 2 }])).toBe('M 1 2');
  });

  it('builds diagonal line jump arcs curving consistently upward under Y-flip', () => {
    const forwardPts: Point2D[] = [
      { x: 0, y: 0 },
      { x: 4, y: 4 },
    ];
    const reversePts: Point2D[] = [
      { x: 4, y: 4 },
      { x: 0, y: 0 },
    ];
    const other: Point2D[][] = [
      [
        { x: 0, y: 4 },
        { x: 4, y: 0 },
      ],
    ];
    const mapPoint = (p: Point2D): Point2D => ({ x: p.x * 100, y: (10 - p.y) * 100 });

    const fwdJumps = detectLineJumps(forwardPts, other, 0.1);
    const revJumps = detectLineJumps(reversePts, other, 0.1);

    const fwdPath = buildRoutedConnectorSvgPath(forwardPts, {
      style: 'straight',
      jumps: fwdJumps,
      jumpStyle: 'arc',
      mapPoint,
    });
    const revPath = buildRoutedConnectorSvgPath(reversePts, {
      style: 'straight',
      jumps: revJumps,
      jumpStyle: 'arc',
      mapPoint,
    });

    // Forward goes bottom-left -> top-right arching up-left (CW -> sweep=1)
    expect(fwdPath).toContain('A 10 10 0 0 1 207.0711 792.9289');
    // Reverse goes top-right -> bottom-left arching up-left (CCW -> sweep=0)
    expect(revPath).toContain('A 10 10 0 0 0 192.9289 807.0711');
  });

  it('supports rounded corners on non-orthogonal straight polylines with 3+ points', () => {
    const d = buildRoutedConnectorSvgPath(
      [
        { x: 0, y: 0 },
        { x: 2, y: 2 },
        { x: 4, y: 0 },
      ],
      { style: 'straight', cornerRadius: 0.2 },
    );
    expect(d).toContain('M 0 0');
    expect(d).toContain('Q 2 2');
    expect(d).toContain('L 4 0');
  });
});

describe('adjustOrthogonalSegment', () => {
  it('slides an interior vertical or horizontal segment without moving endpoints', () => {
    const zHorizFirst: Point2D[] = [
      { x: 0, y: 0 },
      { x: 2, y: 0 },
      { x: 2, y: 4 },
      { x: 6, y: 4 },
    ];
    const movedVert = adjustOrthogonalSegment(zHorizFirst, 1, 4.5);
    expect(movedVert).toEqual([
      { x: 0, y: 0 },
      { x: 4.5, y: 0 },
      { x: 4.5, y: 4 },
      { x: 6, y: 4 },
    ]);
    assertAllSegmentsOrthogonal(movedVert);

    const zVertFirst: Point2D[] = [
      { x: 0, y: 0 },
      { x: 0, y: 2 },
      { x: 5, y: 2 },
      { x: 5, y: 6 },
    ];
    const movedHoriz = adjustOrthogonalSegment(zVertFirst, 1, 4);
    expect(movedHoriz).toEqual([
      { x: 0, y: 0 },
      { x: 0, y: 4 },
      { x: 5, y: 4 },
      { x: 5, y: 6 },
    ]);
    assertAllSegmentsOrthogonal(movedHoriz);
  });

  it('inserts a dogleg stub when adjusting the first segment to preserve begin', () => {
    const lPath: Point2D[] = [
      { x: 0, y: 0 },
      { x: 4, y: 0 },
      { x: 4, y: 5 },
    ];
    const shifted = adjustOrthogonalSegment(lPath, 0, 2);
    expect(shifted).toEqual([
      { x: 0, y: 0 },
      { x: 0, y: 2 },
      { x: 4, y: 2 },
      { x: 4, y: 5 },
    ]);
    assertAllSegmentsOrthogonal(shifted);

    // Dragging flush with end simplifies redundant collinear points cleanly
    const collapsed = adjustOrthogonalSegment(lPath, 0, 5);
    expect(collapsed).toEqual([
      { x: 0, y: 0 },
      { x: 0, y: 5 },
      { x: 4, y: 5 },
    ]);
    assertAllSegmentsOrthogonal(collapsed);
  });

  it('inserts a dogleg stub when adjusting the last segment to preserve end', () => {
    const lPath: Point2D[] = [
      { x: 0, y: 0 },
      { x: 0, y: 4 },
      { x: 5, y: 4 },
    ];
    const shifted = adjustOrthogonalSegment(lPath, 1, 2.5);
    expect(shifted).toEqual([
      { x: 0, y: 0 },
      { x: 0, y: 2.5 },
      { x: 5, y: 2.5 },
      { x: 5, y: 4 },
    ]);
    assertAllSegmentsOrthogonal(shifted);
  });

  it('splits a 2-point straight orthogonal segment into a 4-point Z-path', () => {
    const horiz = adjustOrthogonalSegment(
      [
        { x: 1, y: 2 },
        { x: 6, y: 2 },
      ],
      0,
      4,
    );
    expect(horiz).toEqual([
      { x: 1, y: 2 },
      { x: 1, y: 4 },
      { x: 6, y: 4 },
      { x: 6, y: 2 },
    ]);
    assertAllSegmentsOrthogonal(horiz);

    const vert = adjustOrthogonalSegment(
      [
        { x: 2, y: 1 },
        { x: 2, y: 6 },
      ],
      0,
      5,
    );
    expect(vert).toEqual([
      { x: 2, y: 1 },
      { x: 5, y: 1 },
      { x: 5, y: 6 },
      { x: 2, y: 6 },
    ]);
    assertAllSegmentsOrthogonal(vert);

    // Dragging back onto the original axis collapses back to 2 points
    const same = adjustOrthogonalSegment(
      [
        { x: 1, y: 2 },
        { x: 6, y: 2 },
      ],
      0,
      2,
    );
    expect(same).toEqual([
      { x: 1, y: 2 },
      { x: 6, y: 2 },
    ]);
  });

  it('returns cloned waypoints on invalid indices or non-finite coords', () => {
    const pts: Point2D[] = [
      { x: 0, y: 0 },
      { x: 4, y: 0 },
    ];
    expect(adjustOrthogonalSegment(pts, -1, 2)).toEqual(pts);
    expect(adjustOrthogonalSegment(pts, 1, 2)).toEqual(pts);
    expect(adjustOrthogonalSegment(pts, 0, Number.NaN)).toEqual(pts);
  });
});

describe('reanchorOrthogonalWaypoints', () => {
  it('handles fewer than 2 points and 2-point connectors', () => {
    expect(reanchorOrthogonalWaypoints([], { x: 1, y: 1 }, { x: 4, y: 3 })).toEqual([
      { x: 1, y: 1 },
      { x: 4, y: 3 },
    ]);

    expect(
      reanchorOrthogonalWaypoints(
        [
          { x: 0, y: 0 },
          { x: 4, y: 0 },
        ],
        { x: 1, y: 2 },
        { x: 5, y: 2 },
      ),
    ).toEqual([
      { x: 1, y: 2 },
      { x: 5, y: 2 },
    ]);

    const zFrom2 = reanchorOrthogonalWaypoints(
      [
        { x: 0, y: 0 },
        { x: 4, y: 0 },
      ],
      { x: 0, y: 1 },
      { x: 6, y: 5 },
    );
    expect(zFrom2).toEqual([
      { x: 0, y: 1 },
      { x: 3, y: 1 },
      { x: 3, y: 5 },
      { x: 6, y: 5 },
    ]);
    assertAllSegmentsOrthogonal(zFrom2);
  });

  it('tracks L-path corners cleanly when endpoints move', () => {
    const lHoriz = reanchorOrthogonalWaypoints(
      [
        { x: 0, y: 0 },
        { x: 4, y: 0 },
        { x: 4, y: 3 },
      ],
      { x: 1, y: 1 },
      { x: 6, y: 5 },
    );
    expect(lHoriz).toEqual([
      { x: 1, y: 1 },
      { x: 6, y: 1 },
      { x: 6, y: 5 },
    ]);
    assertAllSegmentsOrthogonal(lHoriz);

    const lVert = reanchorOrthogonalWaypoints(
      [
        { x: 0, y: 0 },
        { x: 0, y: 3 },
        { x: 4, y: 3 },
      ],
      { x: 1, y: 1 },
      { x: 6, y: 5 },
    );
    expect(lVert).toEqual([
      { x: 1, y: 1 },
      { x: 1, y: 5 },
      { x: 6, y: 5 },
    ]);
    assertAllSegmentsOrthogonal(lVert);
  });

  it('preserves manual interior bends when re-anchoring multi-bend orthogonal paths', () => {
    const manualZ: Point2D[] = [
      { x: 0, y: 0 },
      { x: 3.5, y: 0 },
      { x: 3.5, y: 4 },
      { x: 6, y: 4 },
    ];
    const reanchored = reanchorOrthogonalWaypoints(manualZ, { x: 0, y: 1 }, { x: 8, y: 5 });
    expect(reanchored).toEqual([
      { x: 0, y: 1 },
      { x: 3.5, y: 1 },
      { x: 3.5, y: 5 },
      { x: 8, y: 5 },
    ]);
    assertAllSegmentsOrthogonal(reanchored);

    const manual5: Point2D[] = [
      { x: 0, y: 0 },
      { x: 2, y: 0 },
      { x: 2, y: 5 },
      { x: 5, y: 5 },
      { x: 5, y: 2 },
    ];
    const reanchored5 = reanchorOrthogonalWaypoints(manual5, { x: -1, y: 1 }, { x: 6, y: 2 });
    expect(reanchored5).toEqual([
      { x: -1, y: 1 },
      { x: 2, y: 1 },
      { x: 2, y: 5 },
      { x: 6, y: 5 },
      { x: 6, y: 2 },
    ]);
    assertAllSegmentsOrthogonal(reanchored5);
  });
});

describe('serializeStoredWaypoints / parseStoredWaypoints', () => {
  it('round-trips waypoints rounded cleanly to 4 decimal places', () => {
    const pts: Point2D[] = [
      { x: 1.23456, y: -0 },
      { x: 2, y: 3.5 },
      { x: 4.12344, y: -2.00001 },
    ];
    const raw = serializeStoredWaypoints(pts);
    expect(raw).toBe('1.2346,0;2,3.5;4.1234,-2');
    expect(parseStoredWaypoints(raw)).toEqual([
      { x: 1.2346, y: 0 },
      { x: 2, y: 3.5 },
      { x: 4.1234, y: -2 },
    ]);
  });

  it('rejects missing, malformed, non-finite, and single-point strings', () => {
    expect(parseStoredWaypoints(undefined)).toBeNull();
    expect(parseStoredWaypoints('')).toBeNull();
    expect(parseStoredWaypoints('   ')).toBeNull();
    expect(parseStoredWaypoints('1,2')).toBeNull();
    expect(parseStoredWaypoints('1,2;3')).toBeNull();
    expect(parseStoredWaypoints('1,2;3,4,5')).toBeNull();
    expect(parseStoredWaypoints('1,2;,4')).toBeNull();
    expect(parseStoredWaypoints('1,2;NaN,4')).toBeNull();
    expect(parseStoredWaypoints('1,2;Infinity,4')).toBeNull();
    expect(parseStoredWaypoints('1,2;abc,4')).toBeNull();
    expect(parseStoredWaypoints('1,2;;3,4')).toBeNull();
  });
});
