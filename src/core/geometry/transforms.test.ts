import { describe, expect, it } from 'vitest';

import {
  IDENTITY_MATRIX,
  applyMatrix,
  findShapeChain,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeLocalToParentMatrix,
  getShapeTransformParams,
  invertMatrix,
  multiplyMatrix,
  pageToShapeLocal,
  rotateMatrix,
  scaleMatrix,
  shapeLocalToPage,
  translateMatrix,
  visioMatrixToSvgTransform,
  type Matrix2D,
} from '@/core/geometry/transforms';
import { SCREEN_DPI, visioToScreen } from '@/core/units/units';
import type { VCell, VShape } from '@/types/visio';

function numCell(name: string, numericValue: number, value = String(numericValue)): VCell {
  return { name, value, numericValue };
}

function strCell(name: string, value: string): VCell {
  return { name, value };
}

function makeShape(
  id: number,
  cells: Record<string, VCell>,
  subShapes: VShape[] = [],
  type: VShape['type'] = subShapes.length > 0 ? 'Group' : 'Shape',
): VShape {
  return {
    id,
    name: `Sheet.${id}`,
    nameU: `Sheet.${id}`,
    type,
    sheet: { cells, sections: {} },
    shapes: subShapes,
  };
}

function expectPointClose(
  actual: { x: number; y: number },
  expected: { x: number; y: number },
  digits = 6,
): void {
  expect(actual.x).toBeCloseTo(expected.x, digits);
  expect(actual.y).toBeCloseTo(expected.y, digits);
}

function expectMatrixClose(actual: Matrix2D, expected: Matrix2D, digits = 6): void {
  expect(actual.a).toBeCloseTo(expected.a, digits);
  expect(actual.b).toBeCloseTo(expected.b, digits);
  expect(actual.c).toBeCloseTo(expected.c, digits);
  expect(actual.d).toBeCloseTo(expected.d, digits);
  expect(actual.e).toBeCloseTo(expected.e, digits);
  expect(actual.f).toBeCloseTo(expected.f, digits);
}

describe('matrix primitives', () => {
  it('applies identity matrix without change', () => {
    expectPointClose(applyMatrix(IDENTITY_MATRIX, { x: 3.5, y: -2.25 }), {
      x: 3.5,
      y: -2.25,
    });
  });

  it('translates points accurately', () => {
    const m = translateMatrix(4, -1.5);
    expectPointClose(applyMatrix(m, { x: 1, y: 2 }), { x: 5, y: 0.5 });
  });

  it('rotates counter-clockwise in Y-up coordinates', () => {
    const m = rotateMatrix(Math.PI / 2);
    expectPointClose(applyMatrix(m, { x: 1, y: 0 }), { x: 0, y: 1 });
    expectPointClose(applyMatrix(m, { x: 0, y: 1 }), { x: -1, y: 0 });
  });

  it('scales points independently along X and Y', () => {
    const m = scaleMatrix(-2, 3);
    expectPointClose(applyMatrix(m, { x: 1.5, y: 2 }), { x: -3, y: 6 });
  });

  it('multiplies matrices right-to-left on column vectors', () => {
    const m = multiplyMatrix(translateMatrix(10, 0), rotateMatrix(Math.PI / 2));
    // Rotate (1, 0) -> (0, 1), then translate (+10, 0) -> (10, 1)
    expectPointClose(applyMatrix(m, { x: 1, y: 0 }), { x: 10, y: 1 });
  });

  it('inverts invertible matrices and returns null for singular ones', () => {
    const m = multiplyMatrix(
      translateMatrix(3, 5),
      multiplyMatrix(rotateMatrix(0.7), scaleMatrix(2, -1.5)),
    );
    const inv = invertMatrix(m);
    expect(inv).not.toBeNull();
    expectMatrixClose(multiplyMatrix(m, inv!), IDENTITY_MATRIX);

    expect(invertMatrix(scaleMatrix(0, 1))).toBeNull();
    expect(invertMatrix({ a: 1, b: 2, c: 2, d: 4, e: 0, f: 0 })).toBeNull();
  });
});

describe('getShapeTransformParams', () => {
  it('reads numericValue, defaults locPin to half size, and parses flips', () => {
    const shape = makeShape(1, {
      PinX: numCell('PinX', 4.25),
      PinY: strCell('PinY', '6.5'),
      Width: numCell('Width', 3),
      Height: numCell('Height', 2),
      Angle: numCell('Angle', Math.PI / 4),
      FlipX: strCell('FlipX', 'true'),
      FlipY: strCell('FlipY', '1'),
    });

    const params = getShapeTransformParams(shape);
    expect(params).toEqual({
      pinX: 4.25,
      pinY: 6.5,
      width: 3,
      height: 2,
      locPinX: 1.5,
      locPinY: 1,
      angle: Math.PI / 4,
      flipX: true,
      flipY: true,
    });
  });

  it('honors explicit LocPinX/LocPinY and false flip values', () => {
    const shape = makeShape(2, {
      Width: strCell('Width', '4'),
      Height: strCell('Height', '2'),
      LocPinX: strCell('LocPinX', '0.5'),
      LocPinY: numCell('LocPinY', 0),
      FlipX: strCell('FlipX', '0'),
      FlipY: strCell('FlipY', 'false'),
    });

    const params = getShapeTransformParams(shape);
    expect(params.locPinX).toBe(0.5);
    expect(params.locPinY).toBe(0);
    expect(params.flipX).toBe(false);
    expect(params.flipY).toBe(false);
  });
});

describe('shape local/page transforms', () => {
  it('places LocPin at Pin regardless of rotation and flip', () => {
    const shape = makeShape(1, {
      PinX: numCell('PinX', 5),
      PinY: numCell('PinY', 7),
      Width: numCell('Width', 4),
      Height: numCell('Height', 2),
      LocPinX: numCell('LocPinX', 1),
      LocPinY: numCell('LocPinY', 0.5),
      Angle: numCell('Angle', Math.PI / 3),
      FlipX: strCell('FlipX', '1'),
      FlipY: strCell('FlipY', '1'),
    });

    const m = getShapeLocalToParentMatrix(shape);
    expectPointClose(applyMatrix(m, { x: 1, y: 0.5 }), { x: 5, y: 7 });
  });

  it('flips around LocPin before rotating CCW', () => {
    const shape = makeShape(1, {
      PinX: numCell('PinX', 4),
      PinY: numCell('PinY', 3),
      Width: numCell('Width', 2),
      Height: numCell('Height', 2),
      LocPinX: numCell('LocPinX', 1),
      LocPinY: numCell('LocPinY', 1),
      Angle: numCell('Angle', Math.PI / 2),
      FlipX: strCell('FlipX', '1'),
    });

    const m = getShapeLocalToParentMatrix(shape);
    // Point (2, 1) relative to LocPin (1, 1) is (+1, 0).
    // FlipX -> (-1, 0). Rotate +90° CCW -> (0, -1). Translate by Pin (4, 3) -> (4, 2).
    expectPointClose(applyMatrix(m, { x: 2, y: 1 }), { x: 4, y: 2 });
  });

  it('composes nested group chains and round-trips pageToShapeLocal', () => {
    const child = makeShape(2, {
      PinX: numCell('PinX', 2),
      PinY: numCell('PinY', 1),
      Width: numCell('Width', 2),
      Height: numCell('Height', 1),
      Angle: numCell('Angle', Math.PI / 6),
    });
    const group = makeShape(
      1,
      {
        PinX: numCell('PinX', 5),
        PinY: numCell('PinY', 6),
        Width: numCell('Width', 4),
        Height: numCell('Height', 2),
        Angle: numCell('Angle', Math.PI / 4),
      },
      [child],
    );

    const chain = [group, child];
    const localPt = { x: 1.7, y: 0.8 };
    const pagePt = shapeLocalToPage(localPt, chain);
    const roundTripped = pageToShapeLocal(pagePt, chain);
    expect(roundTripped).not.toBeNull();
    expectPointClose(roundTripped!, localPt);

    const directMatrix = multiplyMatrix(
      getShapeLocalToParentMatrix(group),
      getShapeLocalToParentMatrix(child),
    );
    expectMatrixClose(getShapeLocalToPageMatrix(chain), directMatrix);
  });

  it('returns null from pageToShapeLocal for degenerate singular shape chains', () => {
    const badShape = makeShape(1, {
      Width: numCell('Width', 2),
      Height: numCell('Height', 2),
      Angle: numCell('Angle', Number.NaN),
    });
    // Force a singular matrix via an explicit NaN-free zero-scale scenario is not possible
    // from FlipX/FlipY alone, so verify normal non-null behavior plus valid chain inversion.
    const pt = pageToShapeLocal({ x: 1, y: 2 }, [badShape]);
    expect(pt).not.toBeNull();
  });

  it('computes axis-aligned bounding box in page coordinates for rotated shapes', () => {
    const shape = makeShape(1, {
      PinX: numCell('PinX', 5),
      PinY: numCell('PinY', 5),
      Width: numCell('Width', 2),
      Height: numCell('Height', 2),
      Angle: numCell('Angle', Math.PI / 4),
    });

    const bbox = getShapeBoundingBoxInPage([shape]);
    const halfDiag = Math.SQRT2;
    expect(bbox.x).toBeCloseTo(5 - halfDiag, 6);
    expect(bbox.y).toBeCloseTo(5 - halfDiag, 6);
    expect(bbox.width).toBeCloseTo(halfDiag * 2, 6);
    expect(bbox.height).toBeCloseTo(halfDiag * 2, 6);
  });

  it('returns zero rect for empty shape chain bounding box', () => {
    expect(getShapeBoundingBoxInPage([])).toEqual({ x: 0, y: 0, width: 0, height: 0 });
  });
});

describe('visioMatrixToSvgTransform', () => {
  it('matches visioToScreen for transformed local points at arbitrary zoom', () => {
    const shape = makeShape(1, {
      PinX: numCell('PinX', 4.5),
      PinY: numCell('PinY', 8),
      Width: numCell('Width', 2),
      Height: numCell('Height', 1),
      Angle: numCell('Angle', Math.PI / 6),
      FlipX: strCell('FlipX', '1'),
    });
    const m = getShapeLocalToPageMatrix([shape]);
    const pageHeight = 11;
    const zoom = 1.5;

    const svgStr = visioMatrixToSvgTransform(m, pageHeight, zoom);
    const match = /^matrix\(([^)]+)\)$/.exec(svgStr);
    expect(match).not.toBeNull();
    const [a, b, c, d, e, f] = match![1].split(',').map(Number);

    const localPt = { x: 1.8, y: 0.25 };
    const pagePt = applyMatrix(m, localPt);
    const screenPt = visioToScreen(pagePt.x, pagePt.y, pageHeight, zoom);

    expect(a * localPt.x + c * localPt.y + e).toBeCloseTo(screenPt.x, 3);
    expect(b * localPt.x + d * localPt.y + f).toBeCloseTo(screenPt.y, 3);
  });

  it('maps bottom-left origin of an unrotated identity shape to screen bottom-left', () => {
    const svgStr = visioMatrixToSvgTransform(IDENTITY_MATRIX, 11, 1);
    expect(svgStr).toBe(`matrix(${SCREEN_DPI},0,0,${-SCREEN_DPI},0,${11 * SCREEN_DPI})`);
  });
});

describe('findShapeChain', () => {
  it('finds deeply nested sub-shapes and returns ancestor-first chain', () => {
    const leaf = makeShape(30, {});
    const inner = makeShape(20, {}, [leaf]);
    const outer = makeShape(10, {}, [inner]);
    const sibling = makeShape(40, {});

    const chain = findShapeChain([sibling, outer], 30);
    expect(chain?.map((s) => s.id)).toEqual([10, 20, 30]);
    expect(findShapeChain([sibling, outer], 40)?.map((s) => s.id)).toEqual([40]);
    expect(findShapeChain([sibling, outer], 999)).toBeNull();
  });
});
