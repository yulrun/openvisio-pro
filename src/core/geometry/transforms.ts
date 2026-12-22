import { SCREEN_DPI } from '@/core/units/units';
import { resolveShapeCell } from '@/core/shapesheet/inheritance';
import type { VCell, VDocument, VShape } from '@/types/visio';

/** 2D point in Visio inches (Y-up) or transformed coordinate space. */
export interface Point2D {
  x: number;
  y: number;
}

/** Axis-aligned 2D bounding rectangle. */
export interface Rect2D {
  x: number;
  y: number;
  width: number;
  height: number;
}

/**
 * Standard 2D affine matrix:
 * [ a c e ]   [ x ]   [ a*x + c*y + e ]
 * [ b d f ] * [ y ] = [ b*x + d*y + f ]
 * [ 0 0 1 ]   [ 1 ]   [       1       ]
 */
export interface Matrix2D {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

/** Resolved Visio shape transform cells in internal base units (IN, RAD). */
export interface ShapeTransformParams {
  pinX: number;
  pinY: number;
  width: number;
  height: number;
  locPinX: number;
  locPinY: number;
  angle: number;
  flipX: boolean;
  flipY: boolean;
}

/** Identity 2D affine transform matrix. */
export const IDENTITY_MATRIX: Matrix2D = {
  a: 1,
  b: 0,
  c: 0,
  d: 1,
  e: 0,
  f: 0,
};

const SINGULAR_EPSILON = 1e-12;

/** Create a translation matrix moving by `(tx, ty)`. */
export function translateMatrix(tx: number, ty: number): Matrix2D {
  return { a: 1, b: 0, c: 0, d: 1, e: tx, f: ty };
}

/** Create a counter-clockwise rotation matrix for `angleRad` radians (Y-up space). */
export function rotateMatrix(angleRad: number): Matrix2D {
  const cos = Math.cos(angleRad);
  const sin = Math.sin(angleRad);
  return { a: cos, b: sin, c: -sin, d: cos, e: 0, f: 0 };
}

/** Create a scaling matrix with factors `(sx, sy)`. */
export function scaleMatrix(sx: number, sy: number): Matrix2D {
  return { a: sx, b: 0, c: 0, d: sy, e: 0, f: 0 };
}

/** Multiply two 2D affine matrices (`m1 * m2`, applying `m2` first then `m1`). */
export function multiplyMatrix(m1: Matrix2D, m2: Matrix2D): Matrix2D {
  return {
    a: m1.a * m2.a + m1.c * m2.b,
    b: m1.b * m2.a + m1.d * m2.b,
    c: m1.a * m2.c + m1.c * m2.d,
    d: m1.b * m2.c + m1.d * m2.d,
    e: m1.a * m2.e + m1.c * m2.f + m1.e,
    f: m1.b * m2.e + m1.d * m2.f + m1.f,
  };
}

/** Invert a 2D affine matrix, returning `null` if singular or non-finite. */
export function invertMatrix(m: Matrix2D): Matrix2D | null {
  const det = m.a * m.d - m.b * m.c;
  if (!Number.isFinite(det) || Math.abs(det) < SINGULAR_EPSILON) {
    return null;
  }
  const invDet = 1 / det;
  const a = m.d * invDet;
  const b = -m.b * invDet;
  const c = -m.c * invDet;
  const d = m.a * invDet;
  return {
    a,
    b,
    c,
    d,
    e: -(a * m.e + c * m.f),
    f: -(b * m.e + d * m.f),
  };
}

/** Apply a 2D affine matrix to a point. */
export function applyMatrix(m: Matrix2D, pt: Point2D): Point2D {
  return {
    x: m.a * pt.x + m.c * pt.y + m.e,
    y: m.b * pt.x + m.d * pt.y + m.f,
  };
}

function getCellForTransform(shape: VShape, name: string, doc?: VDocument): VCell | undefined {
  if (doc) {
    return resolveShapeCell(doc, shape, name)?.cell;
  }
  return shape.sheet.cells[name];
}

function getNonDefaultCellForTransform(shape: VShape, name: string, doc?: VDocument): VCell | undefined {
  if (doc) {
    const resolved = resolveShapeCell(doc, shape, name);
    return resolved && resolved.origin !== 'default' ? resolved.cell : undefined;
  }
  return shape.sheet.cells[name];
}

function readNumericCell(cell: VCell | undefined, fallback: number): number {
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }
  return fallback;
}

function readBooleanCell(cell: VCell | undefined): boolean {
  if (!cell) return false;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue !== 0;
  }
  const normalized = cell.value?.trim().toLowerCase() ?? '';
  if (normalized === '1' || normalized === 'true') return true;
  if (normalized === '0' || normalized === 'false' || normalized === '') return false;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) && parsed !== 0;
}

/** Extract resolved Visio transform parameters from a shape's ShapeSheet cells (with optional Master/Style inheritance). */
export function getShapeTransformParams(shape: VShape, doc?: VDocument): ShapeTransformParams {
  const width = readNumericCell(getCellForTransform(shape, 'Width', doc), 0);
  const height = readNumericCell(getCellForTransform(shape, 'Height', doc), 0);
  return {
    pinX: readNumericCell(getCellForTransform(shape, 'PinX', doc), 0),
    pinY: readNumericCell(getCellForTransform(shape, 'PinY', doc), 0),
    width,
    height,
    locPinX: readNumericCell(getNonDefaultCellForTransform(shape, 'LocPinX', doc), width * 0.5),
    locPinY: readNumericCell(getNonDefaultCellForTransform(shape, 'LocPinY', doc), height * 0.5),
    angle: readNumericCell(getCellForTransform(shape, 'Angle', doc), 0),
    flipX: readBooleanCell(getCellForTransform(shape, 'FlipX', doc)),
    flipY: readBooleanCell(getCellForTransform(shape, 'FlipY', doc)),
  };
}

/**
 * Compute the local-to-parent affine matrix for a Visio shape:
 * `T(pinX, pinY) * R(angle) * S(flipX ? -1 : 1, flipY ? -1 : 1) * T(-locPinX, -locPinY)`.
 */
export function getShapeLocalToParentMatrix(shape: VShape, doc?: VDocument): Matrix2D {
  const { pinX, pinY, locPinX, locPinY, angle, flipX, flipY } = getShapeTransformParams(shape, doc);
  const tNegLocPin = translateMatrix(-locPinX, -locPinY);
  const sFlip = scaleMatrix(flipX ? -1 : 1, flipY ? -1 : 1);
  const rAngle = rotateMatrix(angle);
  const tPin = translateMatrix(pinX, pinY);

  return multiplyMatrix(tPin, multiplyMatrix(rAngle, multiplyMatrix(sFlip, tNegLocPin)));
}

/**
 * Compute the composite local-to-page matrix for a shape chain ordered
 * outermost ancestor group first and target shape last.
 */
export function getShapeLocalToPageMatrix(shapeChain: readonly VShape[], doc?: VDocument): Matrix2D {
  let acc: Matrix2D = IDENTITY_MATRIX;
  for (const shape of shapeChain) {
    acc = multiplyMatrix(acc, getShapeLocalToParentMatrix(shape, doc));
  }
  return acc;
}

/** Transform a point from the target shape's local inches to Visio page inches. */
export function shapeLocalToPage(pt: Point2D, shapeChain: readonly VShape[], doc?: VDocument): Point2D {
  return applyMatrix(getShapeLocalToPageMatrix(shapeChain, doc), pt);
}

/** Transform a point from Visio page inches to the target shape's local inches. */
export function pageToShapeLocal(pt: Point2D, shapeChain: readonly VShape[], doc?: VDocument): Point2D | null {
  const inverse = invertMatrix(getShapeLocalToPageMatrix(shapeChain, doc));
  return inverse ? applyMatrix(inverse, pt) : null;
}

/** Compute the axis-aligned bounding box of the target shape in Visio page inches. */
export function getShapeBoundingBoxInPage(shapeChain: readonly VShape[], doc?: VDocument): Rect2D {
  if (shapeChain.length === 0) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }
  const target = shapeChain[shapeChain.length - 1];
  const { width, height } = getShapeTransformParams(target, doc);
  const matrix = getShapeLocalToPageMatrix(shapeChain, doc);

  const corners: Point2D[] = [
    applyMatrix(matrix, { x: 0, y: 0 }),
    applyMatrix(matrix, { x: width, y: 0 }),
    applyMatrix(matrix, { x: width, y: height }),
    applyMatrix(matrix, { x: 0, y: height }),
  ];

  let minX = corners[0].x;
  let maxX = corners[0].x;
  let minY = corners[0].y;
  let maxY = corners[0].y;

  for (let i = 1; i < corners.length; i += 1) {
    const c = corners[i];
    if (c.x < minX) minX = c.x;
    if (c.x > maxX) maxX = c.x;
    if (c.y < minY) minY = c.y;
    if (c.y > maxY) maxY = c.y;
  }

  return {
    x: minX,
    y: minY,
    width: maxX - minX,
    height: maxY - minY,
  };
}

function formatMatrixNumber(value: number): string {
  if (!Number.isFinite(value) || Math.abs(value) < 1e-10) {
    return '0';
  }
  const rounded = Number(value.toFixed(6));
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

/**
 * Convert a Visio local-to-page matrix (inches, Y-up) into an SVG `matrix(a,b,c,d,e,f)`
 * transform mapping directly into screen pixels (top-left origin, Y-down).
 */
export function visioMatrixToSvgTransform(
  m: Matrix2D,
  pageHeightInches: number,
  zoom = 1,
): string {
  const s = SCREEN_DPI * zoom;
  const a = s * m.a;
  const b = -s * m.b;
  const c = s * m.c;
  const d = -s * m.d;
  const e = s * m.e;
  const f = s * (pageHeightInches - m.f);

  return `matrix(${formatMatrixNumber(a)},${formatMatrixNumber(b)},${formatMatrixNumber(c)},${formatMatrixNumber(d)},${formatMatrixNumber(e)},${formatMatrixNumber(f)})`;
}

/**
 * Recursively find the ancestor chain `[ancestor..., target]` for a shape ID,
 * returning `null` if the shape is not found.
 */
export function findShapeChain(
  shapes: readonly VShape[],
  targetShapeId: number,
): VShape[] | null {
  for (const shape of shapes) {
    if (shape.id === targetShapeId) {
      return [shape];
    }
    if (shape.shapes.length > 0) {
      const subChain = findShapeChain(shape.shapes, targetShapeId);
      if (subChain) {
        return [shape, ...subChain];
      }
    }
  }
  return null;
}
