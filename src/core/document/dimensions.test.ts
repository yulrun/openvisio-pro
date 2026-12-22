import { describe, expect, it } from 'vitest';
import { createCell, createDocument, createShape } from '@/core/document/factory';
import { createBuiltinStencils } from '@/core/stencils/builtinStencils';
import { instantiateMaster } from '@/core/stencils/stencilManager';
import type { VRow, VSection, VShape } from '@/types/visio';
import {
  computeDimensionGeometry,
  formatDimensionMeasurement,
  getDimensionKind,
  isDimensionShape,
  readDimensionOffset,
  type DimensionKind,
} from './dimensions';

function makeDimShape(
  kind: DimensionKind,
  opts?: {
    beginX?: number;
    beginY?: number;
    endX?: number;
    endY?: number;
    offset?: number;
    units?: string;
    precision?: string;
    showUnits?: string;
    prefix?: string;
    suffix?: string;
    omitPrefix?: boolean;
  },
): VShape {
  const bx = opts?.beginX ?? 1;
  const by = opts?.beginY ?? 2;
  const ex = opts?.endX ?? 4;
  const ey = opts?.endY ?? 2;

  const propRows: VRow[] = [];
  let propIdx = 1;
  if (opts?.units !== undefined) {
    propRows.push({
      index: propIdx++,
      name: 'Units',
      type: 'Row',
      cells: { Value: createCell('Value', opts.units, { unit: 'STR' }) },
    });
  }
  if (opts?.precision !== undefined) {
    propRows.push({
      index: propIdx++,
      name: 'Precision',
      type: 'Row',
      cells: { Value: createCell('Value', opts.precision, { unit: 'STR' }) },
    });
  }
  if (opts?.showUnits !== undefined) {
    propRows.push({
      index: propIdx++,
      name: 'ShowUnits',
      type: 'Row',
      cells: { Value: createCell('Value', opts.showUnits, { unit: 'BOOL' }) },
    });
  }
  if (!opts?.omitPrefix && opts?.prefix !== undefined) {
    propRows.push({
      index: propIdx++,
      name: 'Prefix',
      type: 'Row',
      cells: { Value: createCell('Value', opts.prefix, { unit: 'STR' }) },
    });
  }
  if (opts?.suffix !== undefined) {
    propRows.push({
      index: propIdx++,
      name: 'Suffix',
      type: 'Row',
      cells: { Value: createCell('Value', opts.suffix, { unit: 'STR' }) },
    });
  }

  const sections: Record<string, VSection> = {
    User: {
      name: 'User',
      cells: {},
      rows: [
        {
          index: 1,
          name: 'visDimension',
          type: 'Row',
          cells: { Value: createCell('Value', '1', { unit: 'BOOL' }) },
        },
        {
          index: 2,
          name: 'DimensionKind',
          type: 'Row',
          cells: { Value: createCell('Value', kind, { unit: 'STR' }) },
        },
      ],
    },
  };

  if (opts?.offset !== undefined) {
    sections.Control = {
      name: 'Control',
      cells: {},
      rows: [
        {
          index: 1,
          name: 'Row_1',
          type: 'Row',
          cells: {
            X: createCell('X', Math.hypot(ex - bx, ey - by) * 0.5, { unit: 'IN' }),
            Y: createCell('Y', opts.offset, { unit: 'IN' }),
          },
        },
      ],
    };
  }

  if (propRows.length > 0) {
    sections.Property = {
      name: 'Property',
      cells: {},
      rows: propRows,
    };
  }

  return createShape({
    id: 10,
    name: `Dim.${kind}`,
    pinX: (bx + ex) * 0.5,
    pinY: (by + ey) * 0.5,
    width: Math.hypot(ex - bx, ey - by),
    height: 0,
    geometry: 'line',
    cells: {
      ObjType: createCell('ObjType', 2, { unit: 'NUM' }),
      BeginX: createCell('BeginX', bx, { unit: 'IN' }),
      BeginY: createCell('BeginY', by, { unit: 'IN' }),
      EndX: createCell('EndX', ex, { unit: 'IN' }),
      EndY: createCell('EndY', ey, { unit: 'IN' }),
    },
    sections,
  });
}

describe('Dimensioning Engine', () => {
  describe('isDimensionShape / getDimensionKind / readDimensionOffset', () => {
    it('detects dimension shapes via User.visDimension or User.DimensionKind', () => {
      const plain = createShape({ id: 1 });
      expect(isDimensionShape(plain)).toBe(false);
      expect(getDimensionKind(plain)).toBeNull();

      const viaMarker = createShape({
        id: 2,
        sections: {
          User: {
            name: 'User',
            cells: {},
            rows: [
              {
                index: 1,
                name: 'visDimension',
                cells: { Value: createCell('Value', 'true', { unit: 'STR' }) },
              },
            ],
          },
        },
      });
      expect(isDimensionShape(viaMarker)).toBe(true);
      expect(getDimensionKind(viaMarker)).toBeNull();

      const viaKindOnly = createShape({
        id: 3,
        sections: {
          User: {
            name: 'User',
            cells: {},
            rows: [
              {
                index: 1,
                name: 'DimensionKind',
                cells: { Value: createCell('Value', 'architectural', { unit: 'STR' }) },
              },
            ],
          },
        },
      });
      expect(isDimensionShape(viaKindOnly)).toBe(true);
      expect(getDimensionKind(viaKindOnly)).toBe('architectural');

      const deletedRow = createShape({
        id: 4,
        sections: {
          User: {
            name: 'User',
            cells: {},
            rows: [
              {
                index: 1,
                name: 'visDimension',
                del: true,
                cells: { Value: createCell('Value', '1', { unit: 'BOOL' }) },
              },
              {
                index: 2,
                name: 'DimensionKind',
                del: true,
                cells: { Value: createCell('Value', 'horizontal', { unit: 'STR' }) },
              },
            ],
          },
        },
      });
      expect(isDimensionShape(deletedRow)).toBe(false);
      expect(getDimensionKind(deletedRow)).toBeNull();
    });

    it('reads dimension offset from Control.Row_1.Y with 0.5 default (preserving 0 and negative)', () => {
      expect(readDimensionOffset(makeDimShape('horizontal'))).toBe(0.5);
      expect(readDimensionOffset(makeDimShape('horizontal', { offset: 1.25 }))).toBe(1.25);
      expect(readDimensionOffset(makeDimShape('horizontal', { offset: 0 }))).toBe(0);
      expect(readDimensionOffset(makeDimShape('horizontal', { offset: -0.75 }))).toBe(-0.75);

      const indexedControl = createShape({
        id: 5,
        sections: {
          Control: {
            name: 'Control',
            cells: {},
            rows: [
              {
                index: 1,
                cells: { Y: createCell('Y', 0.85, { unit: 'IN' }) },
              },
            ],
          },
        },
      });
      expect(readDimensionOffset(indexedControl)).toBe(0.85);
    });
  });

  describe('formatDimensionMeasurement', () => {
    it('formats lengths across in, ft, ft-in, mm, cm, and m units', () => {
      const doc = createDocument();
      const page = doc.pages[0];

      // 18 in span
      const inShape = makeDimShape('horizontal', { beginX: 0, endX: 18, units: 'in', precision: '2' });
      expect(formatDimensionMeasurement(doc, page, inShape)).toBe('18.00 in');

      const ftShape = makeDimShape('horizontal', { beginX: 0, endX: 18, units: 'ft', precision: '2' });
      expect(formatDimensionMeasurement(doc, page, ftShape)).toBe('1.50 ft');

      const ftInShape = makeDimShape('architectural', {
        beginX: 0,
        beginY: 0,
        endX: 18.5,
        endY: 0,
        units: 'ft-in',
        precision: '2',
      });
      expect(formatDimensionMeasurement(doc, page, ftInShape)).toBe('1\' 6.50"');

      // 1 in = 25.4 mm = 2.54 cm = 0.0254 m
      const mmShape = makeDimShape('horizontal', { beginX: 0, endX: 1, units: 'mm', precision: '1' });
      expect(formatDimensionMeasurement(doc, page, mmShape)).toBe('25.4 mm');

      const cmShape = makeDimShape('horizontal', { beginX: 0, endX: 1, units: 'cm', precision: '2' });
      expect(formatDimensionMeasurement(doc, page, cmShape)).toBe('2.54 cm');

      const mShape = makeDimShape('horizontal', { beginX: 0, endX: 100, units: 'm', precision: '2' });
      expect(formatDimensionMeasurement(doc, page, mShape)).toBe('2.54 m');
    });

    it('applies page DrawingScale / PageScale ratio, Prefix, Suffix, and ShowUnits=0', () => {
      const doc = createDocument();
      const page = doc.pages[0];
      page.sheet.cells.PageScale = createCell('PageScale', 0.25, { unit: 'IN' });
      page.sheet.cells.DrawingScale = createCell('DrawingScale', 12, { unit: 'IN' });
      // scaleFactor = 48 (1/4" = 1')

      const scaled = makeDimShape('horizontal', {
        beginX: 0,
        endX: 1,
        units: 'ft-in',
        precision: '0',
      });
      expect(formatDimensionMeasurement(doc, page, scaled)).toBe('4\' 0"');

      const customAffix = makeDimShape('radius', {
        beginX: 0,
        beginY: 0,
        endX: 3,
        endY: 4,
        units: 'in',
        precision: '1',
        showUnits: '0',
        prefix: 'R ',
        suffix: ' TYP',
      });
      page.sheet.cells.PageScale = createCell('PageScale', 1, { unit: 'IN' });
      page.sheet.cells.DrawingScale = createCell('DrawingScale', 1, { unit: 'IN' });
      expect(formatDimensionMeasurement(doc, page, customAffix)).toBe('R 5.0 TYP');

      const diaDefault = makeDimShape('diameter', {
        beginX: 0,
        beginY: 0,
        endX: 2,
        endY: 0,
        units: 'in',
        precision: '2',
        omitPrefix: true,
      });
      expect(formatDimensionMeasurement(doc, page, diaDefault)).toBe('Ø 2.00 in');

      const diaCustom = makeDimShape('diameter', {
        beginX: 0,
        beginY: 0,
        endX: 2,
        endY: 0,
        units: 'in',
        precision: '2',
        prefix: 'D=',
      });
      expect(formatDimensionMeasurement(doc, page, diaCustom)).toBe('D=2.00 in');
    });

    it('formats angle in degrees and datum as (X, Y) coordinates', () => {
      const doc = createDocument();
      const page = doc.pages[0];

      const angleShape = makeDimShape('angle', {
        beginX: 0,
        beginY: 0,
        endX: 1,
        endY: 1,
        precision: '1',
      });
      expect(formatDimensionMeasurement(doc, page, angleShape)).toBe('45.0°');

      const angleNoUnit = makeDimShape('angle', {
        beginX: 0,
        beginY: 0,
        endX: 1,
        endY: 1,
        precision: '0',
        showUnits: 'false',
      });
      expect(formatDimensionMeasurement(doc, page, angleNoUnit)).toBe('45');

      const datumIn = makeDimShape('datum', {
        beginX: 4.25,
        beginY: 6,
        units: 'in',
        precision: '2',
      });
      expect(formatDimensionMeasurement(doc, page, datumIn)).toBe('(4.25, 6.00) in');

      const datumFtIn = makeDimShape('datum', {
        beginX: 12,
        beginY: 30,
        units: 'ft-in',
        precision: '0',
      });
      expect(formatDimensionMeasurement(doc, page, datumFtIn)).toBe('(1\' 0", 2\' 6")');

      expect(
        formatDimensionMeasurement(doc, page, datumIn, { begin: { x: 1, y: 2.5 } }),
      ).toBe('(1.00, 2.50) in');
    });

    it('inherits Property rows from master when instance overrides only one property', () => {
      const doc = createDocument();
      const page = doc.pages[0];
      const dimStencil = createBuiltinStencils().find((s) => s.fileName === 'DIMENG_U.vssx')!;
      const archMaster = dimStencil.masters.find((m) => m.name === 'Architectural Dimension')!;

      const { shape } = instantiateMaster(doc, page, archMaster, { pinX: 4, pinY: 5 });
      // Remove local Units row so it inherits 'ft-in' from master
      shape.sheet.sections.Property.rows = shape.sheet.sections.Property.rows.filter(
        (r) => r.name !== 'Units',
      );
      const label = formatDimensionMeasurement(doc, page, shape, {
        begin: { x: 0, y: 0 },
        end: { x: 15, y: 0 },
      });
      expect(label).toBe('1\' 3.00"');
    });
  });

  describe('computeDimensionGeometry', () => {
    it('computes horizontal dimension with gap, overshoot, and midpoint control handle', () => {
      const doc = createDocument();
      const page = doc.pages[0];
      const shape = makeDimShape('horizontal', {
        beginX: 1,
        beginY: 2,
        endX: 4,
        endY: 2.5,
        offset: 0.5,
      });

      const geom = computeDimensionGeometry(doc, page, shape);
      expect(geom.kind).toBe('horizontal');
      expect(geom.tickStyle).toBe('arrow');
      expect(geom.dimStart).toEqual({ x: 1, y: 2.5 });
      expect(geom.dimEnd).toEqual({ x: 4, y: 2.5 });
      expect(geom.dimensionLine).toEqual({
        from: { x: 1, y: 2.5 },
        to: { x: 4, y: 2.5 },
      });
      expect(geom.extensionLines).toHaveLength(2);
      expect(geom.extensionLines[0].from.y).toBeCloseTo(2.06, 6);
      expect(geom.extensionLines[0].to.y).toBeCloseTo(2.6, 6);
      expect(geom.controlPoint).toEqual({ x: 2.5, y: 2.5 });
      expect(geom.labelAngleDeg).toBe(0);
      expect(geom.labelText).toBe('3.00 in');
    });

    it('computes vertical dimension with upright -90 label angle', () => {
      const doc = createDocument();
      const page = doc.pages[0];
      const shape = makeDimShape('vertical', {
        beginX: 2,
        beginY: 1,
        endX: 2,
        endY: 4.5,
        offset: -0.6,
      });

      const geom = computeDimensionGeometry(doc, page, shape);
      expect(geom.kind).toBe('vertical');
      expect(geom.tickStyle).toBe('arrow');
      expect(geom.dimStart).toEqual({ x: 1.4, y: 1 });
      expect(geom.dimEnd).toEqual({ x: 1.4, y: 4.5 });
      expect(geom.extensionLines[0].from.x).toBeCloseTo(1.94, 6);
      expect(geom.extensionLines[0].to.x).toBeCloseTo(1.3, 6);
      expect(geom.labelAngleDeg).toBe(-90);
      expect(geom.controlPoint).toEqual({ x: 1.4, y: 2.75 });
      expect(geom.labelText).toBe('3.50 in');
    });

    it('computes aligned & architectural dimensions with normal offset and auto-flipped upright angle', () => {
      const doc = createDocument();
      const page = doc.pages[0];

      // Vector pointing down-left (-3, -4) -> atan2 = -126.87 deg -> flipped +180 => +53.13 deg
      const aligned = makeDimShape('aligned', {
        beginX: 5,
        beginY: 6,
        endX: 2,
        endY: 2,
        offset: 0.5,
      });
      const ag = computeDimensionGeometry(doc, page, aligned);
      expect(ag.tickStyle).toBe('arrow');
      expect(ag.labelAngleDeg).toBeGreaterThan(-90);
      expect(ag.labelAngleDeg).toBeLessThanOrEqual(90);
      expect(ag.labelAngleDeg).toBeCloseTo(53.1301, 3);
      expect(ag.labelText).toBe('5.00 in');

      // Normal of (-0.6, -0.8) is (0.8, -0.6)
      expect(ag.dimStart.x).toBeCloseTo(5 + 0.8 * 0.5, 6);
      expect(ag.dimStart.y).toBeCloseTo(6 - 0.6 * 0.5, 6);

      // Architectural uses slash ticks and ft-in default
      const arch = makeDimShape('architectural', {
        beginX: 0,
        beginY: 0,
        endX: 12,
        endY: 0,
      });
      const archGeom = computeDimensionGeometry(doc, page, arch, { offset: 0.75 });
      expect(archGeom.tickStyle).toBe('slash');
      expect(archGeom.dimStart.y).toBeCloseTo(0.75, 6);
      expect(archGeom.labelText).toBe('1\' 0.00"');

      // Degenerate zero-length span uses (0, 1) normal
      const zeroSpan = makeDimShape('aligned', {
        beginX: 2,
        beginY: 3,
        endX: 2,
        endY: 3,
        offset: 0.5,
      });
      const zg = computeDimensionGeometry(doc, page, zeroSpan);
      expect(zg.dimStart).toEqual({ x: 2, y: 3.5 });
      expect(zg.labelAngleDeg).toBe(0);
    });

    it('computes radius and diameter dimensions', () => {
      const doc = createDocument();
      const page = doc.pages[0];

      const radius = makeDimShape('radius', {
        beginX: 2,
        beginY: 2,
        endX: 3,
        endY: 2,
        offset: 0.4,
        prefix: 'R ',
      });
      const rg = computeDimensionGeometry(doc, page, radius);
      expect(rg.tickStyle).toBe('arrow');
      expect(rg.dimensionLine).toEqual({ from: { x: 2, y: 2 }, to: { x: 3, y: 2 } });
      expect(rg.extensionLines).toHaveLength(0);
      expect(rg.controlPoint).toEqual({ x: 2.5, y: 2.4 });
      expect(rg.labelPoint.y).toBeGreaterThan(2);
      expect(rg.labelText).toBe('R 1.00 in');

      const dia = makeDimShape('diameter', {
        beginX: 1,
        beginY: 1,
        endX: 3,
        endY: 1,
        omitPrefix: true,
      });
      const dg = computeDimensionGeometry(doc, page, dia);
      expect(dg.labelText).toBe('Ø 2.00 in');
    });

    it('computes angle dimension with sampled arc points and ray extensions', () => {
      const doc = createDocument();
      const page = doc.pages[0];
      const angle = makeDimShape('angle', {
        beginX: 2,
        beginY: 2,
        endX: 4,
        endY: 4,
      });

      const defaultGeom = computeDimensionGeometry(doc, page, angle);
      expect(defaultGeom.arcPathPoints).toBeDefined();
      expect(defaultGeom.arcPathPoints!.length).toBeGreaterThan(10);
      expect(defaultGeom.extensionLines).toHaveLength(2);
      expect(defaultGeom.tickStyle).toBe('arrow');
      expect(defaultGeom.labelAngleDeg).toBe(0);
      expect(defaultGeom.labelText).toBe('45.0°');

      // Custom offset override adjusts arc radius directly
      const draggedGeom = computeDimensionGeometry(doc, page, angle, { offset: 0.9 });
      expect(draggedGeom.dimStart.x).toBeCloseTo(2.9, 6);
      expect(draggedGeom.dimStart.y).toBeCloseTo(2, 6);
    });

    it('computes datum dimension with dot tick, datumPoint, and default or overridden leader', () => {
      const doc = createDocument();
      const page = doc.pages[0];

      const collapsed = makeDimShape('datum', {
        beginX: 3,
        beginY: 4,
        endX: 3,
        endY: 4,
        offset: 0.5,
      });
      const cg = computeDimensionGeometry(doc, page, collapsed);
      expect(cg.tickStyle).toBe('dot');
      expect(cg.datumPoint).toEqual({ x: 3, y: 4 });
      expect(cg.dimEnd).toEqual({ x: 3.35, y: 4.5 });
      expect(cg.labelPoint.x).toBeGreaterThan(3.35);
      expect(cg.labelText).toBe('(3.00, 4.00) in');

      const overridden = computeDimensionGeometry(doc, page, collapsed, {
        begin: { x: 1, y: 2 },
        end: { x: 2, y: 3 },
      });
      expect(overridden.datumPoint).toEqual({ x: 1, y: 2 });
      expect(overridden.dimEnd).toEqual({ x: 2, y: 3 });
      expect(overridden.labelText).toBe('(1.00, 2.00) in');
    });
  });

  describe('stencilManager integration', () => {
    it('recenters dimension master BeginX/Y and EndX/Y around the drop pin', () => {
      const doc = createDocument();
      const page = doc.pages[0];
      const dimStencil = createBuiltinStencils().find((s) => s.fileName === 'DIMENG_U.vssx')!;
      const horizMaster = dimStencil.masters.find((m) => m.name === 'Horizontal Dimension')!;

      const { shape } = instantiateMaster(doc, page, horizMaster, { pinX: 4.5, pinY: 7.0 });
      expect(isDimensionShape(shape)).toBe(true);
      expect(getDimensionKind(shape)).toBe('horizontal');

      const bx = shape.sheet.cells.BeginX?.numericValue ?? 0;
      const by = shape.sheet.cells.BeginY?.numericValue ?? 0;
      const ex = shape.sheet.cells.EndX?.numericValue ?? 0;
      const ey = shape.sheet.cells.EndY?.numericValue ?? 0;

      expect((bx + ex) / 2).toBeCloseTo(4.5, 6);
      expect((by + ey) / 2).toBeCloseTo(7.0, 6);
      expect(ex - bx).toBeCloseTo(2.0, 6);
      expect(shape.sheet.cells.PinX?.numericValue).toBeCloseTo(4.5, 6);
      expect(shape.sheet.cells.PinY?.numericValue).toBeCloseTo(7.0, 6);
    });
  });
});
