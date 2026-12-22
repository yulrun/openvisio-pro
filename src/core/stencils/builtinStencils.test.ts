import { describe, expect, it } from 'vitest';
import { getDimensionKind, isDimensionShape } from '@/core/document/dimensions';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import { createBuiltinStencils } from './builtinStencils';

describe('createBuiltinStencils', () => {
  it('returns the 4 expected built-in Visio Pro stencils with exact file names and master counts', () => {
    const stencils = createBuiltinStencils();
    expect(stencils).toHaveLength(4);

    const summary = stencils.map((s) => ({
      id: s.id,
      title: s.title,
      fileName: s.fileName,
      count: s.masters.length,
      readOnly: s.readOnly,
    }));

    expect(summary).toEqual([
      { id: 'builtin-sheet-basics', title: 'Sheet Basics', fileName: 'Sheet Basics.vssx', count: 2, readOnly: true },
      { id: 'builtin-connectors', title: 'Connectors', fileName: 'CONNEC_U.vssx', count: 6, readOnly: true },
      { id: 'builtin-callouts', title: 'Callouts', fileName: 'CALLOU_U.vssx', count: 9, readOnly: true },
      {
        id: 'builtin-dimensioning',
        title: 'Dimensioning - Engineering & Architectural',
        fileName: 'DIMENG_U.vssx',
        count: 8,
        readOnly: true,
      },
    ]);
  });

  it('assigns globally unique master IDs and uniqueIds across all stencils', () => {
    const stencils = createBuiltinStencils();
    const seenIds = new Set<number>();
    const seenUniqueIds = new Set<string>();

    for (const stencil of stencils) {
      for (const master of stencil.masters) {
        expect(seenIds.has(master.id)).toBe(false);
        seenIds.add(master.id);

        expect(master.uniqueId).toBeTruthy();
        expect(seenUniqueIds.has(master.uniqueId as string)).toBe(false);
        seenUniqueIds.add(master.uniqueId as string);
      }
    }

    expect(seenIds.size).toBe(25);
  });

  it('includes valid parametric Geometry:0, sensible dimensions, SVG iconDataUrl, and starter Shape Data on every master', () => {
    const stencils = createBuiltinStencils();

    for (const stencil of stencils) {
      const isSheetBasics = stencil.id === 'builtin-sheet-basics';
      for (const master of stencil.masters) {
        expect(master.iconDataUrl).toMatch(/^data:image\/svg\+xml;utf8,/);
        const decodedSvg = decodeURIComponent(
          (master.iconDataUrl as string).replace(/^data:image\/svg\+xml;utf8,/, ''),
        );
        expect(decodedSvg).toContain('<svg');
        expect(decodedSvg).toContain('viewBox="0 0 48 48"');
        expect(decodedSvg).toContain('</svg>');

        expect(master.shapes.length).toBeGreaterThanOrEqual(1);
        const shape = master.shapes[0];
        const width = shape.sheet.cells.Width?.numericValue ?? 0;
        const height = shape.sheet.cells.Height?.numericValue ?? 0;
        expect(width).toBeGreaterThan(0);
        expect(height).toBeGreaterThanOrEqual(0);

        if (isSheetBasics) {
          expect(shape.sheet.cells.PinX?.formula).toMatch(/GUARD\(.*ThePage!/i);
          expect(shape.sheet.cells.PinY?.formula).toMatch(/GUARD\(.*ThePage!/i);
          continue;
        }

        expect(shape.sheet.cells.LineColor?.value).toBeTruthy();
        expect(shape.sheet.cells.FillForegnd?.value).toBeTruthy();

        const geom0 = shape.sheet.sections['Geometry:0'];
        expect(geom0).toBeDefined();
        expect(geom0.rows.length).toBeGreaterThan(0);
        const paths = buildShapePaths(shape);
        expect(paths.length).toBeGreaterThan(0);
        expect(paths[0].d.length).toBeGreaterThan(0);

        const propSection = shape.sheet.sections.Property;
        expect(propSection).toBeDefined();
        expect(propSection.rows.length).toBeGreaterThanOrEqual(3);
      }
    }
  });

  it('includes Straight Line master alongside dynamic/curved/arrow/dashed connectors', () => {
    const stencils = createBuiltinStencils();
    const connectors = stencils.find((s) => s.id === 'builtin-connectors')!;
    expect(connectors.masters.map((m) => m.name)).toEqual([
      'Dynamic Connector',
      'Straight Line',
      'Line with Arrow',
      'Double-Headed Arrow',
      'Curved Connector',
      'Dashed Connector',
    ]);

    const straightLine = connectors.masters.find((m) => m.name === 'Straight Line')!;
    const shape = straightLine.shapes[0];
    expect(straightLine.nameU).toBe('Line');
    expect(shape.sheet.cells.ObjType?.numericValue).toBe(2);
    expect(shape.sheet.cells.ShapeRouteStyle?.numericValue).toBe(1);
    expect(shape.sheet.cells.ConLineRouteExt?.numericValue).toBe(0);
    expect(shape.sheet.cells.BeginArrow?.numericValue).toBe(0);
    expect(shape.sheet.cells.EndArrow?.numericValue).toBe(0);
  });

  it('defines all 9 Callouts masters with accurate text positioning and draggable Controls handles', () => {
    const stencils = createBuiltinStencils();
    const callouts = stencils.find((s) => s.id === 'builtin-callouts')!;
    expect(callouts.masters.map((m) => m.name)).toEqual([
      'Right Brace Callout (})',
      'Left Brace Callout ({)',
      'Right Bracket Callout (])',
      'Left Bracket Callout ([)',
      'Line Callout',
      'Bent Line Callout',
      'Speech Bubble Callout',
      'Rectangular Callout',
      'Cloud Callout',
    ]);

    const rightBrace = callouts.masters.find((m) => m.name === 'Right Brace Callout (})')!.shapes[0];
    expect(rightBrace.sheet.cells.FillPattern?.numericValue).toBe(0);
    expect(rightBrace.sheet.cells.TxtPinX?.formula).toBe('Width+0.08 in');
    expect(rightBrace.sheet.cells.TxtLocPinX?.formula).toBe('0 in');
    expect(rightBrace.sheet.sections.Paragraph?.rows[0]?.cells.HorzAlign?.numericValue).toBe(0);
    expect(rightBrace.sheet.sections.Control?.rows[0]?.name).toBe('Row_1');

    const leftBrace = callouts.masters.find((m) => m.name === 'Left Brace Callout ({)')!.shapes[0];
    expect(leftBrace.sheet.cells.FillPattern?.numericValue).toBe(0);
    expect(leftBrace.sheet.cells.TxtPinX?.formula).toBe('-0.08 in');
    expect(leftBrace.sheet.cells.TxtLocPinX?.formula).toBe('TxtWidth*1');
    expect(leftBrace.sheet.sections.Paragraph?.rows[0]?.cells.HorzAlign?.numericValue).toBe(2);
    expect(leftBrace.sheet.sections.Control?.rows[0]?.name).toBe('Row_1');

    for (const name of [
      'Line Callout',
      'Bent Line Callout',
      'Speech Bubble Callout',
      'Rectangular Callout',
      'Cloud Callout',
    ]) {
      const shape = callouts.masters.find((m) => m.name === name)!.shapes[0];
      expect(shape.sheet.sections.Control?.rows[0]?.name).toBe('Row_1');
    }
  });

  it('provides 4 standard perimeter connection points on non-connector, non-dimension masters', () => {
    const stencils = createBuiltinStencils();

    for (const stencil of stencils) {
      if (stencil.id === 'builtin-sheet-basics') continue;
      const isConnectorsStencil = stencil.fileName === 'CONNEC_U.vssx';
      const isDimensionStencil = stencil.fileName === 'DIMENG_U.vssx';
      for (const master of stencil.masters) {
        const shape = master.shapes[0];
        if (isConnectorsStencil || isDimensionStencil) {
          expect(shape.sheet.cells.ObjType?.numericValue).toBe(2);
          expect(shape.sheet.cells.BeginX).toBeDefined();
          expect(shape.sheet.cells.EndX).toBeDefined();
        } else {
          const conn = shape.sheet.sections.Connection;
          expect(conn).toBeDefined();
          expect(conn.rows).toHaveLength(4);
          const names = conn.rows.map((r) => r.name);
          expect(names).toEqual(['Top', 'Bottom', 'Left', 'Right']);
        }
      }
    }
  });

  it('defines all 8 dimensioning masters with User markers, Control offset row, and Shape Data', () => {
    const stencils = createBuiltinStencils();
    const dimStencil = stencils.find((s) => s.fileName === 'DIMENG_U.vssx');
    expect(dimStencil).toBeDefined();
    expect(dimStencil!.id).toBe('builtin-dimensioning');
    expect(dimStencil!.masters).toHaveLength(8);

    const expected = [
      { id: 6001, name: 'Horizontal Dimension', kind: 'horizontal', units: 'in', prec: '2', prefix: '' },
      { id: 6002, name: 'Vertical Dimension', kind: 'vertical', units: 'in', prec: '2', prefix: '' },
      { id: 6003, name: 'Aligned Dimension', kind: 'aligned', units: 'in', prec: '2', prefix: '' },
      { id: 6004, name: 'Architectural Dimension', kind: 'architectural', units: 'ft-in', prec: '2', prefix: '' },
      { id: 6005, name: 'Radius Dimension', kind: 'radius', units: 'in', prec: '2', prefix: 'R ' },
      { id: 6006, name: 'Diameter Dimension', kind: 'diameter', units: 'in', prec: '2', prefix: 'Ø ' },
      { id: 6007, name: 'Angle Dimension', kind: 'angle', units: 'deg', prec: '1', prefix: '' },
      { id: 6008, name: 'Coordinate Datum', kind: 'datum', units: 'in', prec: '2', prefix: '' },
    ];

    dimStencil!.masters.forEach((master, i) => {
      const spec = expected[i];
      const shape = master.shapes[0];
      expect(master.id).toBe(spec.id);
      expect(master.name).toBe(spec.name);
      expect(isDimensionShape(shape)).toBe(true);
      expect(getDimensionKind(shape)).toBe(spec.kind);
      expect(shape.sheet.cells.LineColor?.value).toBe('#334155');
      expect(shape.sheet.sections.Control?.rows[0]?.name).toBe('Row_1');
      expect(shape.sheet.sections.Control?.rows[0]?.cells.X?.formula).toBe('Width*0.5');

      const props = shape.sheet.sections.Property.rows;
      const byName = new Map(props.map((r) => [r.name, r.cells.Value?.value]));
      expect(byName.get('Units')).toBe(spec.units);
      expect(byName.get('Precision')).toBe(spec.prec);
      expect(byName.get('ShowUnits')).toBe('1');
      expect(byName.get('Prefix')).toBe(spec.prefix);
    });
  });

  it('returns fresh independent instances on repeated calls', () => {
    const a = createBuiltinStencils();
    const b = createBuiltinStencils();
    const aConn = a.find((s) => s.id === 'builtin-connectors')!;
    const bConn = b.find((s) => s.id === 'builtin-connectors')!;
    aConn.masters[0].shapes[0].sheet.cells.LineColor.value = '#FF0000';
    expect(bConn.masters[0].shapes[0].sheet.cells.LineColor.value).not.toBe('#FF0000');
  });
});
