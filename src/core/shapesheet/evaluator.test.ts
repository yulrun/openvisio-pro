import { describe, expect, it } from 'vitest';
import {
  createCell,
  createConnectorShape,
  createDocument,
  createPage,
  createShape,
} from '@/core/document/factory';
import {
  extractSetAtRefTarget,
  isGuarded,
  isSetAtRef,
  ShapeSheetEvaluator,
} from '@/core/shapesheet/evaluator';
import type { VShape } from '@/types/visio';

describe('ShapeSheet Formula Inspection Helpers', () => {
  it('detects GUARD and THEMEGUARD wrappers case-insensitively', () => {
    expect(isGuarded('GUARD(Width*0.5)')).toBe(true);
    expect(isGuarded('guard(Height*0.5)')).toBe(true);
    expect(isGuarded('THEMEGUARD(RGB(91,155,213))')).toBe(true);
    expect(isGuarded('themegUard(MSOTINT(THEMEVAL("AccentColor"),20))')).toBe(true);
    expect(isGuarded('=GUARD(Width*1)')).toBe(true);
    expect(isGuarded('GUARD(Width*0.5)+1')).toBe(false);
    expect(isGuarded('Width*0.5')).toBe(false);
    expect(isGuarded('Inh')).toBe(false);
    expect(isGuarded('No Formula')).toBe(false);
    expect(isGuarded('')).toBe(false);
    expect(isGuarded(undefined)).toBe(false);
    expect(isGuarded('GUARD(((')).toBe(false);
  });

  it('detects SETATREF and extracts its target CellRefNode', () => {
    expect(isSetAtRef('SETATREF(Controls.Row_1.X)')).toBe(true);
    expect(isSetAtRef('setatref(Sheet.1!Prop.Cost, 100)')).toBe(true);
    expect(isSetAtRef('=SETATREF(PinX, SETATREFEXPR(2 in))')).toBe(true);
    expect(isSetAtRef('SETATREF(PinX)+1')).toBe(false);
    expect(isSetAtRef('Width*0.5')).toBe(false);
    expect(isSetAtRef(undefined)).toBe(false);

    expect(extractSetAtRefTarget('SETATREF(Controls.Row_1.X)')).toEqual({
      kind: 'cellRef',
      cell: 'Controls.Row_1.X',
      raw: 'Controls.Row_1.X',
    });

    expect(extractSetAtRefTarget('SETATREF(Sheet.5!PinX, SETATREFEXPR(3 in))')).toEqual({
      kind: 'cellRef',
      sheet: 'Sheet.5',
      cell: 'PinX',
      raw: 'Sheet.5!PinX',
    });

    expect(extractSetAtRefTarget('SETATREF(42)')).toBeNull();
    expect(extractSetAtRefTarget('Width*0.5')).toBeNull();
  });
});

describe('ShapeSheetEvaluator', () => {
  const evaluator = new ShapeSheetEvaluator();

  it('propagates Width changes to LocPinX, Geometry1.X2, and TxtWidth', () => {
    const shape = createShape({ id: 1, pinX: 3, pinY: 4, width: 2, height: 1 });
    const page = createPage({ id: 0, name: 'Page-1', shapes: [shape] });
    const doc = createDocument({ pages: [page] });

    // Mutate Width formula to 5 in (stale cached values initially)
    shape.sheet.cells.Width.formula = '5 in';
    shape.sheet.cells.LocPinX.formula = 'GUARD(Width*0.5)';

    const result = evaluator.evaluatePage(doc, page);

    expect(result.errors).toEqual([]);
    expect(result.cycles).toEqual([]);
    expect(result.updatedCells).toBeGreaterThan(0);

    expect(shape.sheet.cells.Width.numericValue).toBeCloseTo(5, 10);
    expect(shape.sheet.cells.LocPinX.numericValue).toBeCloseTo(2.5, 10);
    expect(shape.sheet.cells.LocPinX.formula).toBe('GUARD(Width*0.5)');
    expect(shape.sheet.cells.TxtWidth.numericValue).toBeCloseTo(5, 10);
    expect(shape.sheet.cells.TxtLocPinX.numericValue).toBeCloseTo(2.5, 10);

    const geom = shape.sheet.sections['Geometry:0'];
    expect(geom.rows[1].cells.X.numericValue).toBeCloseTo(5, 10);
    expect(geom.rows[2].cells.X.numericValue).toBeCloseTo(5, 10);
    expect(geom.rows[4].cells.X.numericValue).toBeCloseTo(0, 10);
  });

  it('propagates cross-sheet glue via PAR(PNT(Sheet.1!Connections.X1, Sheet.1!Connections.Y1))', () => {
    const box = createShape({
      id: 1,
      pinX: 2,
      pinY: 3,
      width: 2,
      height: 1,
      sections: {
        Connection: {
          name: 'Connection',
          cells: {},
          rows: [
            {
              index: 1,
              cells: {
                // Right-center connection point in local coordinates
                X: createCell('X', 2, { unit: 'IN', formula: 'Width*1' }),
                Y: createCell('Y', 0.5, { unit: 'IN', formula: 'Height*0.5' }),
              },
            },
          ],
        },
      },
    });

    const connector = createConnectorShape({
      id: 2,
      beginX: 0,
      beginY: 0,
      endX: 8,
      endY: 3,
    });
    connector.sheet.cells.BeginX.formula =
      'PAR(PNT(Sheet.1!Connections.X1, Sheet.1!Connections.Y1))';
    connector.sheet.cells.BeginY.formula =
      'PAR(PNT(Sheet.1!Connections.X1, Sheet.1!Connections.Y1))';

    const page = createPage({ id: 0, name: 'Page-1', shapes: [box, connector] });
    const doc = createDocument({ pages: [page] });

    // Initial evaluation: box centered at (2, 3), width 2 -> right edge at (3, 3)
    const res1 = evaluator.evaluatePage(doc, page);
    expect(res1.errors).toEqual([]);
    expect(connector.sheet.cells.BeginX.numericValue).toBeCloseTo(3, 10);
    expect(connector.sheet.cells.BeginY.numericValue).toBeCloseTo(3, 10);

    // Move and resize box: centered at (5, 6), width 4, height 2 -> right edge at (7, 6)
    box.sheet.cells.PinX.formula = '5 in';
    box.sheet.cells.PinY.formula = '6 in';
    box.sheet.cells.Width.formula = '4 in';
    box.sheet.cells.Height.formula = '2 in';

    const res2 = evaluator.evaluatePage(doc, page);
    expect(res2.errors).toEqual([]);
    expect(connector.sheet.cells.BeginX.numericValue).toBeCloseTo(7, 10);
    expect(connector.sheet.cells.BeginY.numericValue).toBeCloseTo(6, 10);
  });

  it('transforms PAR(PNT(...)) accurately for rotated shapes and nested groups', () => {
    const child = createShape({
      id: 11,
      pinX: 2,
      pinY: 1,
      width: 2,
      height: 1,
      sections: {
        Connection: {
          name: 'Connection',
          cells: {},
          rows: [
            {
              index: 1,
              cells: {
                // Top-center local point (1, 1) -> in group local: (2, 1.5)
                X: createCell('X', 1, { unit: 'IN', formula: 'Width*0.5' }),
                Y: createCell('Y', 1, { unit: 'IN', formula: 'Height*1' }),
              },
            },
          ],
        },
      },
    });

    const group: VShape = createShape({
      id: 10,
      type: 'Group',
      pinX: 5,
      pinY: 5,
      width: 4,
      height: 4,
      shapes: [child],
    });

    const connector = createConnectorShape({
      id: 12,
      beginX: 0,
      beginY: 0,
      endX: 9,
      endY: 9,
    });
    connector.sheet.cells.BeginX.formula =
      'PAR(PNT(Sheet.11!Connections.X1, Sheet.11!Connections.Y1))';
    connector.sheet.cells.BeginY.formula =
      'PAR(PNT(Sheet.11!Connections.X1, Sheet.11!Connections.Y1))';

    const page = createPage({ id: 0, name: 'Page-1', shapes: [group, connector] });
    const doc = createDocument({ pages: [page] });

    // Group origin on page = (5 - 2, 5 - 2) = (3, 3)
    // Child top-center in group = (2, 1.5) -> on page = (5, 4.5)
    const res = evaluator.evaluatePage(doc, page);
    expect(res.errors).toEqual([]);
    expect(connector.sheet.cells.BeginX.numericValue).toBeCloseTo(5, 10);
    expect(connector.sheet.cells.BeginY.numericValue).toBeCloseTo(4.5, 10);

    // Move group right by 1 in -> page point moves to (6, 4.5)
    group.sheet.cells.PinX.formula = '6 in';
    evaluator.evaluatePage(doc, page);
    expect(connector.sheet.cells.BeginX.numericValue).toBeCloseTo(6, 10);
    expect(connector.sheet.cells.BeginY.numericValue).toBeCloseTo(4.5, 10);

    // Verify LOCTOPAR / PARTOLOC single-formula transform context
    const loctopar = evaluator.evaluateSingleFormula(
      'PNTX(LOCTOPAR(PNT(Sheet.11!Connections.X1, Sheet.11!Connections.Y1), "Sheet.11", "ThePage"))',
      doc,
      page,
      connector,
    );
    expect(loctopar).toEqual({ kind: 'number', value: 6, unit: 'IN' });

    const partoloc = evaluator.evaluateSingleFormula(
      'PNTY(PARTOLOC(PNT(6 in, 4.5 in), "ThePage", "Sheet.11"))',
      doc,
      page,
      connector,
    );
    expect(partoloc.kind).toBe('number');
    if (partoloc.kind === 'number') {
      expect(partoloc.value).toBeCloseTo(1, 10);
    }
  });

  it('resolves ThePage!, TheDoc!, and Pages[Page-1]! cross-sheet references', () => {
    const page1 = createPage({ id: 0, name: 'Page-1', width: 11, height: 8.5 });
    const shapeOnPage2 = createShape({
      id: 1,
      pinX: 0,
      pinY: 0,
      width: 1,
      height: 1,
      cells: {
        PinX: createCell('PinX', 0, { unit: 'IN', formula: 'ThePage!PageWidth*0.5' }),
        Width: createCell('Width', 0, { unit: 'IN', formula: 'Pages[Page-1]!PageWidth*0.5' }),
        ScratchNum: createCell('ScratchNum', 0, { unit: 'NUM', formula: 'TheDoc!OutputFormat+7' }),
      },
    });
    const page2 = createPage({
      id: 1,
      name: 'Page-2',
      width: 10,
      height: 8,
      shapes: [shapeOnPage2],
    });
    const doc = createDocument({ pages: [page1, page2] });
    doc.documentSheet.cells.OutputFormat.formula = '3';

    const res = evaluator.evaluateDocument(doc);
    expect(res.errors).toEqual([]);
    expect(res.cycles).toEqual([]);

    expect(shapeOnPage2.sheet.cells.PinX.numericValue).toBeCloseTo(5, 10);
    expect(shapeOnPage2.sheet.cells.Width.numericValue).toBeCloseTo(5.5, 10);
    expect(shapeOnPage2.sheet.cells.ScratchNum.numericValue).toBeCloseTo(10, 10);
  });

  it('resolves Prop.*, User.*, Controls.*, and Scratch.* section/row references', () => {
    const shape = createShape({
      id: 1,
      width: 2,
      height: 1,
      cells: {
        TotalCost: createCell('TotalCost', 0, { unit: 'NUM', formula: 'Prop.Cost * 2' }),
        TagLabel: createCell('TagLabel', '', { unit: 'STR', formula: '"Item: " & User.Tag' }),
        CtrlRef: createCell('CtrlRef', 0, { unit: 'IN', formula: 'Controls.X1 + Controls.Row_1.X' }),
        ScratchRef: createCell('ScratchRef', 0, { unit: 'NUM', formula: 'Scratch.X1 + 10' }),
        FillForegnd: createCell('FillForegnd', '#000000', { unit: 'COLOR', formula: '#5B9BD5' }),
      },
      sections: {
        Property: {
          name: 'Property',
          cells: {},
          rows: [
            {
              name: 'Cost',
              cells: {
                Label: createCell('Label', 'Unit Cost', { unit: 'STR', formula: 'Unit Cost' }),
                Value: createCell('Value', 0, { unit: 'CY', formula: '25.5' }),
              },
            },
          ],
        },
        User: {
          name: 'User',
          cells: {},
          rows: [
            {
              name: 'Tag',
              cells: {
                Value: createCell('Value', '', { unit: 'STR', formula: '"SRV-01"' }),
              },
            },
          ],
        },
        Control: {
          name: 'Control',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Row_1',
              cells: {
                X: createCell('X', 0, { unit: 'IN', formula: 'Width*0.25' }),
              },
            },
          ],
        },
        Scratch: {
          name: 'Scratch',
          cells: {},
          rows: [
            {
              index: 1,
              cells: {
                X: createCell('X', 0, { unit: 'NUM', formula: '5' }),
              },
            },
          ],
        },
      },
    });

    const page = createPage({ id: 0, name: 'Page-1', shapes: [shape] });
    const doc = createDocument({ pages: [page] });

    const res = evaluator.evaluatePage(doc, page);
    expect(res.errors).toEqual([]);
    expect(shape.sheet.cells.TotalCost.numericValue).toBeCloseTo(51, 10);
    expect(shape.sheet.cells.TagLabel.value).toBe('Item: SRV-01');
    expect(shape.sheet.cells.CtrlRef.numericValue).toBeCloseTo(1, 10); // 0.5 + 0.5
    expect(shape.sheet.cells.ScratchRef.numericValue).toBeCloseTo(15, 10);
    expect(shape.sheet.cells.FillForegnd.value).toBe('#5B9BD5');
    // Bare non-formula string in STR cell preserved without syntax error
    expect(shape.sheet.sections.Property.rows[0].cells.Label.value).toBe('Unit Cost');
    expect(shape.sheet.sections.Property.rows[0].cells.Label.err).toBeUndefined();
  });

  it('detects circular dependencies and marks cycle cells with #REF! without infinite looping', () => {
    const shape = createShape({
      id: 1,
      cells: {
        A: createCell('A', 0, { unit: 'NUM', formula: 'B + 1' }),
        B: createCell('B', 0, { unit: 'NUM', formula: 'A + 1' }),
        C: createCell('C', 0, { unit: 'NUM', formula: 'A * 2' }),
        D: createCell('D', 0, { unit: 'NUM', formula: '3 + 4' }),
      },
    });
    const page = createPage({ id: 0, name: 'Page-1', shapes: [shape] });
    const doc = createDocument({ pages: [page] });

    const res = evaluator.evaluatePage(doc, page);
    expect(res.cycles.length).toBeGreaterThanOrEqual(1);
    const flatCycle = res.cycles.flat();
    expect(flatCycle).toContain('Sheet.1!A');
    expect(flatCycle).toContain('Sheet.1!B');

    expect(shape.sheet.cells.A.err).toBe('#REF!');
    expect(shape.sheet.cells.B.err).toBe('#REF!');
    expect(shape.sheet.cells.C.err).toBe('#REF!');
    // Unrelated acyclic cell still evaluates cleanly
    expect(shape.sheet.cells.D.numericValue).toBe(7);
    expect(shape.sheet.cells.D.err).toBeUndefined();
  });

  it('skips empty, Inh, and No Formula cells without overwriting cached values', () => {
    const shape = createShape({
      id: 1,
      cells: {
        StaticColor: createCell('StaticColor', '#123456', { unit: 'COLOR' }),
        InheritedCell: createCell('InheritedCell', 99, { unit: 'NUM', formula: 'Inh' }),
        EmptyCell: createCell('EmptyCell', 42, { unit: 'NUM', formula: 'No Formula' }),
        BlankFormula: createCell('BlankFormula', 7, { unit: 'NUM', formula: '   ' }),
      },
    });
    const page = createPage({ id: 0, name: 'Page-1', shapes: [shape] });
    const doc = createDocument({ pages: [page] });

    evaluator.evaluatePage(doc, page);

    expect(shape.sheet.cells.StaticColor.value).toBe('#123456');
    expect(shape.sheet.cells.InheritedCell.numericValue).toBe(99);
    expect(shape.sheet.cells.EmptyCell.numericValue).toBe(42);
    expect(shape.sheet.cells.BlankFormula.numericValue).toBe(7);
  });

  it('extracts normalized dependencies via getDependencies', () => {
    expect(evaluator.getDependencies('Width*0.5 + Geometry1.X2', 5)).toEqual([
      'Sheet.5!Width',
      'Sheet.5!Geometry:0.2.X',
    ]);

    expect(
      evaluator.getDependencies(
        'PAR(PNT(Sheet.1!Connections.X1, Sheet.1!Connections.Y1)) + ThePage!PageWidth + Pages[Page-1]!PageHeight + Prop.Cost',
        2,
      ),
    ).toEqual([
      'Sheet.1!Connection.1.X',
      'Sheet.1!Connection.1.Y',
      'ThePage!PageWidth',
      'Pages[Page-1]!PageHeight',
      'Sheet.2!Property.Cost.Value',
    ]);

    expect(evaluator.getDependencies('Inh', 1)).toEqual([]);
    expect(evaluator.getDependencies('#5B9BD5', 1)).toEqual([]);
  });

  it('evaluates single formulas with unit math, functions, short-circuit IF, and error codes', () => {
    const shape = createShape({ id: 1, width: 4, height: 2 });
    const page = createPage({ id: 0, name: 'Page-1', width: 8.5, height: 11, shapes: [shape] });
    const doc = createDocument({ pages: [page] });

    expect(evaluator.evaluateSingleFormula('25.4 mm + 1 in', doc, page, shape)).toEqual({
      kind: 'number',
      value: 2,
      unit: 'MM',
    });

    expect(evaluator.evaluateSingleFormula('UPPER("visio") & "-" & Width', doc, page, shape)).toEqual({
      kind: 'string',
      value: 'VISIO-4',
    });

    expect(evaluator.evaluateSingleFormula('IF(0, 1/0, SQRT(16))', doc, page, shape)).toEqual({
      kind: 'number',
      value: 4,
    });

    expect(evaluator.evaluateSingleFormula('10 / 0', doc, page, shape)).toEqual({
      kind: 'error',
      code: '#DIV/0!',
    });

    expect(evaluator.evaluateSingleFormula('UNKNOWNFUNC(1, 2)', doc, page, shape)).toEqual({
      kind: 'error',
      code: '#NAME?',
    });

    expect(evaluator.evaluateSingleFormula('1 + * 2', doc, page, shape)).toEqual({
      kind: 'error',
      code: '#VALUE!',
    });

    expect(evaluator.evaluateSingleFormula('NoSuchCell + 1', doc, page, shape)).toEqual({
      kind: 'error',
      code: '#REF!',
    });
  });
});
