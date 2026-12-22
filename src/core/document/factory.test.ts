import { describe, expect, it } from 'vitest';
import {
  VISIO_DEFAULT_FACES,
  VISIO_FACTORY_DOCUMENT_CELLS,
  VISIO_FACTORY_PAGE_CELLS,
  VISIO_FACTORY_SECTION_ROW_DEFAULTS,
  VISIO_FACTORY_SHAPE_CELLS,
  VISIO_STANDARD_COLORS,
  cloneCell,
  cloneSheet,
  createCell,
  createConnectorShape,
  createDefaultStyleSheets,
  createDocument,
  createEllipseGeometrySection,
  createLineGeometrySection,
  createMaster,
  createPage,
  createRectGeometrySection,
  createShape,
  createStyleSheet,
  getNextShapeId,
} from './factory';

describe('Visio factory constant tables', () => {
  it('defines all 24 standard Visio indexed colors (0..23) as #RRGGBB hex strings', () => {
    const keys = Object.keys(VISIO_STANDARD_COLORS).map(Number).sort((a, b) => a - b);
    expect(keys).toHaveLength(24);
    expect(keys[0]).toBe(0);
    expect(keys[23]).toBe(23);

    expect(VISIO_STANDARD_COLORS[0]).toBe('#000000');
    expect(VISIO_STANDARD_COLORS[1]).toBe('#FFFFFF');
    expect(VISIO_STANDARD_COLORS[2]).toBe('#FF0000');
    expect(VISIO_STANDARD_COLORS[3]).toBe('#00FF00');
    expect(VISIO_STANDARD_COLORS[4]).toBe('#0000FF');
    expect(VISIO_STANDARD_COLORS[5]).toBe('#FFFF00');
    expect(VISIO_STANDARD_COLORS[6]).toBe('#FF00FF');
    expect(VISIO_STANDARD_COLORS[7]).toBe('#00FFFF');

    for (const hex of Object.values(VISIO_STANDARD_COLORS)) {
      expect(hex).toMatch(/^#[0-9A-F]{6}$/);
    }
  });

  it('defines default Visio font faces', () => {
    expect(VISIO_DEFAULT_FACES).toEqual({
      0: 'Calibri',
      1: 'Segoe UI',
      2: 'Arial',
      3: 'Times New Roman',
      4: 'Consolas',
    });
  });

  it('contains complete Visio factory default shape cells', () => {
    const cells = VISIO_FACTORY_SHAPE_CELLS;

    // Shape transform & 1-D endpoints
    for (const name of [
      'PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY',
      'Angle', 'FlipX', 'FlipY', 'ResizeMode',
      'BeginX', 'BeginY', 'EndX', 'EndY',
    ]) {
      expect(cells[name]).toBeDefined();
      expect(cells[name].name).toBe(name);
    }
    expect(cells.LocPinX.formula).toBe('Width*0.5');
    expect(cells.LocPinY.formula).toBe('Height*0.5');
    expect(cells.Angle.unit).toBe('RAD');

    // Line format
    expect(cells.LineWeight.numericValue).toBeCloseTo(0.75 / 72, 10);
    expect(cells.LineWeight.value).toBe('0.0104166667');
    expect(cells.LineWeight.formula).toBe('0.75 pt');
    expect(cells.LineColor.value).toBe('#000000');
    expect(cells.LinePattern.numericValue).toBe(1);
    expect(cells.BeginArrowSize.numericValue).toBe(2);
    expect(cells.EndArrowSize.numericValue).toBe(2);
    for (const name of [
      'Rounding', 'BeginArrow', 'EndArrow', 'LineCap', 'LineColorTrans',
    ]) {
      expect(cells[name].numericValue).toBe(0);
    }

    // Fill format
    expect(cells.FillForegnd.value).toBe('#FFFFFF');
    expect(cells.FillBkgnd.value).toBe('#FFFFFF');
    expect(cells.FillPattern.numericValue).toBe(1);
    expect(cells.ShdwForegnd.value).toBe('#000000');
    expect(cells.ShdwBkgnd.value).toBe('#000000');
    for (const name of [
      'FillForegndTrans', 'FillBkgndTrans', 'ShdwPattern',
      'ShapeShdwOffsetX', 'ShapeShdwOffsetY', 'ShapeShdwBlur', 'ShapeShdwType',
    ]) {
      expect(cells[name].numericValue).toBe(0);
    }

    // Text transform
    expect(cells.TxtPinX.formula).toBe('Width*0.5');
    expect(cells.TxtPinY.formula).toBe('Height*0.5');
    expect(cells.TxtWidth.formula).toBe('Width*1');
    expect(cells.TxtHeight.formula).toBe('Height*1');
    expect(cells.TxtLocPinX.formula).toBe('TxtWidth*0.5');
    expect(cells.TxtLocPinY.formula).toBe('TxtHeight*0.5');
    expect(cells.TxtAngle.numericValue).toBe(0);

    // Text block format
    for (const margin of ['LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin']) {
      expect(cells[margin].numericValue).toBeCloseTo(4 / 72, 10);
      expect(cells[margin].formula).toBe('4 pt');
      expect(cells[margin].unit).toBe('PT');
    }
    expect(cells.VerticalAlign.numericValue).toBe(1);
    expect(cells.TextBkgnd.value).toBe('0');
    expect(cells.TextBkgndTrans.numericValue).toBe(0);
    expect(cells.DefaultTabStop.numericValue).toBe(0.5);

    // Protection (all 0)
    for (const name of [
      'LockWidth', 'LockHeight', 'LockMoveX', 'LockMoveY', 'LockAspect',
      'LockDelete', 'LockBegin', 'LockEnd', 'LockRotate', 'LockVtxEdit',
      'LockTextEdit', 'LockFormat', 'LockGroup', 'LockSelect',
    ]) {
      expect(cells[name].numericValue).toBe(0);
    }

    // Misc
    for (const name of [
      'NoObjHandles', 'NonPrinting', 'NoCtlHandles', 'HideText',
      'GlueType', 'ObjType', 'Comment', 'BegTrigger', 'EndTrigger', 'LayerMember',
    ]) {
      expect(cells[name]).toBeDefined();
    }

    // Shape layout
    expect(cells.ShapeRouteStyle.numericValue).toBe(16);
    for (const name of [
      'ConLineRouteExt', 'ConLineJumpCode', 'ConLineJumpStyle',
      'ShapePlowCode', 'ShapeFixedCode',
    ]) {
      expect(cells[name].numericValue).toBe(0);
    }
  });

  it('contains complete US Letter page defaults', () => {
    const page = VISIO_FACTORY_PAGE_CELLS;
    expect(page.PageWidth.numericValue).toBe(8.5);
    expect(page.PageHeight.numericValue).toBe(11);
    expect(page.PageScale.numericValue).toBe(1);
    expect(page.DrawingScale.numericValue).toBe(1);
    expect(page.PaperKind.numericValue).toBe(1);
    expect(page.PrintPageOrientation.numericValue).toBe(1);
    expect(page.ShdwOffsetX.numericValue).toBe(0.125);
    expect(page.ShdwOffsetY.numericValue).toBe(-0.125);
    expect(page.PageLeftMargin.numericValue).toBe(0.25);
    expect(page.PageRightMargin.numericValue).toBe(0.25);
    expect(page.PageTopMargin.numericValue).toBe(0.25);
    expect(page.PageBottomMargin.numericValue).toBe(0.25);
    expect(page.PrintFitOnPages.numericValue).toBe(0);
    expect(page.PrintPagesAcross.numericValue).toBe(1);
    expect(page.PrintPagesDown.numericValue).toBe(1);
    expect(page.PrintGrid.numericValue).toBe(0);
    expect(page.PrintTile.numericValue).toBe(0);
    expect(page.ScaleX.numericValue).toBe(1);
    expect(page.ScaleY.numericValue).toBe(1);
    expect(page.CenterX.numericValue).toBe(0);
    expect(page.CenterY.numericValue).toBe(0);
    expect(page.OnPage.numericValue).toBe(1);
    expect(page.UIVisibility.numericValue).toBe(0);
    expect(page.XRulerDensity.numericValue).toBe(32);
    expect(page.YRulerDensity.numericValue).toBe(32);
    expect(page.XRulerOrigin.numericValue).toBe(0);
    expect(page.YRulerOrigin.numericValue).toBe(0);
    expect(page.XGridDensity.numericValue).toBe(8);
    expect(page.YGridDensity.numericValue).toBe(8);
    expect(page.XGridSpacing.numericValue).toBe(0.25);
    expect(page.YGridSpacing.numericValue).toBe(0.25);
    expect(page.XGridOrigin.numericValue).toBe(0);
    expect(page.YGridOrigin.numericValue).toBe(0);
  });

  it('contains document defaults and section row defaults', () => {
    for (const name of [
      'OutputFormat', 'LockPreview', 'AddMarkup', 'ViewMarkup',
      'DocLangID', 'DefaultTabStop', 'PreviewQuality', 'PreviewScope',
    ]) {
      expect(VISIO_FACTORY_DOCUMENT_CELLS[name]).toBeDefined();
    }
    expect(VISIO_FACTORY_DOCUMENT_CELLS.DocLangID.numericValue).toBe(1033);
    expect(VISIO_FACTORY_DOCUMENT_CELLS.DefaultTabStop.numericValue).toBe(0.5);

    for (const section of [
      'Character', 'Paragraph', 'Layer', 'Property', 'Connection', 'Control',
    ]) {
      expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS[section]).toBeDefined();
    }
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Character.Size.numericValue).toBeCloseTo(12 / 72, 10);
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Paragraph.HorzAlign.numericValue).toBe(1);
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Layer.Visible.numericValue).toBe(1);
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Layer.Print.numericValue).toBe(1);
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Property.Type.numericValue).toBe(0);
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Connection.X.unit).toBe('IN');
    expect(VISIO_FACTORY_SECTION_ROW_DEFAULTS.Control.CanGlue.unit).toBe('BOOL');
  });
});

describe('Cell and sheet helpers', () => {
  it('creates numeric and string cells cleanly', () => {
    const num = createCell('Width', 2.5, { unit: 'IN', formula: '2.5 in' });
    expect(num).toEqual({
      name: 'Width',
      value: '2.5',
      numericValue: 2.5,
      unit: 'IN',
      formula: '2.5 in',
    });

    const negZero = createCell('Angle', -0, { unit: 'RAD' });
    expect(negZero.value).toBe('0');
    expect(Object.is(negZero.numericValue, 0)).toBe(true);

    const str = createCell('LineColor', '#2B579A', { unit: 'COLOR', err: '#NAME?' });
    expect(str).toEqual({
      name: 'LineColor',
      value: '#2B579A',
      unit: 'COLOR',
      err: '#NAME?',
    });
    expect(str.numericValue).toBeUndefined();
  });

  it('deep-clones cells and sheets without sharing mutable references', () => {
    const origCell = createCell('PinX', 3, { unit: 'IN', formula: '3 in' });
    const clonedCell = cloneCell(origCell);
    clonedCell.value = '9';
    expect(origCell.value).toBe('3');

    const origSheet = {
      cells: { PinX: origCell },
      sections: { 'Geometry:0': createRectGeometrySection(2, 1) },
    };
    const copy = cloneSheet(origSheet);
    copy.cells.PinX.value = '5';
    copy.sections['Geometry:0'].cells.NoFill.value = '1';
    copy.sections['Geometry:0'].rows[1].cells.X.value = '99';

    expect(origSheet.cells.PinX.value).toBe('3');
    expect(origSheet.sections['Geometry:0'].cells.NoFill.value).toBe('0');
    expect(origSheet.sections['Geometry:0'].rows[1].cells.X.value).toBe('2');
  });
});

describe('Geometry section factories', () => {
  it('creates parametric rectangle geometry (MoveTo + 4 LineTo)', () => {
    const rect = createRectGeometrySection(3, 2);
    expect(rect.name).toBe('Geometry');
    expect(rect.index).toBe(0);
    expect(rect.cells.NoFill.numericValue).toBe(0);
    expect(rect.cells.NoLine.numericValue).toBe(0);
    expect(rect.rows.map((r) => r.type)).toEqual([
      'MoveTo', 'LineTo', 'LineTo', 'LineTo', 'LineTo',
    ]);
    expect(rect.rows[0].cells.X.formula).toBe('Width*0');
    expect(rect.rows[2].cells.X.numericValue).toBe(3);
    expect(rect.rows[2].cells.Y.numericValue).toBe(2);
    expect(rect.rows[4].cells.X.formula).toBe('Geometry1.X1');
    expect(rect.rows[4].cells.Y.formula).toBe('Geometry1.Y1');

    const second = createRectGeometrySection(4, 1, { noFill: true, noLine: true, index: 1 });
    expect(second.index).toBe(1);
    expect(second.cells.NoFill.numericValue).toBe(1);
    expect(second.cells.NoLine.numericValue).toBe(1);
    expect(second.rows[4].cells.X.formula).toBe('Geometry2.X1');
  });

  it('creates parametric ellipse geometry with single Ellipse row', () => {
    const ellipse = createEllipseGeometrySection(4, 2, { noFill: true });
    expect(ellipse.name).toBe('Geometry');
    expect(ellipse.index).toBe(0);
    expect(ellipse.cells.NoFill.numericValue).toBe(1);
    expect(ellipse.rows).toHaveLength(1);
    const row = ellipse.rows[0];
    expect(row.type).toBe('Ellipse');
    expect(row.cells.X.numericValue).toBe(2);
    expect(row.cells.Y.numericValue).toBe(1);
    expect(row.cells.A.numericValue).toBe(4);
    expect(row.cells.B.numericValue).toBe(1);
    expect(row.cells.C.numericValue).toBe(2);
    expect(row.cells.D.numericValue).toBe(2);
    expect(row.cells.X.formula).toBe('Width*0.5');
    expect(row.cells.D.formula).toBe('Height*1');
  });

  it('creates 1-D line geometry with NoFill=1', () => {
    const line = createLineGeometrySection(5);
    expect(line.cells.NoFill.numericValue).toBe(1);
    expect(line.cells.NoLine.numericValue).toBe(0);
    expect(line.rows).toHaveLength(2);
    expect(line.rows[0].type).toBe('MoveTo');
    expect(line.rows[0].cells.X.numericValue).toBe(0);
    expect(line.rows[1].type).toBe('LineTo');
    expect(line.rows[1].cells.X.numericValue).toBe(5);
    expect(line.rows[1].cells.Y.numericValue).toBe(0);
  });
});

describe('StyleSheet, Shape, Connector, Master, Page, and Document factories', () => {
  it('creates style sheets and default styles (0, 1, 2, 3, 10)', () => {
    const custom = createStyleSheet(10, 'Custom', { lineStyle: 3 });
    expect(custom.id).toBe(10);
    expect(custom.name).toBe('Custom');
    expect(custom.nameU).toBe('Custom');
    expect(custom.lineStyle).toBe(3);

    const defaults = createDefaultStyleSheets();
    expect(Object.keys(defaults).map(Number).sort((a, b) => a - b)).toEqual([0, 1, 2, 3, 10]);
    expect(defaults[0].name).toBe('No Style');
    expect(defaults[1].name).toBe('Text Only');
    expect(defaults[2].name).toBe('None');
    expect(defaults[3].name).toBe('Normal');
    expect(defaults[10].name).toBe('Guide');
    expect(defaults[3].sheet.cells.LineColor.value).toBe('#2B579A');
    expect(defaults[1].sheet.cells.FillPattern.numericValue).toBe(0);
    expect(defaults[2].sheet.cells.LinePattern.numericValue).toBe(0);
    expect(defaults[2].sheet.cells.FillPattern.numericValue).toBe(0);
    expect(defaults[10].sheet.cells.LinePattern.numericValue).toBe(2);
    expect(defaults[10].sheet.cells.LineColor.value).toBe('#3399FF');
  });

  it('creates shapes with requested geometry, style cells, text, and metadata', () => {
    const rectShape = createShape({
      id: 7,
      name: 'Box.7',
      pinX: 4,
      pinY: 6,
      width: 2,
      height: 1.5,
      fillForegnd: '#E8EEF5',
      lineColor: '#2B579A',
      lineWeightPt: 1.5,
      text: 'Hello Visio',
      masterId: 2,
      masterShapeId: 1,
      lineStyle: 3,
      fillStyle: 3,
      textStyle: 3,
    });

    expect(rectShape.id).toBe(7);
    expect(rectShape.name).toBe('Box.7');
    expect(rectShape.nameU).toBe('Box.7');
    expect(rectShape.type).toBe('Shape');
    expect(rectShape.sheet.cells.PinX.numericValue).toBe(4);
    expect(rectShape.sheet.cells.PinY.numericValue).toBe(6);
    expect(rectShape.sheet.cells.LocPinX.numericValue).toBe(1);
    expect(rectShape.sheet.cells.LocPinY.numericValue).toBe(0.75);
    expect(rectShape.sheet.cells.LineWeight.numericValue).toBeCloseTo(1.5 / 72, 10);
    expect(rectShape.sheet.cells.FillForegnd.value).toBe('#E8EEF5');
    expect(rectShape.sheet.cells.LineColor.value).toBe('#2B579A');
    expect(rectShape.sheet.sections['Geometry:0'].rows).toHaveLength(5);
    expect(rectShape.text).toEqual([{ text: 'Hello Visio', cp: 0, pp: 0 }]);
    expect(rectShape.masterId).toBe(2);
    expect(rectShape.masterShapeId).toBe(1);
    expect(rectShape.lineStyle).toBe(3);

    const ellipseShape = createShape({ id: 8, geometry: 'ellipse', width: 2, height: 2 });
    expect(ellipseShape.sheet.sections['Geometry:0'].rows[0].type).toBe('Ellipse');

    const groupShape = createShape({ id: 9, type: 'Group', shapes: [rectShape] });
    expect(groupShape.sheet.sections['Geometry:0']).toBeUndefined();
    expect(groupShape.shapes).toHaveLength(1);
  });

  it('creates 1-D connectors with derived length, midpoint, angle, and ObjType=2', () => {
    const conn = createConnectorShape({
      id: 12,
      beginX: 1,
      beginY: 2,
      endX: 4,
      endY: 6,
      lineColor: '#2B579A',
      lineWeightPt: 1,
      beginArrow: 1,
      endArrow: 4,
      routeStyle: 1,
      text: 'Yes',
    });

    expect(conn.id).toBe(12);
    expect(conn.sheet.cells.ObjType.numericValue).toBe(2);
    expect(conn.sheet.cells.Width.numericValue).toBeCloseTo(5, 10);
    expect(conn.sheet.cells.Height.numericValue).toBe(0);
    expect(conn.sheet.cells.Angle.numericValue).toBeCloseTo(Math.atan2(4, 3), 10);
    expect(conn.sheet.cells.PinX.numericValue).toBeCloseTo(2.5, 10);
    expect(conn.sheet.cells.PinY.numericValue).toBeCloseTo(4, 10);
    expect(conn.sheet.cells.LocPinX.numericValue).toBeCloseTo(2.5, 10);
    expect(conn.sheet.cells.LocPinY.numericValue).toBe(0);
    expect(conn.sheet.cells.BeginX.numericValue).toBe(1);
    expect(conn.sheet.cells.BeginY.numericValue).toBe(2);
    expect(conn.sheet.cells.EndX.numericValue).toBe(4);
    expect(conn.sheet.cells.EndY.numericValue).toBe(6);
    expect(conn.sheet.cells.BeginArrow.numericValue).toBe(1);
    expect(conn.sheet.cells.EndArrow.numericValue).toBe(4);
    expect(conn.sheet.cells.ShapeRouteStyle.numericValue).toBe(1);
    expect(conn.sheet.cells.FillPattern.numericValue).toBe(0);
    expect(conn.sheet.sections['Geometry:0'].cells.NoFill.numericValue).toBe(1);
    expect(conn.sheet.sections['Geometry:0'].rows[1].cells.X.numericValue).toBeCloseTo(5, 10);
    expect(conn.text).toEqual([{ text: 'Yes', cp: 0, pp: 0 }]);
  });

  it('creates masters, pages, and documents with isolated factory defaults', () => {
    const master = createMaster({
      id: 5,
      name: 'Process',
      prompt: 'Drag onto page',
      shapes: [createShape({ id: 1 })],
    });
    expect(master.id).toBe(5);
    expect(master.nameU).toBe('Process');
    expect(master.prompt).toBe('Drag onto page');
    expect(master.shapes).toHaveLength(1);

    const page = createPage({
      id: 2,
      name: 'Network',
      width: 11,
      height: 8.5,
      pageScale: 1,
      drawingScale: 12,
      isBackground: true,
    });
    expect(page.id).toBe(2);
    expect(page.name).toBe('Network');
    expect(page.isBackground).toBe(true);
    expect(page.sheet.cells.PageWidth.numericValue).toBe(11);
    expect(page.sheet.cells.PageHeight.numericValue).toBe(8.5);
    expect(page.sheet.cells.DrawingScale.numericValue).toBe(12);
    // Original factory constant must remain untouched
    expect(VISIO_FACTORY_PAGE_CELLS.PageWidth.numericValue).toBe(8.5);

    const doc = createDocument({ title: 'Architecture', sourceFormat: 'new' });
    expect(doc.metadata.title).toBe('Architecture');
    expect(doc.metadata.fileName).toBe('Architecture.vsdx');
    expect(doc.metadata.sourceFormat).toBe('new');
    expect(doc.pages).toHaveLength(1);
    expect(doc.pages[0].name).toBe('Page-1');
    expect(Object.keys(doc.colors)).toHaveLength(24);
    expect(Object.keys(doc.faceNames)).toHaveLength(5);
    expect(Object.keys(doc.styleSheets)).toEqual(['0', '1', '2', '3', '10']);

    // Mutating doc tables must not leak into constants
    doc.colors[0] = '#123456';
    doc.faceNames[0] = 'CustomFont';
    doc.documentSheet.cells.DocLangID.value = '9999';
    expect(VISIO_STANDARD_COLORS[0]).toBe('#000000');
    expect(VISIO_DEFAULT_FACES[0]).toBe('Calibri');
    expect(VISIO_FACTORY_DOCUMENT_CELLS.DocLangID.value).toBe('1033');
  });

  it('computes the next shape ID recursively across nested groups', () => {
    const emptyPage = createPage();
    expect(getNextShapeId(emptyPage)).toBe(1);

    const nestedPage = createPage({
      shapes: [
        createShape({ id: 2 }),
        createShape({
          id: 5,
          type: 'Group',
          shapes: [
            createShape({ id: 3 }),
            createShape({
              id: 7,
              type: 'Group',
              shapes: [createShape({ id: 42 })],
            }),
          ],
        }),
        createShape({ id: 10 }),
      ],
    });

    expect(getNextShapeId(nestedPage)).toBe(43);
  });
});
