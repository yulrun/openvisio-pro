import { describe, expect, it } from 'vitest';
import {
  createCell,
  createDocument,
  createMaster,
  createPage,
  createShape,
  createStyleSheet,
  VISIO_FACTORY_DOCUMENT_CELLS,
  VISIO_FACTORY_PAGE_CELLS,
  VISIO_FACTORY_SECTION_ROW_DEFAULTS,
  VISIO_FACTORY_SHAPE_CELLS,
} from '@/core/document/factory';
import {
  findMasterShape,
  getCellStyleCategory,
  resolveDocumentCell,
  resolveEffectiveSections,
  resolvePageCell,
  resolveShapeCell,
} from '@/core/shapesheet/inheritance';

describe('getCellStyleCategory', () => {
  it('classifies line format cells as line', () => {
    const lineCells = [
      'LineWeight',
      'LineColor',
      'LinePattern',
      'Rounding',
      'BeginArrow',
      'EndArrow',
      'BeginArrowSize',
      'EndArrowSize',
      'LineCap',
      'LineColorTrans',
    ];
    for (const cellName of lineCells) {
      expect(getCellStyleCategory(cellName)).toBe('line');
    }
  });

  it('classifies fill and shadow format cells as fill', () => {
    const fillCells = [
      'FillForegnd',
      'FillBkgnd',
      'FillPattern',
      'FillForegndTrans',
      'FillBkgndTrans',
      'ShdwForegnd',
      'ShdwBkgnd',
      'ShdwPattern',
      'ShapeShdwOffsetX',
      'ShapeShdwOffsetY',
      'ShapeShdwBlur',
      'ShapeShdwType',
    ];
    for (const cellName of fillCells) {
      expect(getCellStyleCategory(cellName)).toBe('fill');
    }
  });

  it('classifies text block, Txt*, Character, and Paragraph cells as text', () => {
    const textCells = [
      'LeftMargin',
      'RightMargin',
      'TopMargin',
      'BottomMargin',
      'VerticalAlign',
      'TextBkgnd',
      'TextBkgndTrans',
      'DefaultTabStop',
      'TxtPinX',
      'TxtPinY',
      'TxtWidth',
      'TxtHeight',
      'TxtAngle',
    ];
    for (const cellName of textCells) {
      expect(getCellStyleCategory(cellName)).toBe('text');
    }

    expect(getCellStyleCategory('Color', 'Character')).toBe('text');
    expect(getCellStyleCategory('Size', 'Character:0')).toBe('text');
    expect(getCellStyleCategory('HorzAlign', 'Paragraph')).toBe('text');
    expect(getCellStyleCategory('IndLeft', 'Paragraph:0')).toBe('text');
  });

  it('returns none for non-styled cells and non-text sections', () => {
    expect(getCellStyleCategory('PinX')).toBe('none');
    expect(getCellStyleCategory('Width')).toBe('none');
    expect(getCellStyleCategory('ObjType')).toBe('none');
    expect(getCellStyleCategory('X', 'Geometry:0')).toBe('none');
    expect(getCellStyleCategory('Value', 'Property')).toBe('none');
    expect(getCellStyleCategory('LineColor', 'User')).toBe('none');
    expect(getCellStyleCategory('TxtLabel', 'Property')).toBe('none');
  });
});

describe('findMasterShape', () => {
  it('returns undefined when shape has no masterId or master is missing', () => {
    const doc = createDocument();
    const shape = createShape({ id: 1 });
    expect(findMasterShape(doc, shape)).toBeUndefined();

    const orphan = createShape({ id: 2, masterId: 999 });
    expect(findMasterShape(doc, orphan)).toBeUndefined();
  });

  it('returns master.shapes[0] when masterShapeId is omitted', () => {
    const primary = createShape({ id: 10, name: 'Primary' });
    const secondary = createShape({ id: 11, name: 'Secondary' });
    const master = createMaster({ id: 1, name: 'Box', shapes: [primary, secondary] });
    const doc = createDocument({ masters: { 1: master } });

    const instance = createShape({ id: 2, masterId: 1 });
    expect(findMasterShape(doc, instance)).toBe(primary);
  });

  it('recursively finds nested sub-shape by masterShapeId', () => {
    const leafTarget = createShape({ id: 103, name: 'DeepLeaf' });
    const innerGroup = createShape({ id: 102, type: 'Group', shapes: [leafTarget] });
    const rootGroup = createShape({ id: 101, type: 'Group', shapes: [innerGroup] });
    const master = createMaster({ id: 5, name: 'Router', shapes: [rootGroup] });
    const doc = createDocument({ masters: { 5: master } });

    const subInstance = createShape({ id: 20, masterId: 5, masterShapeId: 103 });
    expect(findMasterShape(doc, subInstance)).toBe(leafTarget);

    const missingSub = createShape({ id: 21, masterId: 5, masterShapeId: 999 });
    expect(findMasterShape(doc, missingSub)).toBeUndefined();
  });

  it('returns undefined when master has no shapes', () => {
    const emptyMaster = createMaster({ id: 2, name: 'Empty', shapes: [] });
    const doc = createDocument({ masters: { 2: emptyMaster } });
    const instance = createShape({ id: 3, masterId: 2 });
    expect(findMasterShape(doc, instance)).toBeUndefined();
  });
});

describe('resolveShapeCell', () => {
  it('resolves Tier 1 local cells and respects non-Inh formulas', () => {
    const masterShape = createShape({ id: 10, fillForegnd: '#00FF00' });
    const master = createMaster({ id: 1, name: 'Proc', shapes: [masterShape] });
    const doc = createDocument({ masters: { 1: master } });

    const shape = createShape({
      id: 42,
      masterId: 1,
      fillStyle: 3,
      fillForegnd: '#112233',
    });

    const resolved = resolveShapeCell(doc, shape, 'FillForegnd');
    expect(resolved).toEqual({
      cell: shape.sheet.cells.FillForegnd,
      origin: 'local',
      isLocal: true,
      isInherited: false,
      sourceId: 42,
    });
  });

  it('falls through to Tier 2 master when local cell is missing or has Inh formula', () => {
    const masterShape = createShape({
      id: 10,
      fillForegnd: '#AA00BB',
      lineColor: '#334455',
    });
    const master = createMaster({ id: 7, name: 'Decision', shapes: [masterShape] });
    const doc = createDocument({ masters: { 7: master } });

    const shape = createShape({
      id: 50,
      masterId: 7,
      cells: {
        FillForegnd: createCell('FillForegnd', '#000000', { formula: 'Inh', unit: 'COLOR' }),
        LineColor: createCell('LineColor', '#000000', { formula: '  inh ', unit: 'COLOR' }),
      },
    });

    const fillRes = resolveShapeCell(doc, shape, 'FillForegnd');
    expect(fillRes).toEqual({
      cell: masterShape.sheet.cells.FillForegnd,
      origin: 'master',
      isLocal: false,
      isInherited: true,
      sourceId: 7,
    });

    const lineRes = resolveShapeCell(doc, shape, 'LineColor');
    expect(lineRes).toEqual({
      cell: masterShape.sheet.cells.LineColor,
      origin: 'master',
      isLocal: false,
      isInherited: true,
      sourceId: 7,
    });
  });

  it('skips master cell when master formula is Inh and falls through to StyleSheet', () => {
    const style = createStyleSheet(10, 'AccentLine', {
      sheet: {
        cells: {
          LineColor: createCell('LineColor', '#FF5500', { unit: 'COLOR' }),
        },
        sections: {},
      },
    });
    const masterShape = createShape({
      id: 10,
      lineStyle: 10,
      cells: {
        LineColor: createCell('LineColor', '#000000', { formula: 'Inh', unit: 'COLOR' }),
      },
    });
    const master = createMaster({ id: 3, name: 'Styled', shapes: [masterShape] });
    const doc = createDocument({
      masters: { 3: master },
      styleSheets: { 0: createStyleSheet(0, 'No Style'), 10: style },
    });

    // Shape itself does not specify lineStyle; inherits lineStyle from masterShape.
    const shape = createShape({ id: 60, masterId: 3 });
    const resolved = resolveShapeCell(doc, shape, 'LineColor');
    expect(resolved).toEqual({
      cell: style.sheet.cells.LineColor,
      origin: 'style',
      isLocal: false,
      isInherited: true,
      sourceId: 10,
    });
  });

  it('walks multi-level StyleSheet chains per category', () => {
    const baseStyle = createStyleSheet(10, 'Base', {
      sheet: {
        cells: {
          LineColor: createCell('LineColor', '#111111', { unit: 'COLOR' }),
          FillForegnd: createCell('FillForegnd', '#222222', { unit: 'COLOR' }),
        },
        sections: {
          Character: {
            name: 'Character',
            cells: {},
            rows: [
              {
                index: 0,
                cells: {
                  Color: createCell('Color', '#333333', { unit: 'COLOR' }),
                },
              },
            ],
          },
        },
      },
    });
    const midStyle = createStyleSheet(11, 'Mid', {
      lineStyle: 10,
      fillStyle: 10,
      textStyle: 10,
      sheet: {
        cells: {
          LineWeight: createCell('LineWeight', 0.02, { unit: 'PT', formula: '1.44 pt' }),
        },
        sections: {},
      },
    });
    const leafStyle = createStyleSheet(12, 'Leaf', {
      lineStyle: 11,
      fillStyle: 11,
      textStyle: 11,
    });

    const doc = createDocument({
      styleSheets: {
        0: createStyleSheet(0, 'No Style'),
        10: baseStyle,
        11: midStyle,
        12: leafStyle,
      },
    });

    const shape = createShape({
      id: 70,
      lineStyle: 12,
      fillStyle: 12,
      textStyle: 12,
    });

    expect(resolveShapeCell(doc, shape, 'LineWeight')).toEqual({
      cell: midStyle.sheet.cells.LineWeight,
      origin: 'style',
      isLocal: false,
      isInherited: true,
      sourceId: 11,
    });
    expect(resolveShapeCell(doc, shape, 'LineColor')).toEqual({
      cell: baseStyle.sheet.cells.LineColor,
      origin: 'style',
      isLocal: false,
      isInherited: true,
      sourceId: 10,
    });
    expect(resolveShapeCell(doc, shape, 'FillForegnd')).toEqual({
      cell: baseStyle.sheet.cells.FillForegnd,
      origin: 'style',
      isLocal: false,
      isInherited: true,
      sourceId: 10,
    });
    expect(resolveShapeCell(doc, shape, 'Color', 'Character', 0)).toEqual({
      cell: baseStyle.sheet.sections.Character.rows[0].cells.Color,
      origin: 'style',
      isLocal: false,
      isInherited: true,
      sourceId: 10,
    });
  });

  it('guards against circular StyleSheet references and falls back to factory default', () => {
    const styleA = createStyleSheet(20, 'CycleA', { lineStyle: 21 });
    const styleB = createStyleSheet(21, 'CycleB', { lineStyle: 20 });
    const selfStyle = createStyleSheet(22, 'SelfCycle', { fillStyle: 22 });

    const doc = createDocument({
      styleSheets: {
        20: styleA,
        21: styleB,
        22: selfStyle,
      },
    });

    const shape = createShape({ id: 80, lineStyle: 20, fillStyle: 22 });

    const lineRes = resolveShapeCell(doc, shape, 'LineColor');
    expect(lineRes).toEqual({
      cell: VISIO_FACTORY_SHAPE_CELLS.LineColor,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });

    const fillRes = resolveShapeCell(doc, shape, 'FillForegnd');
    expect(fillRes).toEqual({
      cell: VISIO_FACTORY_SHAPE_CELLS.FillForegnd,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });
  });

  it('respects shape styleId 0 even when master shape has a non-zero styleId', () => {
    const masterShape = createShape({ id: 10, lineStyle: 3 });
    const master = createMaster({ id: 9, name: 'BlueBox', shapes: [masterShape] });
    const doc = createDocument({ masters: { 9: master } });

    const shape = createShape({ id: 81, masterId: 9, lineStyle: 0 });
    const resolved = resolveShapeCell(doc, shape, 'LineColor');
    expect(resolved?.origin).toBe('default');
    expect(resolved?.cell.value).toBe(VISIO_FACTORY_SHAPE_CELLS.LineColor.value);
  });

  it('falls back to Tier 4 factory defaults for singleton and section row cells', () => {
    const doc = createDocument();
    const shape = createShape({ id: 90 });

    const singleton = resolveShapeCell(doc, shape, 'LockWidth');
    expect(singleton).toEqual({
      cell: VISIO_FACTORY_SHAPE_CELLS.LockWidth,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });

    const charSize = resolveShapeCell(doc, shape, 'Size', 'Character', 0);
    expect(charSize).toEqual({
      cell: VISIO_FACTORY_SECTION_ROW_DEFAULTS.Character.Size,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });

    const propType = resolveShapeCell(doc, shape, 'Type', 'Property', 'Owner');
    expect(propType).toEqual({
      cell: VISIO_FACTORY_SECTION_ROW_DEFAULTS.Property.Type,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });

    const geomRowDefault = resolveShapeCell(doc, shape, 'Size', 'Geometry:0', 1);
    expect(geomRowDefault).toBeUndefined();

    expect(resolveShapeCell(doc, shape, 'DoesNotExistCell')).toBeUndefined();
    expect(resolveShapeCell(doc, shape, 'toString')).toBeUndefined();
  });

  it('matches Geometry section by exact key or base section name', () => {
    const shape = createShape({ id: 95, width: 4, height: 2, geometry: 'rect' });
    const doc = createDocument();

    const exact = resolveShapeCell(doc, shape, 'X', 'Geometry:0', 2);
    expect(exact?.origin).toBe('local');
    expect(exact?.cell.numericValue).toBe(4);

    const byBase = resolveShapeCell(doc, shape, 'X', 'Geometry', 2);
    expect(byBase?.origin).toBe('local');
    expect(byBase?.cell.numericValue).toBe(4);

    const sectionCell = resolveShapeCell(doc, shape, 'NoFill', 'Geometry');
    expect(sectionCell?.origin).toBe('local');
    expect(sectionCell?.cell.numericValue).toBe(0);

    const missingIndex = resolveShapeCell(doc, shape, 'X', 'Geometry:1', 2);
    expect(missingIndex).toBeUndefined();
  });

  it('stops inheritance when a local row has del: true', () => {
    const masterShape = createShape({
      id: 10,
      sections: {
        Property: {
          name: 'Property',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Cost',
              cells: {
                Value: createCell('Value', '100', { unit: 'CY' }),
                Label: createCell('Label', 'Cost', { unit: 'STR' }),
              },
            },
          ],
        },
        Character: {
          name: 'Character',
          cells: {},
          rows: [
            {
              index: 0,
              cells: {
                Size: createCell('Size', 0.25, { unit: 'PT', formula: '18 pt' }),
              },
            },
          ],
        },
      },
    });
    const master = createMaster({ id: 12, name: 'Asset', shapes: [masterShape] });
    const doc = createDocument({ masters: { 12: master } });

    const shape = createShape({
      id: 99,
      masterId: 12,
      textStyle: 3,
      sections: {
        Property: {
          name: 'Property',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Cost',
              del: true,
              cells: {},
            },
          ],
        },
        Character: {
          name: 'Character',
          cells: {},
          rows: [
            {
              index: 0,
              del: true,
              cells: {},
            },
          ],
        },
      },
    });

    expect(resolveShapeCell(doc, shape, 'Value', 'Property', 'Cost')).toBeUndefined();
    expect(resolveShapeCell(doc, shape, 'Label', 'Property', 1)).toBeUndefined();
    expect(resolveShapeCell(doc, shape, 'Size', 'Character', 0)).toBeUndefined();
  });
});

describe('resolvePageCell & resolveDocumentCell', () => {
  it('resolves local page cell or falls back to VISIO_FACTORY_PAGE_CELLS', () => {
    const page = createPage({ id: 2, width: 14, height: 8.5 });
    delete page.sheet.cells.PageLeftMargin;

    expect(resolvePageCell(page, 'PageWidth')).toEqual({
      cell: page.sheet.cells.PageWidth,
      origin: 'local',
      isLocal: true,
      isInherited: false,
      sourceId: 2,
    });

    expect(resolvePageCell(page, 'PageLeftMargin')).toEqual({
      cell: VISIO_FACTORY_PAGE_CELLS.PageLeftMargin,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });

    page.sheet.cells.PageRightMargin = createCell('PageRightMargin', 0, { formula: 'Inh' });
    expect(resolvePageCell(page, 'PageRightMargin')?.origin).toBe('default');

    expect(resolvePageCell(page, 'UnknownPageCell')).toBeUndefined();
  });

  it('resolves local document cell or falls back to VISIO_FACTORY_DOCUMENT_CELLS', () => {
    const doc = createDocument();
    doc.documentSheet.cells.DocLangID = createCell('DocLangID', 2057, { unit: 'NUM' });
    delete doc.documentSheet.cells.DefaultTabStop;

    expect(resolveDocumentCell(doc, 'DocLangID')).toEqual({
      cell: doc.documentSheet.cells.DocLangID,
      origin: 'local',
      isLocal: true,
      isInherited: false,
    });

    expect(resolveDocumentCell(doc, 'DefaultTabStop')).toEqual({
      cell: VISIO_FACTORY_DOCUMENT_CELLS.DefaultTabStop,
      origin: 'default',
      isLocal: false,
      isInherited: true,
    });

    doc.documentSheet.cells.PreviewQuality = createCell('PreviewQuality', 0, { formula: 'Inh' });
    expect(resolveDocumentCell(doc, 'PreviewQuality')?.origin).toBe('default');

    expect(resolveDocumentCell(doc, 'UnknownDocCell')).toBeUndefined();
  });
});

describe('resolveEffectiveSections', () => {
  it('merges master and local sections, suppresses del rows, skips Inh cells, and appends local-only rows', () => {
    const masterShape = createShape({
      id: 10,
      geometry: 'none',
      sections: {
        Property: {
          name: 'Property',
          cells: {
            NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
          },
          rows: [
            {
              index: 1,
              name: 'Owner',
              cells: {
                Label: createCell('Label', 'Owner', { unit: 'STR' }),
                Value: createCell('Value', 'Platform', { unit: 'STR' }),
              },
            },
            {
              index: 2,
              name: 'Cost',
              cells: {
                Label: createCell('Label', 'Cost', { unit: 'STR' }),
                Value: createCell('Value', '500', { unit: 'CY' }),
              },
            },
            {
              index: 3,
              name: 'Deprecated',
              cells: {
                Label: createCell('Label', 'Deprecated', { unit: 'STR' }),
                Value: createCell('Value', 'Old', { unit: 'STR' }),
              },
            },
          ],
        },
        User: {
          name: 'User',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Version',
              cells: { Value: createCell('Value', '1.0', { unit: 'STR' }) },
            },
          ],
        },
      },
    });
    const master = createMaster({ id: 4, name: 'Server', shapes: [masterShape] });
    const doc = createDocument({ masters: { 4: master } });

    const shape = createShape({
      id: 100,
      masterId: 4,
      geometry: 'none',
      sections: {
        Property: {
          name: 'Property',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Owner',
              cells: {
                Label: createCell('Label', '', { formula: 'Inh', unit: 'STR' }),
                Value: createCell('Value', 'SRE', { unit: 'STR' }),
              },
            },
            {
              index: 3,
              name: 'Deprecated',
              del: true,
              cells: {},
            },
            {
              index: 4,
              name: 'Region',
              cells: {
                Label: createCell('Label', 'Region', { unit: 'STR' }),
                Value: createCell('Value', 'us-east-1', { unit: 'STR' }),
              },
            },
          ],
        },
        Connection: {
          name: 'Connection',
          cells: {},
          rows: [
            {
              index: 1,
              cells: {
                X: createCell('X', 0.5, { unit: 'IN' }),
                Y: createCell('Y', 0, { unit: 'IN' }),
              },
            },
          ],
        },
      },
    });

    const effective = resolveEffectiveSections(doc, shape);

    // Master-only section preserved
    expect(effective.User).toBeDefined();
    expect(effective.User.rows).toHaveLength(1);
    expect(effective.User.rows[0].origin).toBe('master');
    expect(effective.User.rows[0].row.cells.Value.value).toBe('1.0');

    // Local-only section preserved
    expect(effective.Connection).toBeDefined();
    expect(effective.Connection.rows).toHaveLength(1);
    expect(effective.Connection.rows[0].origin).toBe('local');
    expect(effective.Connection.rows[0].row.cells.X.numericValue).toBe(0.5);

    // Merged section: Owner (merged), Cost (master), Deprecated (suppressed), Region (appended local)
    const prop = effective.Property;
    expect(prop).toBeDefined();
    expect(prop.section.cells.NoShow.value).toBe('0');
    expect(prop.rows.map((r) => r.row.name)).toEqual(['Owner', 'Cost', 'Region']);
    expect(prop.rows.map((r) => r.origin)).toEqual(['local', 'master', 'local']);

    const ownerRow = prop.rows[0].row;
    expect(ownerRow.cells.Label.value).toBe('Owner'); // kept from master because local was 'Inh'
    expect(ownerRow.cells.Value.value).toBe('SRE'); // overridden locally

    const costRow = prop.rows[1].row;
    expect(costRow.cells.Value.value).toBe('500');

    const regionRow = prop.rows[2].row;
    expect(regionRow.cells.Value.value).toBe('us-east-1');

    // section.rows matches rows array entries
    expect(prop.section.rows).toEqual(prop.rows.map((r) => r.row));

    // Mutating returned rows does not mutate original master/shape data
    ownerRow.cells.Value.value = 'MUTATED';
    expect(shape.sheet.sections.Property.rows[0].cells.Value.value).toBe('SRE');
    expect(masterShape.sheet.sections.Property.rows[0].cells.Value.value).toBe('Platform');
  });

  it('merges Geometry section when master uses key "Geometry" and local uses "Geometry:0"', () => {
    const masterShape = createShape({
      id: 10,
      geometry: 'none',
      sections: {
        Geometry: {
          name: 'Geometry',
          index: 0,
          cells: {
            NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
          },
          rows: [
            {
              index: 1,
              type: 'MoveTo',
              cells: { X: createCell('X', 0, { unit: 'IN' }), Y: createCell('Y', 0, { unit: 'IN' }) },
            },
            {
              index: 2,
              type: 'LineTo',
              cells: { X: createCell('X', 1, { unit: 'IN' }), Y: createCell('Y', 0, { unit: 'IN' }) },
            },
          ],
        },
      },
    });
    const master = createMaster({ id: 2, name: 'Geom', shapes: [masterShape] });
    const doc = createDocument({ masters: { 2: master } });

    const shape = createShape({
      id: 101,
      masterId: 2,
      geometry: 'none',
      sections: {
        'Geometry:0': {
          name: 'Geometry',
          index: 0,
          cells: {
            NoFill: createCell('NoFill', 1, { unit: 'BOOL' }),
          },
          rows: [
            {
              index: 2,
              type: 'LineTo',
              cells: { X: createCell('X', 3, { unit: 'IN' }) },
            },
          ],
        },
      },
    });

    const effective = resolveEffectiveSections(doc, shape);
    const keys = Object.keys(effective);
    expect(keys).toHaveLength(1);
    const geom = effective[keys[0]];
    expect(geom.section.cells.NoFill.numericValue).toBe(1);
    expect(geom.rows).toHaveLength(2);
    expect(geom.rows[0].origin).toBe('master');
    expect(geom.rows[1].origin).toBe('local');
    expect(geom.rows[1].row.cells.X.numericValue).toBe(3);
    expect(geom.rows[1].row.cells.Y.numericValue).toBe(0);
  });

  it('marks row origin as master when local row only contains Inh cells', () => {
    const masterShape = createShape({
      id: 10,
      geometry: 'none',
      sections: {
        Property: {
          name: 'Property',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Tag',
              cells: { Value: createCell('Value', 'Base', { unit: 'STR' }) },
            },
          ],
        },
      },
    });
    const master = createMaster({ id: 6, name: 'Tagged', shapes: [masterShape] });
    const doc = createDocument({ masters: { 6: master } });
    const shape = createShape({
      id: 102,
      masterId: 6,
      geometry: 'none',
      sections: {
        Property: {
          name: 'Property',
          cells: {},
          rows: [
            {
              index: 1,
              name: 'Tag',
              cells: { Value: createCell('Value', '', { formula: 'Inh', unit: 'STR' }) },
            },
          ],
        },
      },
    });

    const effective = resolveEffectiveSections(doc, shape);
    expect(effective.Property.rows).toHaveLength(1);
    expect(effective.Property.rows[0].origin).toBe('master');
    expect(effective.Property.rows[0].row.cells.Value.value).toBe('Base');
  });
});
