import { describe, expect, it } from 'vitest';
import type { VDocument, VMaster, VShape } from '@/types/visio';
import {
  createCell,
  createConnectorShape,
  createDocument,
  createMaster,
  createPage,
  createShape,
} from '@/core/document/factory';
import {
  CONTENT_TYPE_THEME,
  CONTENT_TYPE_VBA,
  CONTENT_TYPE_VSDM,
  CONTENT_TYPE_VSSX,
  OpcPackage,
  REL_TYPE_IMAGE,
  REL_TYPE_THEME,
  REL_TYPE_VBA,
} from './opcPackage';
import { readVsdx } from './reader';
import { writeVsdx } from './writer';

const TINY_PNG_BYTES = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
  0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
  0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41,
  0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00,
  0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

const OPAQUE_VBA_BYTES = new Uint8Array([
  0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1,
  0xde, 0xad, 0xbe, 0xef, 0x01, 0x02, 0x03, 0x04,
  0xca, 0xfe, 0xba, 0xbe, 0x55, 0xaa, 0x00, 0xff,
]);

const THEME_XML_TEXT =
  '<?xml version="1.0" encoding="utf-8" standalone="yes"?>' +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="OpenVisio Custom Theme">' +
  '<a:themeElements><a:clrScheme name="Custom"/></a:themeElements>' +
  '</a:theme>';

function buildRichDocument(): VDocument {
  const masterShape = createShape({
    id: 5,
    name: 'Process',
    nameU: 'Process',
    pinX: 0.75,
    pinY: 0.375,
    width: 1.5,
    height: 0.75,
    fillForegnd: '#E8EEF5',
    lineColor: '#2B579A',
    geometry: 'rect',
    text: [{ text: 'Step', cp: 0, pp: 0 }],
  });

  const processMaster: VMaster = createMaster({
    id: 2,
    name: 'Process',
    nameU: 'Process',
    prompt: 'Drop a process step onto the page.',
    shapes: [masterShape],
    pageSheet: {
      cells: {
        PageWidth: createCell('PageWidth', 1.5, { unit: 'IN', formula: '1.5 in' }),
        PageHeight: createCell('PageHeight', 0.75, { unit: 'IN', formula: '0.75 in' }),
      },
      sections: {},
    },
  });
  processMaster.uniqueId = '{11111111-2222-3333-4444-555555555555}';
  processMaster.baseId = '{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}';

  const bgPage = createPage({
    id: 99,
    name: 'Title Block',
    nameU: 'VBackground-1',
    isBackground: true,
    width: 11,
    height: 8.5,
    shapes: [
      createShape({
        id: 1,
        name: 'Border',
        pinX: 5.5,
        pinY: 4.25,
        width: 10.5,
        height: 8,
        geometry: 'rect',
        text: 'Confidential Architecture',
      }),
    ],
  });

  const subRect = createShape({
    id: 11,
    name: 'ChildBox',
    pinX: 0.5,
    pinY: 0.5,
    width: 1,
    height: 0.5,
    geometry: 'rect',
    lineStyle: 3,
    fillStyle: 3,
    textStyle: 3,
    text: [
      { text: 'Lead ', cp: 0, pp: 0 },
      { text: 'Bold', cp: 1, pp: 0 },
      { text: 'Page 1', cp: 1, pp: 0, fld: 0 },
      { text: ' end', cp: 1, pp: 0, tp: 0 },
      { text: '', cp: 1, pp: 0, tp: 0, fld: 1 },
    ],
    sections: {
      Property: {
        name: 'Property',
        cells: {},
        rows: [
          {
            name: 'Cost',
            cells: {
              Label: createCell('Label', 'Cost', { unit: 'STR' }),
              Value: createCell('Value', 150, { unit: 'CY', formula: '150' }),
              Type: createCell('Type', 7, { unit: 'NUM' }),
            },
          },
          {
            name: 'Obsolete',
            del: true,
            cells: {
              Label: createCell('Label', 'Obsolete', { unit: 'STR' }),
            },
          },
        ],
      },
    },
  });
  subRect.sheet.cells.BadFormula = createCell('BadFormula', '#REF!', {
    formula: 'Sheet.999!PinX',
    err: '#REF!',
  });

  const groupShape = createShape({
    id: 10,
    name: 'SubsystemGroup',
    nameU: 'SubsystemGroup',
    type: 'Group',
    masterId: 2,
    masterShapeId: 5,
    pinX: 3.5,
    pinY: 6,
    width: 2.5,
    height: 1.5,
    geometry: 'none',
    shapes: [subRect],
  });

  const targetShape = createShape({
    id: 20,
    name: 'TargetNode',
    pinX: 7,
    pinY: 6,
    width: 1.5,
    height: 0.75,
    geometry: 'ellipse',
    text: 'Approve',
  });

  const connector = createConnectorShape({
    id: 30,
    name: 'FlowArrow',
    beginX: 4.75,
    beginY: 6,
    endX: 6.25,
    endY: 6,
    text: 'Yes',
  });
  connector.sheet.cells.BeginX = createCell('BeginX', 4.75, {
    unit: 'IN',
    formula: 'PAR(PNT(Sheet.10!Connections.X1,Sheet.10!Connections.Y1))',
  });
  connector.sheet.cells.EndX = createCell('EndX', 6.25, {
    unit: 'IN',
    formula: 'PAR(PNT(Sheet.20!PinX,Sheet.20!PinY))',
  });

  const fgPage = createPage({
    id: 0,
    name: 'Overview',
    nameU: 'Overview',
    backPageId: 99,
    width: 11,
    height: 8.5,
    shapes: [groupShape, targetShape, connector],
    connects: [
      {
        fromSheet: 30,
        fromCell: 'BeginX',
        fromPart: 9,
        toSheet: 10,
        toCell: 'Connections.X1',
        toPart: 100,
      },
      {
        fromSheet: 30,
        fromCell: 'EndX',
        fromPart: 12,
        toSheet: 20,
        toCell: 'PinX',
        toPart: 3,
      },
    ],
  });

  const doc = createDocument({
    title: 'System Architecture',
    creator: 'Test Engineer',
    fileName: 'SystemArchitecture.vsdx',
    sourceFormat: 'vsdx',
    masters: { 2: processMaster },
    pages: [bgPage, fgPage],
  });
  doc.metadata.subject = 'Round-Trip Spec';
  doc.metadata.createdAt = '2026-01-15T10:00:00.000Z';
  doc.metadata.modifiedAt = '2026-02-20T14:30:00.000Z';
  doc.colors[24] = '#123456';
  doc.faceNames[5] = 'Cascadia Code';

  return doc;
}

describe('vsdx reader & writer round-trip', () => {
  it('round-trips metadata, colors, faceNames, styles, masters, pages, groups, geometry, properties, text runs, and connects', async () => {
    const original = buildRichDocument();
    const bytes = await writeVsdx(original);
    const { document: roundTripped, warnings } = await readVsdx(bytes, {
      fileName: 'SystemArchitecture.vsdx',
    });

    expect(warnings).toEqual([]);

    // Metadata
    expect(roundTripped.metadata.title).toBe('System Architecture');
    expect(roundTripped.metadata.creator).toBe('Test Engineer');
    expect(roundTripped.metadata.subject).toBe('Round-Trip Spec');
    expect(roundTripped.metadata.createdAt).toBe('2026-01-15T10:00:00.000Z');
    expect(roundTripped.metadata.modifiedAt).toBe('2026-02-20T14:30:00.000Z');
    expect(roundTripped.metadata.sourceFormat).toBe('vsdx');

    // Colors, FaceNames, StyleSheets, DocumentSheet
    expect(roundTripped.colors[0]).toBe('#000000');
    expect(roundTripped.colors[24]).toBe('#123456');
    expect(roundTripped.faceNames[0]).toBe('Calibri');
    expect(roundTripped.faceNames[5]).toBe('Cascadia Code');
    expect(roundTripped.styleSheets[3]?.name).toBe('Normal');
    expect(roundTripped.styleSheets[3]?.sheet.cells.LineColor?.value).toBe('#2B579A');
    expect(
      roundTripped.styleSheets[3]?.sheet.sections.Character?.rows[0]?.cells.Size?.formula,
    ).toBe('12 pt');
    expect(roundTripped.documentSheet.cells.DocLangID?.value).toBe('1033');

    // Masters
    const master = roundTripped.masters[2];
    expect(master).toBeDefined();
    expect(master.name).toBe('Process');
    expect(master.uniqueId).toBe('{11111111-2222-3333-4444-555555555555}');
    expect(master.baseId).toBe('{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}');
    expect(master.prompt).toBe('Drop a process step onto the page.');
    expect(master.pageSheet.cells.PageWidth?.numericValue).toBe(1.5);
    expect(master.shapes).toHaveLength(1);
    expect(master.shapes[0].text).toEqual([{ text: 'Step', cp: 0, pp: 0 }]);

    // Pages (background + foreground)
    expect(roundTripped.pages).toHaveLength(2);
    const bg = roundTripped.pages.find((p) => p.id === 99);
    const fg = roundTripped.pages.find((p) => p.id === 0);
    expect(bg?.isBackground).toBe(true);
    expect(bg?.name).toBe('Title Block');
    expect(fg?.isBackground).toBe(false);
    expect(fg?.backPageId).toBe(99);
    expect(fg?.sheet.cells.PageWidth?.numericValue).toBe(11);
    expect(fg?.sheet.cells.PageHeight?.numericValue).toBe(8.5);

    // Recursive Group & sub-shape
    const group = fg?.shapes.find((s) => s.id === 10);
    expect(group?.type).toBe('Group');
    expect(group?.masterId).toBe(2);
    expect(group?.masterShapeId).toBe(5);
    expect(group?.shapes).toHaveLength(1);

    const child = group?.shapes[0] as VShape;
    expect(child.id).toBe(11);
    expect(child.lineStyle).toBe(3);
    expect(child.fillStyle).toBe(3);
    expect(child.textStyle).toBe(3);
    expect(child.sheet.cells.BadFormula?.err).toBe('#REF!');
    expect(child.sheet.cells.BadFormula?.formula).toBe('Sheet.999!PinX');

    // Geometry formulas & cached values
    const geom = child.sheet.sections['Geometry:0'];
    expect(geom).toBeDefined();
    expect(geom.index).toBe(0);
    expect(geom.cells.NoFill?.value).toBe('0');
    expect(geom.rows).toHaveLength(5);
    expect(geom.rows[1].type).toBe('LineTo');
    expect(geom.rows[1].cells.X?.formula).toBe('Width*1');
    expect(geom.rows[1].cells.X?.numericValue).toBe(1);
    expect(geom.rows[4].cells.X?.formula).toBe('Geometry1.X1');

    // Shape Data (Property section) incl. Del="1"
    const props = child.sheet.sections.Property;
    expect(props?.rows).toHaveLength(2);
    expect(props.rows[0].name).toBe('Cost');
    expect(props.rows[0].cells.Value?.unit).toBe('CY');
    expect(props.rows[0].cells.Value?.numericValue).toBe(150);
    expect(props.rows[1].name).toBe('Obsolete');
    expect(props.rows[1].del).toBe(true);

    // Rich interleaved text runs (<cp>, <pp>, <tp>, <fld>)
    expect(child.text).toEqual([
      { text: 'Lead ', cp: 0, pp: 0 },
      { text: 'Bold', cp: 1, pp: 0 },
      { text: 'Page 1', cp: 1, pp: 0, fld: 0 },
      { text: ' end', cp: 1, pp: 0, tp: 0 },
      { text: '', cp: 1, pp: 0, tp: 0, fld: 1 },
    ]);

    // Connector formulas & Connects
    const connShape = fg?.shapes.find((s) => s.id === 30);
    expect(connShape?.sheet.cells.BeginX?.formula).toBe(
      'PAR(PNT(Sheet.10!Connections.X1,Sheet.10!Connections.Y1))',
    );
    expect(fg?.connects).toEqual([
      {
        fromSheet: 30,
        fromCell: 'BeginX',
        fromPart: 9,
        toSheet: 10,
        toCell: 'Connections.X1',
        toPart: 100,
      },
      {
        fromSheet: 30,
        fromCell: 'EndX',
        fromPart: 12,
        toSheet: 20,
        toCell: 'PinX',
        toPart: 3,
      },
    ]);
  });

  it('preserves untouched opaque parts (vbaProject.bin, theme1.xml, logo.png) byte-for-byte across mutate & save', async () => {
    const baseDoc = createDocument({
      title: 'Macro Diagram',
      fileName: 'MacroDiagram.vsdx',
      pages: [
        createPage({
          id: 0,
          name: 'Page-1',
          shapes: [
            createShape({
              id: 1,
              name: 'Box',
              pinX: 4,
              pinY: 5,
              width: 2,
              height: 1,
              text: 'Original Text',
            }),
            {
              id: 2,
              name: 'Logo',
              nameU: 'Logo',
              type: 'Foreign',
              sheet: {
                cells: {
                  PinX: createCell('PinX', 2, { unit: 'IN' }),
                  PinY: createCell('PinY', 2, { unit: 'IN' }),
                  Width: createCell('Width', 1, { unit: 'IN' }),
                  Height: createCell('Height', 1, { unit: 'IN' }),
                },
                sections: {},
              },
              foreignData: {
                foreignType: 'Bitmap',
                compressionType: 'PNG',
                mediaRelId: 'rIdMedia1',
              },
              shapes: [],
            },
          ],
        }),
      ],
    });

    const initialBytes = await writeVsdx(baseDoc);
    const pkg = await OpcPackage.fromBytes(initialBytes);

    // Inject opaque VBA binary, theme XML, and embedded PNG media
    pkg.setBinary('visio/vbaProject.bin', OPAQUE_VBA_BYTES, CONTENT_TYPE_VBA);
    pkg.addRelationship('visio/document.xml', REL_TYPE_VBA, 'vbaProject.bin');

    pkg.setText('visio/theme/theme1.xml', THEME_XML_TEXT, CONTENT_TYPE_THEME);
    pkg.addRelationship('visio/document.xml', REL_TYPE_THEME, 'theme/theme1.xml');

    pkg.setBinary('visio/media/logo.png', TINY_PNG_BYTES);
    pkg.setDefaultContentType('png', 'image/png');
    pkg.addRelationship('visio/pages/page1.xml', REL_TYPE_IMAGE, '../media/logo.png', 'rIdMedia1');

    const originalThemeBytes = pkg.getBinary('visio/theme/theme1.xml');
    const injectedBytes = await pkg.toBytes();

    // Read into VDocument
    const { document: opened, warnings } = await readVsdx(injectedBytes, {
      fileName: 'MacroDiagram.vsdm',
    });
    expect(warnings).toEqual([]);

    // Embedded ForeignData image should be resolved into a base64 dataUrl
    const logoShape = opened.pages[0].shapes.find((s) => s.id === 2);
    expect(logoShape?.foreignData?.mediaRelId).toBe('rIdMedia1');
    expect(logoShape?.foreignData?.dataUrl?.startsWith('data:image/png;base64,')).toBe(true);

    // Mutate Box Width and Text
    const box = opened.pages[0].shapes.find((s) => s.id === 1);
    expect(box).toBeDefined();
    box!.sheet.cells.Width = createCell('Width', 3.75, { unit: 'IN', formula: '3.75 in' });
    box!.text = [{ text: 'Updated Text', cp: 0, pp: 0 }];

    // Write back preserving raw archive
    const savedBytes = await writeVsdx(opened);

    // Reopen raw OPC archive and verify byte-for-byte preservation + macro content type
    const savedPkg = await OpcPackage.fromBytes(savedBytes);
    expect(savedPkg.getBinary('visio/vbaProject.bin')).toEqual(OPAQUE_VBA_BYTES);
    expect(savedPkg.getBinary('visio/theme/theme1.xml')).toEqual(originalThemeBytes);
    expect(savedPkg.getBinary('visio/media/logo.png')).toEqual(TINY_PNG_BYTES);
    expect(savedPkg.getContentTypes().overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSDM);

    // Verify mutated shape persisted cleanly
    const { document: reopened, warnings: reopenWarnings } = await readVsdx(savedBytes, {
      fileName: 'MacroDiagram.vsdm',
    });
    expect(reopenWarnings).toEqual([]);
    const reopenedBox = reopened.pages[0].shapes.find((s) => s.id === 1);
    expect(reopenedBox?.sheet.cells.Width?.numericValue).toBe(3.75);
    expect(reopenedBox?.sheet.cells.Width?.formula).toBe('3.75 in');
    expect(reopenedBox?.text).toEqual([{ text: 'Updated Text', cp: 0, pp: 0 }]);

    // Logo ForeignData still resolves after round-trip
    const reopenedLogo = reopened.pages[0].shapes.find((s) => s.id === 2);
    expect(reopenedLogo?.foreignData?.dataUrl).toBe(logoShape?.foreignData?.dataUrl);
  });

  it('round-trips a .vssx stencil with masters and no pages', async () => {
    const stencilDoc = createDocument({
      title: 'Network Shapes',
      fileName: 'Network.vssx',
      sourceFormat: 'vssx',
      pages: [],
      masters: {
        1: createMaster({
          id: 1,
          name: 'Router',
          nameU: 'Router',
          prompt: 'Drag router onto diagram',
          shapes: [
            createShape({
              id: 1,
              name: 'RouterBody',
              width: 1,
              height: 1,
              geometry: 'ellipse',
              text: 'R',
            }),
          ],
        }),
      },
    });

    const bytes = await writeVsdx(stencilDoc, { format: 'vssx' });
    const pkg = await OpcPackage.fromBytes(bytes);
    expect(pkg.getContentTypes().overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSSX);
    expect(pkg.hasPart('visio/pages/pages.xml')).toBe(false);
    expect(pkg.hasPart('visio/masters/masters.xml')).toBe(true);

    const { document: readBack, warnings } = await readVsdx(bytes, {
      fileName: 'Network.vssx',
    });
    expect(warnings).toEqual([]);
    expect(readBack.metadata.sourceFormat).toBe('vssx');
    expect(readBack.pages).toEqual([]);
    expect(readBack.masters[1]?.name).toBe('Router');
    expect(readBack.masters[1]?.shapes[0]?.sheet.sections['Geometry:0']?.rows[0]?.type).toBe(
      'Ellipse',
    );
  });

  it('preserves macro-enabled content type when explicitly exporting .vsdm', async () => {
    const doc = createDocument({
      title: 'MacroExport',
      fileName: 'MacroExport.vsdm',
    });

    const bytes = await writeVsdx(doc, { format: 'vsdm' });
    const pkg = await OpcPackage.fromBytes(bytes);
    expect(pkg.getContentTypes().overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSDM);

    pkg.setBinary('visio/vbaProject.bin', OPAQUE_VBA_BYTES, CONTENT_TYPE_VBA);
    pkg.addRelationship('visio/document.xml', REL_TYPE_VBA, 'vbaProject.bin');
    const withVba = await pkg.toBytes();

    const { document: opened } = await readVsdx(withVba, { fileName: 'MacroExport.vsdm' });
    // Even without explicit format option, presence of vbaProject.bin keeps .vsdm content type
    const resaved = await writeVsdx(opened);
    const resavedPkg = await OpcPackage.fromBytes(resaved);
    expect(resavedPkg.getContentTypes().overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSDM);
    expect(resavedPkg.getBinary('visio/vbaProject.bin')).toEqual(OPAQUE_VBA_BYTES);
  });

  it('records warnings without throwing on malformed optional parts and defensively copies input bytes', async () => {
    const doc = createDocument({ title: 'Resilient' });
    const bytes = await writeVsdx(doc);
    const pkg = await OpcPackage.fromBytes(bytes);
    pkg.setText('docProps/core.xml', '<cp:coreProperties><broken></cp:coreProperties>');
    const brokenBytes = await pkg.toBytes();
    const snapshot = new Uint8Array(brokenBytes);

    const { document: opened, warnings } = await readVsdx(brokenBytes, {
      fileName: 'Resilient.vsdx',
    });
    expect(warnings.length).toBeGreaterThan(0);
    expect(warnings.some((w) => w.includes('docProps/core.xml'))).toBe(true);
    expect(opened.pages).toHaveLength(1);

    // Mutate caller buffer; rawOpcArchive must remain unaffected
    brokenBytes[0] ^= 0xff;
    expect(opened.rawOpcArchive).toEqual(snapshot);
  });

  it('rebuilds a clean archive when preserveRawArchive is false', async () => {
    const doc = createDocument({ title: 'CleanSave' });
    const bytes = await writeVsdx(doc);
    const pkg = await OpcPackage.fromBytes(bytes);
    pkg.setBinary('visio/vbaProject.bin', OPAQUE_VBA_BYTES, CONTENT_TYPE_VBA);
    const withExtra = await pkg.toBytes();

    const { document: opened } = await readVsdx(withExtra);
    const cleanBytes = await writeVsdx(opened, { preserveRawArchive: false, format: 'vsdx' });
    const cleanPkg = await OpcPackage.fromBytes(cleanBytes);
    expect(cleanPkg.hasPart('visio/vbaProject.bin')).toBe(false);
  });
});
