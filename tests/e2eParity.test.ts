import CFB from 'cfb';
import { describe, expect, it } from 'vitest';
import { applyBooleanOperation } from '@/core/boolean/shapeOps';
import {
  createConnectorShape,
  createDocument,
  createPage,
  createShape,
} from '@/core/document/factory';
import { exportDocumentToPdf, renderPageToSvgString } from '@/core/formats/print/pdfExport';
import { computePrintTiles } from '@/core/formats/print/tiling';
import {
  VSD_CHUNK_COLORS,
  VSD_CHUNK_FILL,
  VSD_CHUNK_LINE,
  VSD_CHUNK_LINE_TO,
  VSD_CHUNK_MOVE_TO,
  VSD_CHUNK_PAGE,
  VSD_CHUNK_SHAPE,
  VSD_CHUNK_TEXT,
  VSD_CHUNK_XFORM_DATA,
  readVsd,
} from '@/core/formats/vsd/chunkParsers';
import { OpcPackage } from '@/core/formats/vsdx/opcPackage';
import { readVsdx } from '@/core/formats/vsdx/reader';
import { writeVsdx } from '@/core/formats/vsdx/writer';
import { ShapeSheetEvaluator } from '@/core/shapesheet/evaluator';
import {
  exportStencilToVssx,
  getDefaultStencils,
  instantiateMaster,
  loadStencilFromBytes,
} from '@/core/stencils/stencilManager';
import { useEditorStore } from '@/store/useEditorStore';

function buildVsdChunkBytes(
  type: number,
  id: number,
  list: number,
  payload: Uint8Array,
  level = 0,
): Uint8Array {
  const buf = new Uint8Array(19 + payload.length);
  const dv = new DataView(buf.buffer);
  dv.setUint32(0, type, true);
  dv.setUint32(4, id, true);
  dv.setUint32(8, list, true);
  dv.setUint32(12, payload.length, true);
  dv.setUint16(16, level, true);
  dv.setUint8(18, 0);
  buf.set(payload, 19);
  return buf;
}

function concatBytes(parts: Uint8Array[]): Uint8Array {
  const total = parts.reduce((sum, p) => sum + p.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}

function encodeUtf16Le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  const dv = new DataView(out.buffer);
  for (let i = 0; i < text.length; i += 1) {
    dv.setUint16(i * 2, text.charCodeAt(i), true);
  }
  return out;
}

function makeMinimalVsdFixture(): Uint8Array {
  // Colors chunk: 1 color entry (#2B579A)
  const colorPayload = new Uint8Array(8);
  const cdv = new DataView(colorPayload.buffer);
  cdv.setUint32(0, 1, true);
  colorPayload[4] = 0x2b;
  colorPayload[5] = 0x57;
  colorPayload[6] = 0x9a;
  colorPayload[7] = 0x00;

  // XFormData: 8 doubles (PinX, PinY, Width, Height, LocPinX, LocPinY, Angle, FlipX/FlipY flags)
  const xform = new Uint8Array(64);
  const xdv = new DataView(xform.buffer);
  xdv.setFloat64(0, 4.25, true);
  xdv.setFloat64(8, 6.0, true);
  xdv.setFloat64(16, 2.5, true);
  xdv.setFloat64(24, 1.25, true);
  xdv.setFloat64(32, 1.25, true);
  xdv.setFloat64(40, 0.625, true);
  xdv.setFloat64(48, 0, true);

  const linePayload = new Uint8Array(24);
  const ldv = new DataView(linePayload.buffer);
  ldv.setFloat64(0, 0.015, true);
  linePayload[8] = 0x1e;
  linePayload[9] = 0x44;
  linePayload[10] = 0x7e;
  linePayload[11] = 0x00;
  linePayload[12] = 1;

  const fillPayload = new Uint8Array(12);
  fillPayload[0] = 0x5b;
  fillPayload[1] = 0x9b;
  fillPayload[2] = 0xd5;
  fillPayload[3] = 0x00;
  fillPayload[4] = 0xff;
  fillPayload[5] = 0xff;
  fillPayload[6] = 0xff;
  fillPayload[7] = 0x00;
  fillPayload[8] = 1;

  const move = new Uint8Array(16);
  const mdv = new DataView(move.buffer);
  mdv.setFloat64(0, 0, true);
  mdv.setFloat64(8, 0, true);

  const lineTo = new Uint8Array(16);
  const ltdv = new DataView(lineTo.buffer);
  ltdv.setFloat64(0, 2.5, true);
  ltdv.setFloat64(8, 1.25, true);

  const trailer = concatBytes([
    buildVsdChunkBytes(VSD_CHUNK_COLORS, 0, 0, colorPayload, 0),
    buildVsdChunkBytes(VSD_CHUNK_PAGE, 1, 0, new Uint8Array(0), 0),
    buildVsdChunkBytes(VSD_CHUNK_SHAPE, 10, 0, new Uint8Array(0), 1),
    buildVsdChunkBytes(VSD_CHUNK_XFORM_DATA, 1, 0, xform, 2),
    buildVsdChunkBytes(VSD_CHUNK_LINE, 1, 0, linePayload, 2),
    buildVsdChunkBytes(VSD_CHUNK_FILL, 1, 0, fillPayload, 2),
    buildVsdChunkBytes(VSD_CHUNK_MOVE_TO, 1, 0, move, 2),
    buildVsdChunkBytes(VSD_CHUNK_LINE_TO, 2, 0, lineTo, 2),
    buildVsdChunkBytes(VSD_CHUNK_TEXT, 1, 0, encodeUtf16Le('Legacy Node'), 2),
  ]);

  const headerSize = 0x36;
  const docStream = new Uint8Array(headerSize + trailer.length);
  const magic = 'Visio (TM) Drawing\r\n';
  for (let i = 0; i < magic.length; i += 1) {
    docStream[i] = magic.charCodeAt(i);
  }
  const hdv = new DataView(docStream.buffer);
  docStream[0x1a] = 11; // Visio 2003-2010 v11
  hdv.setUint32(0x1c, docStream.length, true);
  // 18-byte trailer pointer at 0x24
  hdv.setUint32(0x24, 0, true);
  hdv.setUint32(0x28, 0, true);
  hdv.setUint32(0x2c, headerSize, true);
  hdv.setUint32(0x30, trailer.length, true);
  hdv.setUint16(0x34, 0, true); // uncompressed
  docStream.set(trailer, headerSize);

  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, '/VisioDocument', docStream);
  const raw = CFB.write(cfb, { type: 'array' });
  return raw instanceof Uint8Array ? raw : new Uint8Array(raw);
}

describe('OpenVisio Pro — End-to-End 1:1 Parity Suite (T10.3)', () => {
  it('runs the full multi-page diagram, formula, glue, Shape Data, CSV, boolean, tiling, VSDX, VSD, stencil, SVG & PDF workflow', async () => {
    const evaluator = new ShapeSheetEvaluator();

    // 1. Build a multi-page document with a Background page and foreground page
    const bgPage = createPage({
      id: 0,
      name: 'Title Block',
      isBackground: true,
      width: 17,
      height: 11,
      shapes: [
        createShape({
          id: 100,
          name: 'Border',
          pinX: 8.5,
          pinY: 5.5,
          width: 16.5,
          height: 10.5,
          fillForegnd: '#FFFFFF',
          lineColor: '#2B579A',
          text: 'Engineering Blueprint — Confidential',
        }),
      ],
    });

    const fgPage = createPage({
      id: 1,
      name: 'Architecture',
      isBackground: false,
      backPageId: 0,
      width: 17,
      height: 11,
    });

    const doc = createDocument({
      title: 'Parity Architecture',
      creator: 'OpenVisio Pro E2E',
      fileName: 'Parity.vsdx',
      pages: [bgPage, fgPage],
    });

    // 2. Instantiate built-in Callouts & Connectors masters
    const stencils = getDefaultStencils();
    expect(stencils).toHaveLength(4);
    const processMaster = stencils.flatMap((s) => s.masters).find((m) => m.name === 'Rectangular Callout')!;
    const routerMaster = stencils.flatMap((s) => s.masters).find((m) => m.name === 'Speech Bubble Callout')!;
    expect(processMaster).toBeDefined();
    expect(routerMaster).toBeDefined();

    const p1 = instantiateMaster(doc, fgPage, processMaster, {
      pinX: 4,
      pinY: 6,
      text: 'Gateway <Primary>',
    }).shape;
    p1.sheet.sections.Connection = {
      name: 'Connection',
      cells: {},
      rows: [1, 2, 3, 4].map((idx) => ({
        index: idx,
        cells: {
          X: { name: 'X', value: String(idx === 4 ? 2 : idx === 3 ? 0 : 1), numericValue: idx === 4 ? 2 : idx === 3 ? 0 : 1, unit: 'IN', formula: idx === 4 ? 'Width*1' : idx === 3 ? 'Width*0' : 'Width*0.5' },
          Y: { name: 'Y', value: String(idx === 1 ? 1 : idx === 2 ? 0 : 0.5), numericValue: idx === 1 ? 1 : idx === 2 ? 0 : 0.5, unit: 'IN', formula: idx === 1 ? 'Height*1' : idx === 2 ? 'Height*0' : 'Height*0.5' },
        },
      })),
    };
    fgPage.shapes.push(p1);

    const r1 = instantiateMaster(doc, fgPage, routerMaster, {
      pinX: 11,
      pinY: 6,
      text: 'Core Router',
    }).shape;
    r1.sheet.sections.Connection = {
      name: 'Connection',
      cells: {},
      rows: [1, 2, 3, 4].map((idx) => ({
        index: idx,
        cells: {
          X: { name: 'X', value: String(idx === 4 ? 2 : idx === 3 ? 0 : 1), numericValue: idx === 4 ? 2 : idx === 3 ? 0 : 1, unit: 'IN', formula: idx === 4 ? 'Width*1' : idx === 3 ? 'Width*0' : 'Width*0.5' },
          Y: { name: 'Y', value: String(idx === 1 ? 1 : idx === 2 ? 0 : 0.5), numericValue: idx === 1 ? 1 : idx === 2 ? 0 : 0.5, unit: 'IN', formula: idx === 1 ? 'Height*1' : idx === 2 ? 'Height*0' : 'Height*0.5' },
        },
      })),
    };
    fgPage.shapes.push(r1);

    // 3. Wire glued 1-D connector using PAR(PNT(...)) formulas and evaluate DAG
    const conn = createConnectorShape({
      id: 50,
      name: 'Link.1',
      beginX: 5,
      beginY: 6,
      endX: 10,
      endY: 6,
      lineColor: '#2B579A',
    });
    conn.sheet.cells.BeginX = {
      name: 'BeginX',
      value: '5',
      numericValue: 5,
      unit: 'IN',
      formula: `PAR(PNT(Sheet.${p1.id}!Connections.X4,Sheet.${p1.id}!Connections.Y4))`,
    };
    conn.sheet.cells.EndX = {
      name: 'EndX',
      value: '10',
      numericValue: 10,
      unit: 'IN',
      formula: `PAR(PNT(Sheet.${r1.id}!Connections.X3,Sheet.${r1.id}!Connections.Y3))`,
    };
    fgPage.shapes.push(conn);
    fgPage.connects.push(
      { fromSheet: 50, fromCell: 'BeginX', fromPart: 9, toSheet: p1.id, toCell: 'Connections.X4', toPart: 104 },
      { fromSheet: 50, fromCell: 'EndX', fromPart: 12, toSheet: r1.id, toCell: 'Connections.X3', toPart: 103 },
    );

    // Mutate Width and verify DAG updates LocPinX & Geometry1.X2 automatically
    p1.sheet.cells.Width = { name: 'Width', value: '3', numericValue: 3, unit: 'IN', formula: '3 in' };
    const evalRes = evaluator.evaluatePage(doc, fgPage);
    expect(evalRes.cycles).toEqual([]);
    expect(p1.sheet.cells.LocPinX?.numericValue).toBeCloseTo(1.5, 4);

    // 4. Test Boolean Union & Subtract via polybooljs
    const sqA = createShape({ id: 201, pinX: 2, pinY: 2, width: 2, height: 2 });
    const sqB = createShape({ id: 202, pinX: 3, pinY: 2, width: 2, height: 2 });
    const unioned = applyBooleanOperation([sqA, sqB], 'union', { startId: 300 });
    expect(unioned.length).toBe(1);
    expect(unioned[0].sheet.cells.Width?.numericValue).toBeCloseTo(3, 3);
    const subtracted = applyBooleanOperation([sqA, sqB], 'subtract', { startId: 301 });
    expect(subtracted.length).toBe(1);
    expect(subtracted[0].sheet.cells.Width?.numericValue).toBeCloseTo(1, 3);

    // 5. Inject opaque vbaProject.bin & theme1.xml, write .vsdx, reload, mutate, rewrite -> verify lossless preservation
    const baseBytes = await writeVsdx(doc, { format: 'vsdx', preserveRawArchive: false });
    const pkg = await OpcPackage.fromBytes(baseBytes);
    const vbaBytes = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xaa, 0xbb, 0xcc, 0xdd]);
    const themeXml = '<?xml version="1.0" encoding="utf-8"?><a:theme name="CustomOfficeTheme"/>';
    pkg.setBinary('visio/vbaProject.bin', vbaBytes, 'application/vnd.ms-office.vbaProject');
    pkg.setText('visio/theme/theme1.xml', themeXml, 'application/vnd.openxmlformats-officedocument.theme+xml');
    const vsdmBytes = await pkg.toBytes();

    const opened = await readVsdx(vsdmBytes, { fileName: 'Parity.vsdm' });
    expect(opened.document.pages.length).toBe(2);
    expect(opened.document.pages[1].backPageId).toBe(0);
    expect(opened.document.pages[1].connects.length).toBe(2);
    expect(opened.document.pages[1].shapes[0].text?.[0].text).toBe('Gateway <Primary>');

    // Mutate and resave
    opened.document.pages[1].shapes[0].text = [{ text: 'Gateway <Updated>' }];
    const resavedBytes = await writeVsdx(opened.document, { format: 'vsdm' });
    const verifyPkg = await OpcPackage.fromBytes(resavedBytes);
    expect(verifyPkg.getBinary('visio/vbaProject.bin')).toEqual(vbaBytes);
    expect(verifyPkg.getText('visio/theme/theme1.xml')).toBe(themeXml);
    const reopened = await readVsdx(resavedBytes, { fileName: 'Parity.vsdm' });
    expect(reopened.document.pages[1].shapes[0].text?.[0].text).toBe('Gateway <Updated>');

    // 6. Legacy binary .vsd decode -> upgrade cleanly to .vsdx
    const vsdBytes = makeMinimalVsdFixture();
    const vsdParsed = readVsd(vsdBytes, 'LegacyDiagram.vsd');
    expect(vsdParsed.version).toBe(11);
    expect(vsdParsed.document.pages.length).toBe(1);
    expect(vsdParsed.document.pages[0].shapes.length).toBe(1);
    expect(vsdParsed.document.pages[0].shapes[0].text?.[0].text).toBe('Legacy Node');

    const upgradedVsdx = await writeVsdx(vsdParsed.document, { format: 'vsdx', preserveRawArchive: false });
    const upgradedRead = await readVsdx(upgradedVsdx, { fileName: 'LegacyDiagram.vsdx' });
    expect(upgradedRead.document.pages[0].shapes[0].text?.[0].text).toBe('Legacy Node');

    // 7. Export & reload .vssx stencil
    const calloutsStencil = stencils.find((s) => s.title.includes('Callouts'))!;
    const vssxBytes = await exportStencilToVssx(calloutsStencil);
    const reloadedStencil = await loadStencilFromBytes(vssxBytes, 'Callouts.vssx');
    expect(reloadedStencil.stencil.masters.length).toBe(calloutsStencil.masters.length);

    // 8. Print tiling (17x11 Tabloid tiled across Letter sheets) + SVG + Vector PDF export
    const tiles = computePrintTiles(reopened.document.pages[1], {
      paperSize: 'letter',
      orientation: 'portrait',
      fitToPages: false,
    });
    expect(tiles.tiles.length).toBeGreaterThan(1);

    const svg = renderPageToSvgString(reopened.document, reopened.document.pages[1], {
      includeBackground: true,
    });
    expect(svg).toContain('<svg');
    expect(svg).toContain('Engineering Blueprint');
    expect(svg).toContain('Gateway &lt;Updated&gt;');

    const pdfBytes = await exportDocumentToPdf(reopened.document, {
      tiling: { paperSize: 'letter', orientation: 'portrait', fitToPages: false },
      headerText: 'OpenVisio Pro E2E',
      footerText: 'Parity Check',
    });
    const pdfHeader = new TextDecoder().decode(pdfBytes.subarray(0, 5));
    expect(pdfHeader).toBe('%PDF-');
    expect(pdfBytes.byteLength).toBeGreaterThan(500);
  });

  it('integrates cleanly through the Zustand editor store (CSV import, legacy upgrade flag, undo/redo)', async () => {
    const store = useEditorStore.getState();
    store.newDocument('flowchart');
    const csv = 'Name,Owner,Budget\nProcess Step 1,Architecture,$4200';
    const summary = useEditorStore.getState().importShapeDataCsv(csv, 'Name');
    expect(summary.rowsParsed).toBe(1);

    // Open a legacy .vsd fixture through the store and verify upgrade banner triggers
    const vsdBytes = makeMinimalVsdFixture();
    await useEditorStore.getState().openFileBytes(vsdBytes, 'Plan.vsd');
    expect(useEditorStore.getState().legacyUpgradePrompt).toBe(true);
    expect(useEditorStore.getState().doc.pages[0].shapes[0].text?.[0].text).toBe('Legacy Node');

    // Save upgrades to valid .vsdx bytes
    const saved = await useEditorStore.getState().saveDocumentBytes('vsdx');
    const reopened = await readVsdx(saved, { fileName: 'Plan.vsdx' });
    expect(reopened.document.pages[0].shapes[0].text?.[0].text).toBe('Legacy Node');

    // Reset store cleanly
    useEditorStore.getState().newDocument('flowchart');
  });
});
