import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { formatDimensionMeasurement } from '@/core/document/dimensions';
import { createCell, createDocument, createPage, createShape } from '@/core/document/factory';
import { formatAutoSaveFileName } from '@/core/formats/autoSave';
import { buildShapeTextLayout } from '@/core/formats/print/pdfExport';
import { computePrintTiles, resolvePaperKindForSize } from '@/core/formats/print/tiling';
import { readVsdx } from '@/core/formats/vsdx/reader';
import { writeVsdx } from '@/core/formats/vsdx/writer';
import { ShapeSheetEvaluator } from '@/core/shapesheet/evaluator';
import {
  applyCharFormatToShapeRange,
  getCharStyleSummaryAtRange,
  updateRichTextPreservingRuns,
} from '@/core/shapesheet/richText';
import { createSheetInfoMaster, createSheetTitleMaster } from '@/core/stencils/sheetBasicsMasters';
import {
  exportStencilToVssx,
  instantiateMaster,
  isSectionDividerMaster,
  loadStencilFromBytes,
} from '@/core/stencils/stencilManager';
import { DRAWING_SCALE_PRESETS, detectPageRulerSpec } from '@/core/units/drawingScale';
import { useEditorStore } from '@/store/useEditorStore';
import { getAutoSaveSnapshotKey } from '@/utils/autoSaveStorage';
import { supportsFileSystemAccess } from '@/utils/fileSystemAccess';

describe('Pass 10 regressions — Export, Stencils, Bulk Perf, Rich Text, Wrapping & AutoSave', () => {
  it('writes inline <PageSheet> inside pages.xml (not pageN.xml) with Tabloid Landscape and Auto-Size off', async () => {
    const page = createPage({ id: 1, name: 'Sheet-1', width: 17, height: 11 });
    page.sheet.cells.PaperKind = createCell('PaperKind', resolvePaperKindForSize('tabloid', 'landscape'), { unit: 'NUM' });
    page.sheet.cells.PrintPageOrientation = createCell('PrintPageOrientation', 2, { unit: 'NUM' });
    page.sheet.cells.DrawingSizeType = createCell('DrawingSizeType', 2, { unit: 'NUM' });
    page.sheet.cells.DrawingResizeType = createCell('DrawingResizeType', 2, { unit: 'NUM' });

    const doc = createDocument({ title: 'ExportCheck', fileName: 'ExportCheck.vsdx', pages: [page] });
    const bytes = await writeVsdx(doc, { preserveRawArchive: false });

    const zip = await JSZip.loadAsync(bytes);
    const pagesXml = await zip.file('visio/pages/pages.xml')!.async('string');
    const page1Xml = await zip.file('visio/pages/page1.xml')!.async('string');
    const docXml = await zip.file('visio/document.xml')!.async('string');

    expect(pagesXml).toContain('<PageSheet');
    expect(pagesXml).toContain("PaperKind");
    expect(pagesXml).toContain("PrintPageOrientation");
    expect(pagesXml).toContain("DrawingSizeType");
    expect(pagesXml).toContain("DrawingResizeType");
    expect(pagesXml.indexOf('<PageSheet')).toBeLessThan(pagesXml.indexOf('<Rel '));
    expect(page1Xml).not.toContain('<PageSheet');
    expect(docXml).toContain('<DocumentSettings');

    const reloaded = await readVsdx(bytes, { fileName: 'ExportCheck.vsdx' });
    expect(reloaded.warnings).toEqual([]);
    const rp = reloaded.document.pages[0].sheet.cells;
    expect(rp.PageWidth?.numericValue).toBeCloseTo(17, 4);
    expect(rp.PageHeight?.numericValue).toBeCloseTo(11, 4);
    expect(rp.PaperKind?.numericValue).toBe(4);
    expect(rp.PrintPageOrientation?.numericValue).toBe(2);
    expect(rp.DrawingSizeType?.numericValue).toBe(2);
    expect(rp.DrawingResizeType?.numericValue).toBe(2);
  });

  it('normalizes PaperKind=3 on a 17x11 landscape page to PaperKind=4 during .vsdx export', async () => {
    const page = createPage({ id: 0, name: 'Landscape', width: 17, height: 11 });
    page.sheet.cells.PaperKind = createCell('PaperKind', 3, { unit: 'NUM' });
    const doc = createDocument({ pages: [page] });
    const bytes = await writeVsdx(doc, { preserveRawArchive: false });
    const reloaded = await readVsdx(bytes, { fileName: 'Norm.vsdx' });
    expect(reloaded.document.pages[0].sheet.cells.PaperKind?.numericValue).toBe(4);
    expect(reloaded.document.pages[0].sheet.cells.PrintPageOrientation?.numericValue).toBe(2);
  });

  it('snaps Sheet Info & Sheet Title to their formula corners on drop', () => {
    const page = createPage({ id: 0, name: 'Page-1', width: 17, height: 11 });
    const doc = createDocument({ pages: [page] });
    const title = instantiateMaster(doc, page, createSheetTitleMaster(), { pinX: 4, pinY: 4 }).shape;
    page.shapes.push(title);
    const info = instantiateMaster(doc, page, createSheetInfoMaster(), { pinX: 6, pinY: 6 }).shape;
    page.shapes.push(info);

    const ev = new ShapeSheetEvaluator();
    ev.evaluateDocument(doc);

    expect(title.sheet.cells.PinX?.numericValue).toBeCloseTo(8.5, 4);
    expect(title.sheet.cells.PinY?.numericValue).toBeCloseTo(10.25, 4);
    expect(title.sheet.cells.Width?.numericValue).toBeCloseTo(17, 4);

    const infoW = info.sheet.cells.Width?.numericValue ?? 3.125;
    const infoH = info.sheet.cells.Height?.numericValue ?? 2.125;
    expect(info.sheet.cells.PinX?.numericValue).toBeCloseTo(17 - infoW / 2, 4);
    expect(info.sheet.cells.PinY?.numericValue).toBeCloseTo(infoH / 2, 4);
  });

  it('auto-updates Sheet Info PAGENUMBER/PAGECOUNT and metadata fields across pages', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    store.updateDocumentMetadata({
      category: '12 WING',
      title: '126.200 MHz TWR',
      subject: 'FIG 2-02',
    });

    const getInfoField = (pageIdx: number, rowIdx: number): string | undefined => {
      const p = useEditorStore.getState().doc.pages[pageIdx];
      const infoGroup = p.shapes.find((s) => s.type === 'Group' && s.shapes.length === 1);
      const child = infoGroup?.shapes[0];
      return child?.sheet.sections.Field?.rows.find((r) => r.index === rowIdx)?.cells.Value?.value;
    };

    expect(getInfoField(0, 0)).toBe('12 WING');
    expect(getInfoField(0, 1)).toBe('126.200 MHz TWR');
    expect(getInfoField(0, 2)).toBe('FIG 2-02');
    expect(getInfoField(0, 3)).toBe('1');
    expect(getInfoField(0, 4)).toBe('1');

    // Add Page-2 -> inherits Tabloid Landscape + updates Page-1 PAGECOUNT to 2
    store.addPage();
    expect(useEditorStore.getState().doc.pages).toHaveLength(2);
    expect(useEditorStore.getState().doc.pages[1].sheet.cells.PageWidth?.numericValue).toBeCloseTo(17, 4);
    expect(useEditorStore.getState().doc.pages[1].sheet.cells.PaperKind?.numericValue).toBe(4);
    expect(getInfoField(0, 4)).toBe('2');

    // Delete Page-2 -> Page-1 PAGECOUNT reverts to 1
    const p2Id = useEditorStore.getState().doc.pages[1].id;
    store.deletePage(p2Id);
    expect(getInfoField(0, 4)).toBe('1');
  });

  it('batchUpdateShapeCells updates 1,500 shapes in a single fast undoable step', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const page = structuredClone(useEditorStore.getState().doc.pages[0]);
    for (let i = 0; i < 1500; i++) {
      page.shapes.push(
        createShape({
          id: 1000 + i,
          pinX: (i % 50) * 0.3,
          pinY: Math.floor(i / 50) * 0.3,
          width: 0.2,
          height: 0.2,
        }),
      );
    }
    useEditorStore.setState((s) => ({
      doc: { ...s.doc, pages: [page, ...s.doc.pages.slice(1)] },
    }));

    const patches = Array.from({ length: 1500 }, (_, i) => ({
      shapeId: 1000 + i,
      cellName: 'LineColor',
      rawValue: '#FF0000',
      formula: '#FF0000',
      unit: 'COLOR',
    }));

    const t0 = performance.now();
    useEditorStore.getState().batchUpdateShapeCells('Bulk Red', patches);
    const elapsed = performance.now() - t0;

    expect(elapsed).toBeLessThan(1500);
    const pAfter = useEditorStore.getState().doc.pages[0];
    expect(pAfter.shapes.find((s) => s.id === 1000)?.sheet.cells.LineColor?.value).toBe('#FF0000');
    expect(pAfter.shapes.find((s) => s.id === 2499)?.sheet.cells.LineColor?.value).toBe('#FF0000');

    useEditorStore.getState().undo();
    const pUndo = useEditorStore.getState().doc.pages[0];
    expect(pUndo.shapes.find((s) => s.id === 2499)?.sheet.cells.LineColor?.value).not.toBe('#FF0000');
  });

  it('character-breaks unbroken long words inside narrow text boxes', () => {
    const shape = createShape({
      id: 1,
      width: 1,
      height: 1,
      text: 'SUPERCALIFRAGILISTICEXPIALIDOCIOUS',
    });
    const doc = createDocument({ pages: [createPage({ id: 0, name: 'Wrap', width: 8.5, height: 11 })] });
    doc.pages[0].shapes.push(shape);

    const layout = buildShapeTextLayout(doc, shape, 96, 96, 96);
    expect(layout).not.toBeNull();
    expect(layout!.lines.length).toBeGreaterThanOrEqual(2);
    for (const line of layout!.lines) {
      expect(line.lineWidthPx).toBeLessThanOrEqual(96);
    }
  });

  it('formats highlighted text ranges independently and preserves runs on edit', () => {
    const shape = createShape({ id: 1, width: 3, height: 1, text: 'Hello Visio World' });
    const doc = createDocument({ pages: [createPage({ id: 0, name: 'RT', width: 8.5, height: 11 })] });
    doc.pages[0].shapes.push(shape);

    const res = applyCharFormatToShapeRange(doc, shape, 6, 11, {
      toggleStyleBit: 1,
      color: '#FF0000',
      sizePt: 18,
    });
    expect(res.runs.map((r) => r.text).join('')).toBe('Hello Visio World');
    expect(res.runs.length).toBe(3);

    shape.text = res.runs;
    shape.sheet.sections.Character = { name: 'Character', cells: {}, rows: res.charRows };

    const mid = getCharStyleSummaryAtRange(doc, shape, 7, 10);
    expect(mid.styleBits & 1).toBe(1);
    expect(mid.color.toUpperCase()).toBe('#FF0000');
    expect(mid.sizePt).toBeCloseTo(18, 1);

    const head = getCharStyleSummaryAtRange(doc, shape, 1, 3);
    expect(head.styleBits & 1).toBe(0);

    const edited = updateRichTextPreservingRuns(res.runs, 'Hello Visio Pro World');
    expect(edited.map((r) => r.text).join('')).toBe('Hello Visio Pro World');
    expect(edited[0].cp).toBe(res.runs[0].cp);
  });

  it('appends [AutoSave] once without duplicating existing [AutoSave] tag', () => {
    expect(formatAutoSaveFileName('Diagram1.vsdx')).toBe('Diagram1 [AutoSave].vsdx');
    expect(formatAutoSaveFileName('Diagram1 [AutoSave].vsdx')).toBe('Diagram1 [AutoSave].vsdx');
    expect(formatAutoSaveFileName('diagram1 [autosave].vsd', 'vsdx')).toBe('diagram1 [autosave].vsdx');
    expect(formatAutoSaveFileName('')).toBe('Drawing1 [AutoSave].vsdx');
  });

  it('auto-selects Details tab on new/open and sets default SITE NAME / SHEET NAME / FIG 0-00', async () => {
    const store = useEditorStore.getState();
    store.setActiveInspectorTab('panExplorer');
    store.newDocument('blank');

    const blank = useEditorStore.getState();
    expect(blank.activeInspectorTab).toBe('details');
    expect(blank.doc.metadata.category).toBe('SITE NAME');
    expect(blank.doc.metadata.title).toBe('SHEET NAME');
    expect(blank.doc.metadata.subject).toBe('FIG 0-00');

    const infoGroup = blank.doc.pages[0].shapes.find((s) => s.type === 'Group' && s.shapes.length === 1);
    const fields = infoGroup?.shapes[0]?.sheet.sections.Field?.rows ?? [];
    expect(fields.find((r) => r.index === 0)?.cells.Value?.value).toBe('SITE NAME');
    expect(fields.find((r) => r.index === 1)?.cells.Value?.value).toBe('SHEET NAME');
    expect(fields.find((r) => r.index === 2)?.cells.Value?.value).toBe('FIG 0-00');

    const bytes = await blank.saveDocumentBytes('vsdx');
    store.setActiveInspectorTab('panExplorer');
    await store.openFileBytes(bytes, 'Reopened.vsdx');
    expect(useEditorStore.getState().activeInspectorTab).toBe('details');
  });

  it('updates dimensions and rulers live for Document Setup orientation, size, Imperial scale & Metric UoM', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');

    const dimStencil = useEditorStore.getState().stencils.find((s) => s.id === 'builtin-dimensioning')!;
    const horizMaster = dimStencil.masters.find((m) => m.name === 'Horizontal Dimension')!;
    const dim = store.dropMaster(horizMaster, 5, 5)!;
    // Set exact 2-inch horizontal span
    store.updateConnectorEndpoint(dim.id, 'begin', { x: 4, y: 5 });
    store.updateConnectorEndpoint(dim.id, 'end', { x: 6, y: 5 });

    const pageId = useEditorStore.getState().activePageId;

    // Flip to Portrait 11x17
    store.updatePageDocumentSetup(pageId, {
      pageWidthIn: 11,
      pageHeightIn: 17,
      paperKind: resolvePaperKindForSize('tabloid', 'portrait'),
      orientation: 1,
      drawingSizeType: 2,
    });
    let page = useEditorStore.getState().doc.pages[0];
    expect(page.sheet.cells.PageWidth?.numericValue).toBeCloseTo(11, 4);
    expect(page.sheet.cells.PageHeight?.numericValue).toBeCloseTo(17, 4);
    expect(page.sheet.cells.PaperKind?.numericValue).toBe(3);

    // Apply Imperial 1" = 1' scale -> 2" measures 2' 0"
    const imp1to12 = DRAWING_SCALE_PRESETS.find((p) => p.id === '1in=1ft')!;
    store.updatePageDocumentSetup(pageId, {
      pageScaleIn: imp1to12.pageScaleIn,
      pageScaleFormula: imp1to12.pageScaleFormula,
      pageScaleUnit: imp1to12.pageScaleUnit,
      drawingScaleIn: imp1to12.drawingScaleIn,
      drawingScaleFormula: imp1to12.drawingScaleFormula,
      drawingScaleUnit: imp1to12.drawingScaleUnit,
      drawingScaleType: imp1to12.drawingScaleType,
      syncDimensionUnits: imp1to12.defaultDimensionUnit,
    });
    page = useEditorStore.getState().doc.pages[0];
    let dimShape = page.shapes.find((s) => s.id === dim.id)!;
    expect(detectPageRulerSpec(page).label).toBe('ft');
    expect(formatDimensionMeasurement(useEditorStore.getState().doc, page, dimShape)).toMatch(/2'/);

    // Switch to Metric 1:1 (cm) -> 2" = 5.08 cm
    const metric1to1 = DRAWING_SCALE_PRESETS.find((p) => p.id === '1:1-metric')!;
    store.updatePageDocumentSetup(pageId, {
      pageScaleIn: metric1to1.pageScaleIn,
      pageScaleFormula: metric1to1.pageScaleFormula,
      pageScaleUnit: metric1to1.pageScaleUnit,
      drawingScaleIn: metric1to1.drawingScaleIn,
      drawingScaleFormula: metric1to1.drawingScaleFormula,
      drawingScaleUnit: metric1to1.drawingScaleUnit,
      drawingScaleType: metric1to1.drawingScaleType,
      syncDimensionUnits: metric1to1.defaultDimensionUnit,
    });
    page = useEditorStore.getState().doc.pages[0];
    dimShape = page.shapes.find((s) => s.id === dim.id)!;
    expect(detectPageRulerSpec(page).label).toBe('cm');
    expect(formatDimensionMeasurement(useEditorStore.getState().doc, page, dimShape)).toBe('5.08 cm');

    // Switch to Metric 1:100 (m) -> 2" * 100 = 5.08 m
    const metric1to100 = DRAWING_SCALE_PRESETS.find((p) => p.id === '1:100')!;
    store.updatePageDocumentSetup(pageId, {
      pageScaleIn: metric1to100.pageScaleIn,
      pageScaleFormula: metric1to100.pageScaleFormula,
      pageScaleUnit: metric1to100.pageScaleUnit,
      drawingScaleIn: metric1to100.drawingScaleIn,
      drawingScaleFormula: metric1to100.drawingScaleFormula,
      drawingScaleUnit: metric1to100.drawingScaleUnit,
      drawingScaleType: metric1to100.drawingScaleType,
      syncDimensionUnits: metric1to100.defaultDimensionUnit,
    });
    page = useEditorStore.getState().doc.pages[0];
    dimShape = page.shapes.find((s) => s.id === dim.id)!;
    expect(detectPageRulerSpec(page).label).toBe('m');
    expect(formatDimensionMeasurement(useEditorStore.getState().doc, page, dimShape)).toBe('5.08 m');
  });

  it('defaults blank sheets to Fit to Sheet (1x1) and duplicates settings + Title/Sheet Info on addPage()', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');

    const p1 = useEditorStore.getState().doc.pages[0];
    expect(p1.sheet.cells.PrintFitOnPages?.numericValue).toBe(1);
    expect(p1.sheet.cells.PrintPagesAcross?.numericValue).toBe(1);
    expect(p1.sheet.cells.PrintPagesDown?.numericValue).toBe(1);
    const p1Plan = computePrintTiles(p1);
    expect(p1Plan.cols).toBe(1);
    expect(p1Plan.rows).toBe(1);
    expect(p1Plan.tiles).toHaveLength(1);

    // Customize Page-1 settings before adding Page-2
    store.updatePageCell(p1.id, 'PageLeftMargin', '0.5', '0.5 in');
    store.addPage();

    const state = useEditorStore.getState();
    expect(state.doc.pages).toHaveLength(2);
    const p2 = state.doc.pages[1];
    expect(p2.sheet.cells.PageWidth?.numericValue).toBeCloseTo(17, 4);
    expect(p2.sheet.cells.PageHeight?.numericValue).toBeCloseTo(11, 4);
    expect(p2.sheet.cells.PaperKind?.numericValue).toBe(4);
    expect(p2.sheet.cells.PrintPageOrientation?.numericValue).toBe(2);
    expect(p2.sheet.cells.PrintFitOnPages?.numericValue).toBe(1);
    expect(p2.sheet.cells.PageLeftMargin?.numericValue).toBeCloseTo(0.5, 4);
    expect(p2.shapes).toHaveLength(2);

    const getFieldVal = (pageIdx: number, rowIdx: number) => {
      const p = useEditorStore.getState().doc.pages[pageIdx];
      const infoGroup = p.shapes.find((s) => s.type === 'Group' && s.shapes.length === 1);
      return infoGroup?.shapes[0]?.sheet.sections.Field?.rows.find((r) => r.index === rowIdx)?.cells.Value?.value;
    };
    expect(getFieldVal(0, 3)).toBe('1');
    expect(getFieldVal(0, 4)).toBe('2');
    expect(getFieldVal(1, 3)).toBe('2');
    expect(getFieldVal(1, 4)).toBe('2');

    // Undo cleanly removes Page-2 and restores Page-1 count to 1
    store.undo();
    expect(useEditorStore.getState().doc.pages).toHaveLength(1);
    expect(getFieldVal(0, 4)).toBe('1');
  });

  it('moves Sheet Info to bottom-left and rotates 90 deg CW in Portrait, returning to bottom-right in Landscape', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const pageId = useEditorStore.getState().activePageId;

    const getInfoGroup = () => {
      const p = useEditorStore.getState().doc.pages[0];
      return p.shapes.find((s) => s.type === 'Group' && s.shapes.length === 1)!;
    };

    // Landscape 17 x 11: bottom-right, unrotated (0 rad)
    let info = getInfoGroup();
    let w = info.sheet.cells.Width?.numericValue ?? 0;
    let h = info.sheet.cells.Height?.numericValue ?? 0;
    expect(info.sheet.cells.PinX?.numericValue).toBeCloseTo(17 - w / 2, 4);
    expect(info.sheet.cells.PinY?.numericValue).toBeCloseTo(h / 2, 4);
    expect(info.sheet.cells.Angle?.numericValue ?? 0).toBeCloseTo(0, 4);

    // Print tiling reports exact Landscape Tabloid paper dimensions
    let plan = computePrintTiles(useEditorStore.getState().doc.pages[0]);
    expect(plan.paperWidth).toBeCloseTo(17, 4);
    expect(plan.paperHeight).toBeCloseTo(11, 4);

    // Switch to Portrait 11 x 17: bottom-left, rotated 90 deg CW (-PI/2 rad)
    store.updatePageDocumentSetup(pageId, {
      pageWidthIn: 11,
      pageHeightIn: 17,
      paperKind: resolvePaperKindForSize('tabloid', 'portrait'),
      orientation: 1,
      drawingSizeType: 2,
    });
    info = getInfoGroup();
    w = info.sheet.cells.Width?.numericValue ?? 0;
    h = info.sheet.cells.Height?.numericValue ?? 0;
    expect(info.sheet.cells.PinX?.numericValue).toBeCloseTo(h / 2, 4);
    expect(info.sheet.cells.PinY?.numericValue).toBeCloseTo(w / 2, 4);
    expect(info.sheet.cells.Angle?.numericValue).toBeCloseTo(-Math.PI / 2, 4);

    plan = computePrintTiles(useEditorStore.getState().doc.pages[0]);
    expect(plan.paperWidth).toBeCloseTo(11, 4);
    expect(plan.paperHeight).toBeCloseTo(17, 4);

    // Switch back to Landscape 17 x 11: restored to bottom-right, 0 rad
    store.updatePageDocumentSetup(pageId, {
      pageWidthIn: 17,
      pageHeightIn: 11,
      paperKind: resolvePaperKindForSize('tabloid', 'landscape'),
      orientation: 2,
      drawingSizeType: 2,
    });
    info = getInfoGroup();
    expect(info.sheet.cells.PinX?.numericValue).toBeCloseTo(17 - w / 2, 4);
    expect(info.sheet.cells.PinY?.numericValue).toBeCloseTo(h / 2, 4);
    expect(info.sheet.cells.Angle?.numericValue ?? 0).toBeCloseTo(0, 4);
  });

  it('exports valid Visio XML for dashed lines, 1pt LineWeight, RGB colors, and StyleSheet IDs (2=None, 10=Guide)', async () => {
    const page = createPage({ id: 1, name: 'Lines', width: 17, height: 11 });
    const dashedLine = createShape({
      id: 20,
      name: 'Dashed1Pt',
      geometry: 'line',
      pinX: 5,
      pinY: 5,
      width: 4,
      height: 0,
      lineColor: '#FF0000',
      lineWeightPt: 1,
      cells: {
        LinePattern: createCell('LinePattern', 2, { unit: 'NUM', formula: '2' }),
        LineColor: createCell('LineColor', '#FF0000', { unit: 'COLOR', formula: '#FF0000' }),
        Angle: createCell('Angle', 0, { unit: 'RAD', formula: '0 rad' }),
      },
    });
    const themedWeightShape = createShape({
      id: 21,
      name: 'ThemedWeight',
      geometry: 'rect',
      pinX: 10,
      pinY: 5,
      width: 2,
      height: 1,
      cells: {
        LineWeight: createCell('LineWeight', 1 / 72, {
          formula: 'THEMEVAL("LineWeight",0.013888888888889DT)',
        }),
        LinePattern: createCell('LinePattern', 23, { unit: 'NUM', formula: '23' }),
      },
    });
    page.shapes.push(dashedLine, themedWeightShape);

    const doc = createDocument({ title: 'LineExport', fileName: 'LineExport.vsdx', pages: [page] });
    expect(doc.styleSheets[2]?.nameU).toBe('None');
    expect(doc.styleSheets[2]?.sheet.cells.LinePattern?.numericValue).toBe(0);
    expect(doc.styleSheets[10]?.nameU).toBe('Guide');
    expect(doc.styleSheets[10]?.sheet.cells.LinePattern?.numericValue).toBe(2);

    const bytes = await writeVsdx(doc, { preserveRawArchive: false });
    const zip = await JSZip.loadAsync(bytes);
    const page1Xml = await zip.file('visio/pages/page1.xml')!.async('string');
    const docXml = await zip.file('visio/document.xml')!.async('string');

    // No invalid internal Visio units leaked into exported XML
    expect(page1Xml).not.toContain('U="NUM"');
    expect(page1Xml).not.toContain('U="COLOR"');
    expect(page1Xml).not.toContain('U="RAD"');

    // Dashed line pattern & 1PT weight & RGB formula preserved cleanly
    expect(page1Xml).toMatch(/<Cell N="LinePattern" V="2" F="2"\/>/);
    expect(page1Xml).toMatch(/<Cell N="LinePattern" V="23" F="23"\/>/);
    expect(page1Xml).toMatch(/<Cell N="LineColor" V="#FF0000" F="RGB\(255,0,0\)"\/>/);
    expect(page1Xml).toMatch(/<Cell N="LineWeight" V="0\.013888888\d*" U="PT" F="1PT"\/>/);

    // Unbacked THEMEVAL("LineWeight", ...) replaced with concrete 1PT in fresh archive
    expect(page1Xml).not.toContain('THEMEVAL("LineWeight"');

    // DefaultGuideStyle references StyleSheet 10 (Guide)
    expect(docXml).toContain('DefaultGuideStyle="10"');
    expect(docXml).toMatch(/<StyleSheet ID="2" Name="None"/);
    expect(docXml).toMatch(/<StyleSheet ID="10" Name="Guide"/);
  });

  it('applies all 7 Shape Style templates preserving no-line and no-fill shapes and handles Undo cleanly', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');

    // 1. Borderless, no-fill text box
    const textBox = createShape({
      id: 50,
      name: 'PlainText',
      geometry: 'rect',
      pinX: 3,
      pinY: 3,
      width: 2,
      height: 1,
      text: 'Label Only',
      cells: {
        LinePattern: createCell('LinePattern', 0, { unit: 'NUM', formula: '0' }),
        FillPattern: createCell('FillPattern', 0, { unit: 'NUM', formula: '0' }),
        LineWeight: createCell('LineWeight', 0, { unit: 'PT', formula: '0PT' }),
      },
    });
    // 2. Solid filled box with visible line
    const solidBox = createShape({
      id: 51,
      name: 'SolidBox',
      geometry: 'rect',
      pinX: 7,
      pinY: 3,
      width: 2,
      height: 1,
      text: 'Equip',
      fillForegnd: '#FFFFFF',
      lineColor: '#000000',
      lineWeightPt: 1,
      cells: {
        LinePattern: createCell('LinePattern', 1, { unit: 'NUM', formula: '1' }),
        FillPattern: createCell('FillPattern', 1, { unit: 'NUM', formula: '1' }),
      },
    });
    // 3. 1-D connector (no fill)
    const conn = createShape({
      id: 52,
      name: 'Conn1D',
      geometry: 'line',
      pinX: 10,
      pinY: 3,
      width: 2,
      height: 0,
      lineColor: '#000000',
      lineWeightPt: 1,
      cells: {
        ObjType: createCell('ObjType', 2, { unit: 'NUM' }),
        LinePattern: createCell('LinePattern', 1, { unit: 'NUM', formula: '1' }),
        FillPattern: createCell('FillPattern', 0, { unit: 'NUM', formula: '0' }),
      },
    });
    // 4. Group with nested visible child
    const nestedChild = createShape({
      id: 54,
      name: 'ChildBox',
      geometry: 'rect',
      pinX: 1,
      pinY: 0.5,
      width: 1,
      height: 0.5,
      text: 'Sub',
      fillForegnd: '#FFFFFF',
      lineColor: '#000000',
      lineWeightPt: 1,
      cells: {
        LinePattern: createCell('LinePattern', 1, { unit: 'NUM', formula: '1' }),
        FillPattern: createCell('FillPattern', 1, { unit: 'NUM', formula: '1' }),
      },
    });
    const group = createShape({
      id: 53,
      name: 'GroupBox',
      type: 'Group',
      geometry: 'none',
      pinX: 12,
      pinY: 3,
      width: 2,
      height: 1,
      shapes: [nestedChild],
    });

    store.addShape(textBox);
    store.addShape(solidBox);
    store.addShape(conn);
    store.addShape(group);
    store.selectShapes([50, 51, 52, 53]);

    const templates = [
      { label: 'Default', fill: '#FFFFFF', line: '#000000', text: '#000000', lineF: 'RGB(0,0,0)', fillF: 'RGB(255,255,255)' },
      { label: 'Installing', fill: '#EBF1DF', line: '#00B050', text: '#00B050', lineF: 'RGB(0,176,80)', fillF: 'RGB(235,241,223)' },
      { label: 'Verification', fill: '#C6D8F0', line: '#0070C0', text: '#0070C0', lineF: 'RGB(0,112,192)', fillF: 'RGB(198,216,240)' },
      { label: 'Removal', fill: '#F2DCDA', line: '#FF0000', text: '#FF0000', lineF: 'RGB(255,0,0)', fillF: 'RGB(242,220,218)' },
      { label: 'Outside Agency', fill: '#EAE0D6', line: '#996633', text: '#996633', lineF: 'RGB(153,102,51)', fillF: 'RGB(234,224,214)' },
      { label: 'Future', fill: '#EEEAF2', line: '#8E30A0', text: '#8E30A0', lineF: 'RGB(142,48,160)', fillF: 'RGB(238,234,242)' },
      { label: 'Modified', fill: '#FBE8F7', line: '#FF33CC', text: '#FF33CC', lineF: 'RGB(255,51,204)', fillF: 'RGB(251,232,247)' },
    ];

    const findShape = (id: number) => {
      const p = useEditorStore.getState().doc.pages[0];
      for (const s of p.shapes) {
        if (s.id === id) return s;
        const c = s.shapes.find((ch) => ch.id === id);
        if (c) return c;
      }
      return undefined;
    };

    for (const tpl of templates) {
      store.applyQuickStyle(tpl.fill, tpl.line, tpl.text, tpl.label);

      // Borderless text box: text changes, NEVER gets line or fill
      const tb = findShape(50)!;
      expect(tb.sheet.cells.LinePattern?.numericValue).toBe(0);
      expect(tb.sheet.cells.FillPattern?.numericValue).toBe(0);
      expect(tb.sheet.cells.LineWeight?.numericValue).toBe(0);
      expect(tb.sheet.cells.LineColor).toBeUndefined();
      expect(tb.sheet.cells.FillForegnd).toBeUndefined();
      expect(tb.sheet.sections.Character?.rows[0]?.cells.Color?.value).toBe(tpl.text);
      expect(tb.sheet.sections.Character?.rows[0]?.cells.Color?.formula).toBe(tpl.lineF);

      // Solid box: line, fill, and text all update with RGB formulas
      const sb = findShape(51)!;
      expect(sb.sheet.cells.LineColor?.value).toBe(tpl.line);
      expect(sb.sheet.cells.LineColor?.formula).toBe(tpl.lineF);
      expect(sb.sheet.cells.FillForegnd?.value).toBe(tpl.fill);
      expect(sb.sheet.cells.FillForegnd?.formula).toBe(tpl.fillF);
      expect(sb.sheet.sections.Character?.rows[0]?.cells.Color?.value).toBe(tpl.text);

      // Connector: line updates, NEVER gets fill
      const c = findShape(52)!;
      expect(c.sheet.cells.LineColor?.value).toBe(tpl.line);
      expect(c.sheet.cells.FillPattern?.numericValue).toBe(0);
      expect(c.sheet.cells.FillForegnd).toBeUndefined();

      // Nested group child updates cleanly
      const ch = findShape(54)!;
      expect(ch.sheet.cells.LineColor?.value).toBe(tpl.line);
      expect(ch.sheet.cells.FillForegnd?.value).toBe(tpl.fill);
      expect(ch.sheet.sections.Character?.rows[0]?.cells.Color?.value).toBe(tpl.text);
    }

    // Undo cleanly reverts Modified -> Future
    store.undo();
    expect(findShape(51)!.sheet.cells.LineColor?.value).toBe('#8E30A0');
    expect(findShape(51)!.sheet.cells.FillForegnd?.value).toBe('#EEEAF2');
  });

  it('normalizes AutoSave snapshot keys and degrades File System Access check gracefully in Node', () => {
    expect(getAutoSaveSnapshotKey('  FIG 2-02.VSDX ')).toBe('fig 2-02.vsdx');
    expect(getAutoSaveSnapshotKey('')).toBe('drawing1.vsdx');
    expect(supportsFileSystemAccess()).toBe(false);
  });

  it('defaults AutoSave to enabled and fits 17x11 page inside viewport without scrollbars', () => {
    const store = useEditorStore.getState();
    expect(store.autoSaveEnabled).toBe(true);

    store.newDocument('blank');
    store.fitPageToViewport(1000, 700);
    const { zoom, doc } = useEditorStore.getState();
    const pageW = doc.pages[0].sheet.cells.PageWidth?.numericValue ?? 17;
    const pageH = doc.pages[0].sheet.cells.PageHeight?.numericValue ?? 11;
    // PASTEBOARD_PAD = 40 on each side (80px total)
    expect(pageW * 96 * zoom + 80).toBeLessThanOrEqual(1000);
    expect(pageH * 96 * zoom + 80).toBeLessThanOrEqual(700);
  });

  it('inserts, renames, reorders under section headers, moves cross-stencil, deletes, and round-trips .vssx MasterType=2 headers', async () => {
    const store = useEditorStore.getState();
    const s1 = store.createCustomStencil('Alpha Stencil');
    const s2 = store.createCustomStencil('Beta Stencil');

    store.newDocument('blank');
    const box = createShape({
      id: 77,
      name: 'EquipA',
      geometry: 'rect',
      pinX: 5,
      pinY: 5,
      width: 2,
      height: 1,
    });
    store.addShape(box);
    store.selectShapes([77]);
    store.addSelectedShapeToStencil(s1.id, 'Radio A');

    const header = store.addStencilSectionHeader(s1.id, 'Radios', 0)!;
    expect(isSectionDividerMaster(header)).toBe(true);
    expect(header.name).toBe('--------- RADIOS ---------');
    expect(header.masterType).toBe(2);

    // Move header after shape, then rename
    store.moveStencilMaster(s1.id, header.id, s1.id, 2);
    let updatedS1 = useEditorStore.getState().stencils.find((s) => s.id === s1.id)!;
    expect(updatedS1.masters.map((m) => m.name)).toEqual(['Radio A', '--------- RADIOS ---------']);

    store.renameStencilMaster(s1.id, header.id, 'Receivers');
    updatedS1 = useEditorStore.getState().stencils.find((s) => s.id === s1.id)!;
    expect(updatedS1.masters[1].name).toBe('--------- RECEIVERS ---------');

    // Round-trip via .vssx preserving exact order and MasterType="2" without <Rel>
    const vssxBytes = await exportStencilToVssx(updatedS1);
    const zip = await JSZip.loadAsync(vssxBytes);
    const mastersXml = await zip.file('visio/masters/masters.xml')!.async('string');
    expect(mastersXml).toContain('MasterType="2"');
    const headerIdx = mastersXml.indexOf('--------- RECEIVERS ---------');
    const radioIdx = mastersXml.indexOf('Name="Radio A"');
    expect(radioIdx).toBeGreaterThan(-1);
    expect(headerIdx).toBeGreaterThan(radioIdx);

    const reloaded = await loadStencilFromBytes(vssxBytes, 'Alpha_Stencil.vssx');
    expect(reloaded.stencil.masters.map((m) => m.name)).toEqual([
      'Radio A',
      '--------- RECEIVERS ---------',
    ]);
    expect(reloaded.stencil.masters[1].shapes).toHaveLength(0);
    expect(reloaded.stencil.masters[1].masterType).toBe(2);

    // Cross-stencil drag/drop move and delete
    const radioId = updatedS1.masters[0].id;
    store.moveStencilMaster(s1.id, radioId, s2.id, 0);
    expect(useEditorStore.getState().stencils.find((s) => s.id === s1.id)!.masters).toHaveLength(1);
    expect(useEditorStore.getState().stencils.find((s) => s.id === s2.id)!.masters.map((m) => m.name)).toEqual(['Radio A']);

    store.deleteStencilMaster(s1.id, header.id);
    expect(useEditorStore.getState().stencils.find((s) => s.id === s1.id)!.masters).toHaveLength(0);
  });
});
