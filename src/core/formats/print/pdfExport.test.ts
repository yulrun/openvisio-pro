import { DOMParser } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import {
  createCell,
  createDocument,
  createPage,
  createShape,
} from '@/core/document/factory';
import { computePrintTiles } from '@/core/formats/print/tiling';
import {
  exportDocumentToPdf,
  exportPageToPngDataUrl,
  renderPageToSvgString,
} from './pdfExport';

function pdfBytesToLatin1(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 1) {
    out += String.fromCharCode(bytes[i]);
  }
  return out;
}

function countPdfPages(bytes: Uint8Array): number {
  const text = pdfBytesToLatin1(bytes);
  // Match leaf page objects `/Type /Page` (excluding `/Type /Pages`)
  const matches = text.match(/\/Type\s*\/Page\b/g);
  return matches ? matches.length : 0;
}

function parseSvgXml(svg: string): ReturnType<DOMParser['parseFromString']> {
  const errors: string[] = [];
  const doc = new DOMParser({
    onError: (_level, msg) => {
      errors.push(msg);
    },
  }).parseFromString(svg, 'image/svg+xml');
  expect(errors).toEqual([]);
  return doc;
}

function createConnectorShape(options: {
  id: number;
  beginX: number;
  beginY: number;
  endX: number;
  endY: number;
  routeStyle?: number;
  beginArrow?: number;
  endArrow?: number;
  linePattern?: number;
  lineColor?: string;
  jumpCode?: number;
  text?: string;
}) {
  return createShape({
    id: options.id,
    name: `Connector.${options.id}`,
    geometry: 'none',
    lineColor: options.lineColor ?? '#2B579A',
    text: options.text,
    cells: {
      ObjType: createCell('ObjType', 2, { unit: 'NUM' }),
      BeginX: createCell('BeginX', options.beginX, { unit: 'IN' }),
      BeginY: createCell('BeginY', options.beginY, { unit: 'IN' }),
      EndX: createCell('EndX', options.endX, { unit: 'IN' }),
      EndY: createCell('EndY', options.endY, { unit: 'IN' }),
      ShapeRouteStyle: createCell('ShapeRouteStyle', options.routeStyle ?? 1, { unit: 'NUM' }),
      BeginArrow: createCell('BeginArrow', options.beginArrow ?? 0, { unit: 'NUM' }),
      EndArrow: createCell('EndArrow', options.endArrow ?? 0, { unit: 'NUM' }),
      LinePattern: createCell('LinePattern', options.linePattern ?? 1, { unit: 'NUM' }),
      ConLineJumpCode: createCell('ConLineJumpCode', options.jumpCode ?? 0, { unit: 'NUM' }),
    },
  });
}

describe('renderPageToSvgString', () => {
  it('emits valid standalone SVG markup with expected viewBox, dimensions, and XML-parsed structure', () => {
    const page = createPage({ id: 1, name: 'Flow', width: 8.5, height: 11 });
    page.shapes.push(
      createShape({
        id: 1,
        name: 'BoxA',
        pinX: 4.25,
        pinY: 5.5,
        width: 2,
        height: 1,
        fillForegnd: '#4472C4',
        lineColor: '#1F3763',
        text: 'Hello World',
      }),
    );
    const doc = createDocument({ pages: [page] });

    const svg = renderPageToSvgString(doc, page, { dpi: 96, showGrid: true });
    expect(svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg"')).toBe(true);
    expect(svg).toContain('viewBox="0 0 816 1056"');
    expect(svg).toContain('width="816"');
    expect(svg).toContain('height="1056"');
    expect(svg).toContain('id="ov-print-grid"');
    expect(svg).toContain('fill="#4472C4"');
    expect(svg).toContain('stroke="#1F3763"');
    expect(svg).toContain('Hello World');

    const xml = parseSvgXml(svg);
    expect(xml.documentElement?.nodeName).toBe('svg');
  });

  it('composites background pages before foreground shapes, respects includeBackground, and guards cycles', () => {
    const bgPage = createPage({ id: 10, name: 'TitleBlock', isBackground: true, width: 10, height: 8 });
    bgPage.shapes.push(
      createShape({
        id: 101,
        name: 'WatermarkShape',
        pinX: 5,
        pinY: 4,
        width: 4,
        height: 1,
        fillForegnd: '#EEEEEE',
        text: 'CONFIDENTIAL',
      }),
    );

    const fgPage = createPage({
      id: 1,
      name: 'Main',
      width: 10,
      height: 8,
      backPageId: 10,
    });
    fgPage.shapes.push(
      createShape({
        id: 201,
        name: 'ForegroundNode',
        pinX: 5,
        pinY: 4,
        width: 2,
        height: 1,
        fillForegnd: '#5B9BD5',
        text: 'MAIN NODE',
      }),
    );

    const doc = createDocument({ pages: [bgPage, fgPage] });

    const withBg = renderPageToSvgString(doc, fgPage);
    const bgIdx = withBg.indexOf('CONFIDENTIAL');
    const fgIdx = withBg.indexOf('MAIN NODE');
    expect(bgIdx).toBeGreaterThan(-1);
    expect(fgIdx).toBeGreaterThan(bgIdx);
    expect(withBg).toContain('data-layer-role="background"');

    const withoutBg = renderPageToSvgString(doc, fgPage, { includeBackground: false });
    expect(withoutBg).not.toContain('CONFIDENTIAL');
    expect(withoutBg).toContain('MAIN NODE');

    // Mutual cycle guard: bgPage -> fgPage -> bgPage
    bgPage.backPageId = fgPage.id;
    const cyclicSvg = renderPageToSvgString(doc, fgPage);
    expect(cyclicSvg).toContain('CONFIDENTIAL');
    expect(cyclicSvg).toContain('MAIN NODE');
    parseSvgXml(cyclicSvg);
  });

  it('omits shapes on hidden layers, skips non-printing layers/guides only when forPrint is set', () => {
    const page = createPage({ id: 1, name: 'Layers', width: 8.5, height: 11 });
    page.sheet.sections.Layer = {
      name: 'Layer',
      cells: {},
      rows: [
        {
          index: 0,
          cells: {
            Name: createCell('Name', 'VisibleLayer', { unit: 'STR' }),
            Visible: createCell('Visible', 1, { unit: 'BOOL' }),
            Print: createCell('Print', 1, { unit: 'BOOL' }),
          },
        },
        {
          index: 1,
          cells: {
            Name: createCell('Name', 'HiddenLayer', { unit: 'STR' }),
            Visible: createCell('Visible', 0, { unit: 'BOOL' }),
            Print: createCell('Print', 1, { unit: 'BOOL' }),
          },
        },
        {
          index: 2,
          cells: {
            Name: createCell('Name', 'NoPrintLayer', { unit: 'STR' }),
            Visible: createCell('Visible', 1, { unit: 'BOOL' }),
            Print: createCell('Print', 0, { unit: 'BOOL' }),
          },
        },
      ],
    };

    page.shapes.push(
      createShape({
        id: 1,
        text: 'SHOW_ME',
        pinX: 2,
        pinY: 2,
        cells: { LayerMember: createCell('LayerMember', '0', { unit: 'STR' }) },
      }),
      createShape({
        id: 2,
        text: 'HIDE_ME',
        pinX: 4,
        pinY: 2,
        cells: { LayerMember: createCell('LayerMember', '1', { unit: 'STR' }) },
      }),
      createShape({
        id: 3,
        text: 'SCREEN_ONLY',
        pinX: 6,
        pinY: 2,
        cells: { LayerMember: createCell('LayerMember', '2', { unit: 'STR' }) },
      }),
      createShape({
        id: 4,
        text: 'NON_PRINT_CELL',
        pinX: 2,
        pinY: 5,
        cells: { NonPrinting: createCell('NonPrinting', 1, { unit: 'BOOL' }) },
      }),
      createShape({
        id: 5,
        type: 'Guide',
        text: 'GUIDE_LINE',
        pinX: 4,
        pinY: 5,
      }),
    );

    const doc = createDocument({ pages: [page] });

    const screenSvg = renderPageToSvgString(doc, page, { forPrint: false });
    const stripTags = (s: string) => s.replace(/<[^>]+>/g, '');
    expect(stripTags(screenSvg)).toContain('SHOW_ME');
    expect(stripTags(screenSvg)).not.toContain('HIDE_ME');
    expect(stripTags(screenSvg)).toContain('SCREEN_ONLY');
    expect(stripTags(screenSvg)).toContain('NON_PRINT_CELL');
    expect(stripTags(screenSvg)).toContain('GUIDE_LINE');

    const printSvg = renderPageToSvgString(doc, page, { forPrint: true });
    expect(stripTags(printSvg)).toContain('SHOW_ME');
    expect(stripTags(printSvg)).not.toContain('HIDE_ME');
    expect(stripTags(printSvg)).not.toContain('SCREEN_ONLY');
    expect(stripTags(printSvg)).not.toContain('NON_PRINT_CELL');
    expect(stripTags(printSvg)).not.toContain('GUIDE_LINE');
  });

  it('escapes XML special characters (<, >, &, ", \') in shape text, headers, and footers', () => {
    const page = createPage({ id: 1, name: 'EscapeTest', width: 8.5, height: 11 });
    page.shapes.push(
      createShape({
        id: 1,
        name: 'Special"Shape<1>',
        pinX: 4,
        pinY: 5,
        width: 3,
        height: 1,
        text: 'A < B & C > D "quoted" \'single\'',
      }),
    );
    const doc = createDocument({ pages: [page] });

    const svg = renderPageToSvgString(doc, page, {
      headerText: 'Title & <Sub>',
      footerText: '© "OpenVisio" & Co.',
    });

    expect(svg).toContain('A &lt; B &amp; C &gt; D &quot;quoted&quot; &apos;single&apos;');
    expect(svg).toContain('Title &amp; &lt;Sub&gt;');
    expect(svg).toContain('&quot;OpenVisio&quot; &amp; Co.');
    parseSvgXml(svg);
  });

  it('renders routed connectors with arrow markers, dash patterns, obstacle avoidance, and line jumps', () => {
    const page = createPage({ id: 1, name: 'Connectors', width: 10, height: 8 });

    // Obstacle centered directly between connector endpoints (1, 4) and (9, 4)
    page.shapes.push(
      createShape({
        id: 1,
        name: 'Obstacle',
        pinX: 5,
        pinY: 4,
        width: 2,
        height: 2,
        fillForegnd: '#FFE699',
      }),
    );

    // Connector 2: routed orthogonally around obstacle with begin/end arrows and dashed stroke
    page.shapes.push(
      createConnectorShape({
        id: 2,
        beginX: 1,
        beginY: 4,
        endX: 9,
        endY: 4,
        routeStyle: 1,
        beginArrow: 1,
        endArrow: 4,
        linePattern: 2,
        lineColor: '#C00000',
        text: 'Flow',
      }),
    );

    // Connector 3: vertical line crossing a straight horizontal connector with line jump enabled
    page.shapes.push(
      createConnectorShape({
        id: 3,
        beginX: 2,
        beginY: 7,
        endX: 8,
        endY: 7,
        routeStyle: 2,
      }),
      createConnectorShape({
        id: 4,
        beginX: 5,
        beginY: 6,
        endX: 5,
        endY: 7.8,
        routeStyle: 1,
        jumpCode: 1,
      }),
    );

    const doc = createDocument({ pages: [page] });
    const svg = renderPageToSvgString(doc, page, { dpi: 96 });
    const xml = parseSvgXml(svg);

    expect(svg).toContain('<marker id="ov-arrow-start-1-2-C00000"');
    expect(svg).toContain('<marker id="ov-arrow-end-4-2-C00000"');
    expect(svg).toContain('marker-start="url(#ov-arrow-start-1-2-C00000)"');
    expect(svg).toContain('marker-end="url(#ov-arrow-end-4-2-C00000)"');
    expect(svg).toContain('stroke-dasharray=');

    // Orthogonal connector routed around obstacle must have more than 1 segment (detour vertices)
    const conn2Group = Array.from(xml.getElementsByTagName('g')).find(
      (g) => g.getAttribute('data-shape-id') === '2',
    );
    expect(conn2Group).toBeDefined();
    const conn2Path = conn2Group?.getElementsByTagName('path')[0].getAttribute('d') ?? '';
    expect(conn2Path.split('L').length).toBeGreaterThanOrEqual(4);
  });

  it('applies clipRect tiling viewBox in Visio bottom-left Y-up coordinates', () => {
    const page = createPage({ id: 1, name: 'Large', width: 20, height: 16 });
    const doc = createDocument({ pages: [page] });

    // Bottom-left corner clip rect: x=2..10, y=1..6 (top edge y=6 -> SVG y = (16 - 6) * 100 = 1000)
    const svg = renderPageToSvgString(doc, page, {
      dpi: 100,
      clipRect: { x: 2, y: 1, width: 8, height: 5 },
    });

    expect(svg).toContain('viewBox="200 1000 800 500"');
    expect(svg).toContain('width="800"');
    expect(svg).toContain('height="500"');
    parseSvgXml(svg);
  });

  it('transforms nested group hierarchies and renders ForeignData image elements', () => {
    const child = createShape({
      id: 11,
      name: 'ChildRect',
      pinX: 1,
      pinY: 0.5,
      width: 1,
      height: 0.5,
      fillForegnd: '#00B050',
      text: 'NESTED',
    });

    const group = createShape({
      id: 10,
      name: 'ParentGroup',
      type: 'Group',
      geometry: 'none',
      pinX: 5,
      pinY: 5,
      width: 2,
      height: 1,
      shapes: [child],
    });

    const foreign = createShape({
      id: 20,
      name: 'Logo',
      type: 'Foreign',
      geometry: 'none',
      pinX: 2,
      pinY: 8,
      width: 1.5,
      height: 1,
    });
    foreign.foreignData = {
      foreignType: 'Bitmap',
      dataUrl: 'data:image/png;base64,AAAA',
    };

    const page = createPage({ id: 1, name: 'Groups', width: 10, height: 10 });
    page.shapes.push(group, foreign);
    const doc = createDocument({ pages: [page] });

    const svg = renderPageToSvgString(doc, page, { dpi: 96 });
    expect(svg).toContain('data-shape-id="10"');
    expect(svg).toContain('data-shape-id="11"');
    expect(svg).toContain('NESTED');
    expect(svg).toContain('<image href="data:image/png;base64,AAAA"');

    // Group center is (5, 5), locPin=(1, 0.5), child pin=(1, 0.5) -> child center at page (5, 5)
    // In 96 DPI on 10in tall page: x = 480, y = 480
    expect(svg).toContain('x="480" y="480"');
    parseSvgXml(svg);
  });

  it('resolves fill and line colors inherited from StyleSheets', () => {
    const page = createPage({ id: 1, name: 'Styled', width: 8.5, height: 11 });
    page.shapes.push(
      createShape({
        id: 1,
        pinX: 4,
        pinY: 5,
        width: 2,
        height: 1,
        lineStyle: 3, // Normal styleSheet (#2B579A)
        fillStyle: 3,
      }),
    );
    const doc = createDocument({ pages: [page] });

    const svg = renderPageToSvgString(doc, page);
    expect(svg).toContain('stroke="#2B579A"');
    parseSvgXml(svg);
  });
});

describe('exportDocumentToPdf', () => {
  it('returns valid PDF bytes starting with %PDF- for a multi-page document (skipping background pages)', async () => {
    const bg = createPage({ id: 100, name: 'BG', isBackground: true, width: 8.5, height: 11 });
    bg.shapes.push(createShape({ id: 1, pinX: 4.25, pinY: 1, width: 7, height: 0.5, text: 'BG FOOTER' }));

    const p1 = createPage({ id: 1, name: 'Page 1', width: 8.5, height: 11, backPageId: 100 });
    p1.shapes.push(
      createShape({
        id: 2,
        pinX: 4.25,
        pinY: 6,
        width: 3,
        height: 1.5,
        fillForegnd: '#4472C4',
        lineColor: '#1F3763',
        text: 'Alpha Step',
      }),
      createShape({
        id: 3,
        geometry: 'ellipse',
        pinX: 4.25,
        pinY: 3,
        width: 2,
        height: 1,
        fillForegnd: '#70AD47',
        text: 'End',
      }),
      createConnectorShape({
        id: 4,
        beginX: 4.25,
        beginY: 5.25,
        endX: 4.25,
        endY: 3.5,
        routeStyle: 2,
        endArrow: 4,
        linePattern: 2,
      }),
    );

    const p2 = createPage({ id: 2, name: 'Page 2', width: 8.5, height: 11 });
    p2.shapes.push(
      createShape({
        id: 5,
        pinX: 4.25,
        pinY: 5.5,
        width: 2.5,
        height: 1,
        text: 'Second Sheet',
      }),
    );

    const doc = createDocument({ pages: [bg, p1, p2] });

    const pdfBytes = await exportDocumentToPdf(doc, {
      tiling: {
        marginLeftIn: 0,
        marginRightIn: 0,
        marginTopIn: 0,
        marginBottomIn: 0,
      },
      headerText: 'OpenVisio Pro Report',
      footerText: 'Confidential Draft',
    });

    const header = pdfBytesToLatin1(pdfBytes.slice(0, 5));
    expect(header).toBe('%PDF-');
    expect(countPdfPages(pdfBytes)).toBe(2);

    const text = pdfBytesToLatin1(pdfBytes);
    expect(text).toContain('OpenVisio Pro Report');
    expect(text).toContain('Confidential Draft');
    expect(text).toContain('Alpha Step');
    expect(text).toContain('Second Sheet');
    expect(text).toContain('BG FOOTER');

    // With default 0.25in margins at scale=1, each 8.5x11 page splits into 2x2 tiles
    const defaultTiled = await exportDocumentToPdf(doc);
    expect(countPdfPages(defaultTiled)).toBe(
      computePrintTiles(p1).tiles.length + computePrintTiles(p2).tiles.length,
    );

    // Export only page 2 via pageIds with fitToPages enabled
    const filtered = await exportDocumentToPdf(doc, {
      pageIds: [2],
      tiling: { fitToPages: true, fitAcross: 1, fitDown: 1 },
    });
    expect(pdfBytesToLatin1(filtered.slice(0, 5))).toBe('%PDF-');
    expect(countPdfPages(filtered)).toBe(1);
    expect(pdfBytesToLatin1(filtered)).toContain('Second Sheet');
  });

  it('tiles an oversized Tabloid/Arch page across multiple Letter PDF pages matching computePrintTiles', async () => {
    const oversized = createPage({ id: 1, name: 'ArchD', width: 24, height: 36 });
    oversized.shapes.push(
      createShape({
        id: 1,
        pinX: 4,
        pinY: 32,
        width: 3,
        height: 1,
        fillForegnd: '#D9E1F2',
        text: 'Top Left Tile',
      }),
      createShape({
        id: 2,
        pinX: 20,
        pinY: 4,
        width: 3,
        height: 1,
        fillForegnd: '#FCE4D6',
        text: 'Bottom Right Tile',
      }),
    );

    const doc = createDocument({ pages: [oversized] });
    const tiling = {
      paperSize: 'letter' as const,
      orientation: 'portrait' as const,
      marginLeftIn: 0.25,
      marginRightIn: 0.25,
      marginTopIn: 0.25,
      marginBottomIn: 0.25,
    };

    const plan = computePrintTiles(oversized, tiling);
    expect(plan.tiles.length).toBeGreaterThan(1);
    // 24 / 8 = 3 cols, 36 / 10.5 = 4 rows => 12 Letter sheets
    expect(plan.cols).toBe(3);
    expect(plan.rows).toBe(4);
    expect(plan.tiles.length).toBe(12);

    const pdfBytes = await exportDocumentToPdf(doc, { tiling });
    expect(pdfBytesToLatin1(pdfBytes.slice(0, 5))).toBe('%PDF-');
    expect(countPdfPages(pdfBytes)).toBe(plan.tiles.length);
  });

  it('handles Tabloid landscape page tiled onto 2 Letter portrait pages and honors empty docs', async () => {
    const tabloid = createPage({ id: 1, name: 'Tabloid', width: 17, height: 11 });
    tabloid.shapes.push(createShape({ id: 1, pinX: 8.5, pinY: 5.5, width: 10, height: 2, text: 'Span' }));
    const doc = createDocument({ pages: [tabloid] });

    const tiling = {
      paperSize: 'letter' as const,
      orientation: 'portrait' as const,
      marginLeftIn: 0,
      marginRightIn: 0,
      marginTopIn: 0,
      marginBottomIn: 0,
    };
    const plan = computePrintTiles(tabloid, tiling);
    expect(plan.tiles.length).toBe(2);

    const pdfBytes = await exportDocumentToPdf(doc, { tiling });
    expect(pdfBytesToLatin1(pdfBytes.slice(0, 5))).toBe('%PDF-');
    expect(countPdfPages(pdfBytes)).toBe(2);

    const emptyDoc = createDocument({ pages: [] });
    const emptyBytes = await exportDocumentToPdf(emptyDoc);
    expect(pdfBytesToLatin1(emptyBytes.slice(0, 5))).toBe('%PDF-');
    expect(countPdfPages(emptyBytes)).toBe(1);
  });
});

describe('exportPageToPngDataUrl', () => {
  it('throws a clear error outside a browser environment', async () => {
    await expect(
      exportPageToPngDataUrl('<svg xmlns="http://www.w3.org/2000/svg"></svg>', 100, 100),
    ).rejects.toThrow(/browser environment/i);
  });
});
