import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import {
  CONTENT_TYPES_NS,
  CONTENT_TYPES_PART,
  CONTENT_TYPE_APP_PROPS,
  CONTENT_TYPE_CORE_PROPS,
  CONTENT_TYPE_MASTER,
  CONTENT_TYPE_MASTERS,
  CONTENT_TYPE_PAGE,
  CONTENT_TYPE_PAGES,
  CONTENT_TYPE_RELS,
  CONTENT_TYPE_THEME,
  CONTENT_TYPE_VBA,
  CONTENT_TYPE_VSDM,
  CONTENT_TYPE_VSDX,
  CONTENT_TYPE_VSSM,
  CONTENT_TYPE_VSSX,
  CONTENT_TYPE_VSTM,
  CONTENT_TYPE_VSTX,
  CONTENT_TYPE_WINDOWS,
  CONTENT_TYPE_XML,
  OFFICE_REL_NS,
  OpcPackage,
  PACKAGE_RELS_PART,
  PKG_REL_NS,
  REL_TYPE_APP_PROPS,
  REL_TYPE_CORE_PROPS,
  REL_TYPE_DOCUMENT,
  REL_TYPE_IMAGE,
  REL_TYPE_MASTER,
  REL_TYPE_MASTERS,
  REL_TYPE_PAGE,
  REL_TYPE_PAGES,
  REL_TYPE_THEME,
  REL_TYPE_VBA,
  REL_TYPE_WINDOWS,
  VISIO_MAIN_NS,
  getRelsPath,
  normalizePartPath,
  parseXml,
  resolveRelTarget,
  serializeXml,
} from './opcPackage';

describe('OPC & Visio constants', () => {
  it('exports standard XML namespaces', () => {
    expect(VISIO_MAIN_NS).toBe('http://schemas.microsoft.com/office/visio/2012/main');
    expect(OFFICE_REL_NS).toBe(
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    );
    expect(PKG_REL_NS).toBe(
      'http://schemas.openxmlformats.org/package/2006/relationships',
    );
    expect(CONTENT_TYPES_NS).toBe(
      'http://schemas.openxmlformats.org/package/2006/content-types',
    );
  });

  it('exports relationship type URIs and content types', () => {
    const relTypes = [
      REL_TYPE_DOCUMENT,
      REL_TYPE_PAGES,
      REL_TYPE_PAGE,
      REL_TYPE_MASTERS,
      REL_TYPE_MASTER,
      REL_TYPE_THEME,
      REL_TYPE_WINDOWS,
      REL_TYPE_CORE_PROPS,
      REL_TYPE_APP_PROPS,
      REL_TYPE_IMAGE,
      REL_TYPE_VBA,
    ];
    for (const uri of relTypes) {
      expect(uri.startsWith('http://')).toBe(true);
    }

    expect(CONTENT_TYPE_VSDX).toBe('application/vnd.ms-visio.drawing.main+xml');
    expect(CONTENT_TYPE_VSSX).toBe('application/vnd.ms-visio.stencil.main+xml');
    expect(CONTENT_TYPE_VSTX).toBe('application/vnd.ms-visio.template.main+xml');
    expect(CONTENT_TYPE_VSDM).toBe(
      'application/vnd.ms-visio.drawing.macroEnabled.main+xml',
    );
    expect(CONTENT_TYPE_VSSM).toBe(
      'application/vnd.ms-visio.stencil.macroEnabled.main+xml',
    );
    expect(CONTENT_TYPE_VSTM).toBe(
      'application/vnd.ms-visio.template.macroEnabled.main+xml',
    );
    expect(CONTENT_TYPE_PAGES).toBe('application/vnd.ms-visio.pages+xml');
    expect(CONTENT_TYPE_PAGE).toBe('application/vnd.ms-visio.page+xml');
    expect(CONTENT_TYPE_MASTERS).toBe('application/vnd.ms-visio.masters+xml');
    expect(CONTENT_TYPE_MASTER).toBe('application/vnd.ms-visio.master+xml');
    expect(CONTENT_TYPE_WINDOWS).toBe('application/vnd.ms-visio.windows+xml');
    expect(CONTENT_TYPE_THEME).toBe(
      'application/vnd.openxmlformats-officedocument.theme+xml',
    );
    expect(CONTENT_TYPE_CORE_PROPS).toBe(
      'application/vnd.openxmlformats-package.core-properties+xml',
    );
    expect(CONTENT_TYPE_APP_PROPS).toBe(
      'application/vnd.openxmlformats-officedocument.extended-properties+xml',
    );
    expect(CONTENT_TYPE_VBA).toBe('application/vnd.ms-office.vbaProject');
  });
});

describe('pure path helpers', () => {
  it('normalizePartPath strips leading slashes, converts backslashes, and resolves . and ..', () => {
    expect(normalizePartPath('')).toBe('');
    expect(normalizePartPath('/')).toBe('');
    expect(normalizePartPath('/visio/document.xml')).toBe('visio/document.xml');
    expect(normalizePartPath('visio\\pages\\page1.xml')).toBe('visio/pages/page1.xml');
    expect(normalizePartPath('/visio/./pages//page1.xml')).toBe('visio/pages/page1.xml');
    expect(normalizePartPath('visio/pages/../media/image1.png')).toBe(
      'visio/media/image1.png',
    );
    expect(normalizePartPath('../../visio/document.xml')).toBe('visio/document.xml');
    expect(normalizePartPath('visio/pages/')).toBe('visio/pages');
  });

  it('getRelsPath computes package, root-level, and nested .rels paths', () => {
    expect(getRelsPath('')).toBe('_rels/.rels');
    expect(getRelsPath('/')).toBe('_rels/.rels');
    expect(getRelsPath('root.xml')).toBe('_rels/root.xml.rels');
    expect(getRelsPath('visio/document.xml')).toBe('visio/_rels/document.xml.rels');
    expect(getRelsPath('/visio/pages/pages.xml')).toBe(
      'visio/pages/_rels/pages.xml.rels',
    );
  });

  it('resolveRelTarget resolves relative, parent, and root-absolute targets', () => {
    expect(resolveRelTarget('', 'visio/document.xml')).toBe('visio/document.xml');
    expect(resolveRelTarget('', '/visio/document.xml')).toBe('visio/document.xml');
    expect(resolveRelTarget('visio/document.xml', 'pages/pages.xml')).toBe(
      'visio/pages/pages.xml',
    );
    expect(resolveRelTarget('visio/pages/pages.xml', 'page1.xml')).toBe(
      'visio/pages/page1.xml',
    );
    expect(resolveRelTarget('visio/pages/page1.xml', '../media/image1.png')).toBe(
      'visio/media/image1.png',
    );
    expect(resolveRelTarget('visio/pages/page1.xml', '/visio/theme/theme1.xml')).toBe(
      'visio/theme/theme1.xml',
    );
    expect(resolveRelTarget('visio/pages/page1.xml', '..\\theme\\theme1.xml')).toBe(
      'visio/theme/theme1.xml',
    );
  });
});

describe('XML helpers', () => {
  it('parses valid XML including UTF-8 BOM and serializes with declaration', () => {
    const doc = parseXml(`\uFEFF<PageContents xmlns="${VISIO_MAIN_NS}"><Shapes/></PageContents>`);
    expect(doc.documentElement?.localName).toBe('PageContents');

    const serialized = serializeXml(doc);
    expect(serialized.startsWith('<?xml version="1.0" encoding="utf-8" standalone="yes"?>')).toBe(
      true,
    );
    expect(serialized).toContain('PageContents');
  });

  it('does not duplicate an existing XML declaration', () => {
    const input = '<?xml version="1.0" encoding="utf-8"?><Root a="1"/>';
    const doc = parseXml(input);
    const serialized = serializeXml(doc);
    const matches = serialized.match(/<\?xml\b/gi);
    expect(matches).toHaveLength(1);
  });

  it('throws descriptive errors on malformed or empty XML', () => {
    expect(() => parseXml('')).toThrow(/Failed to parse XML.*empty/i);
    expect(() => parseXml('   \n  ')).toThrow(/Failed to parse XML.*empty/i);
    expect(() => parseXml('<Root><Child></Root>')).toThrow(/Failed to parse XML/i);
    expect(() => parseXml('<Root attr="unclosed/>')).toThrow(/Failed to parse XML/i);
  });
});

describe('OpcPackage', () => {
  it('createEmpty initializes [Content_Types].xml and empty _rels/.rels', () => {
    const pkg = OpcPackage.createEmpty();
    expect(pkg.listParts()).toEqual([CONTENT_TYPES_PART, PACKAGE_RELS_PART]);
    expect(pkg.hasPart(CONTENT_TYPES_PART)).toBe(true);
    expect(pkg.hasPart(`/${PACKAGE_RELS_PART}`)).toBe(true);

    const contentTypes = pkg.getContentTypes();
    expect(contentTypes.defaults).toEqual({
      rels: CONTENT_TYPE_RELS,
      xml: CONTENT_TYPE_XML,
    });
    expect(contentTypes.overrides).toEqual({});
    expect(pkg.getRelationships()).toEqual([]);
  });

  it('manages binary, text, and XML parts with defensive copies', () => {
    const pkg = OpcPackage.createEmpty();
    const raw = new Uint8Array([1, 2, 3, 4]);
    pkg.setBinary('/visio/media/test.bin', raw);
    raw[0] = 99;

    const readBack = pkg.getBinary('visio/media/test.bin');
    expect(readBack).toEqual(new Uint8Array([1, 2, 3, 4]));
    if (readBack) {
      readBack[1] = 88;
    }
    expect(pkg.getBinary('visio/media/test.bin')).toEqual(new Uint8Array([1, 2, 3, 4]));

    pkg.setText('visio/note.txt', 'hello UTF-8 — Ω');
    expect(pkg.getText('/visio/note.txt')).toBe('hello UTF-8 — Ω');
    expect(pkg.getText('visio/missing.txt')).toBeUndefined();
    expect(pkg.getBinary('visio/missing.bin')).toBeUndefined();
    expect(pkg.getXml('visio/missing.xml')).toBeUndefined();
  });

  it('manages Default and Override content types and cleans up on deletePart', () => {
    const pkg = OpcPackage.createEmpty();
    pkg.setOverrideContentType('/visio/document.xml', CONTENT_TYPE_VSDX);
    pkg.setDefaultContentType('.PNG', 'image/png');
    pkg.setOverrideContentType('visio/pages/page1.xml', CONTENT_TYPE_PAGE);

    const contentTypes = pkg.getContentTypes();
    expect(contentTypes.defaults.png).toBe('image/png');
    expect(contentTypes.overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSDX);
    expect(contentTypes.overrides['visio/pages/page1.xml']).toBe(CONTENT_TYPE_PAGE);

    // Ensure Default elements appear before Override elements in XML
    const xml = pkg.getText(CONTENT_TYPES_PART) ?? '';
    expect(xml.lastIndexOf('<Default')).toBeLessThan(xml.indexOf('<Override'));

    // Registering a part whose extension matches a Default should not add an Override
    pkg.setBinary('visio/media/logo.png', new Uint8Array([0x89, 0x50]), 'image/png');
    expect(pkg.getContentTypes().overrides['visio/media/logo.png']).toBeUndefined();

    // Update existing override
    pkg.setOverrideContentType('visio/document.xml', CONTENT_TYPE_VSDM);
    expect(pkg.getContentTypes().overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSDM);

    // deletePart removes part AND its override entry
    pkg.setText('visio/pages/page1.xml', '<PageContents/>');
    expect(pkg.hasPart('visio/pages/page1.xml')).toBe(true);
    pkg.deletePart('/visio/pages/page1.xml');
    expect(pkg.hasPart('visio/pages/page1.xml')).toBe(false);
    expect(pkg.getContentTypes().overrides['visio/pages/page1.xml']).toBeUndefined();
    expect(pkg.getContentTypes().overrides['visio/document.xml']).toBe(CONTENT_TYPE_VSDM);
  });

  it('manages relationships with auto-ID, dedup, collision guard, and target resolution', () => {
    const pkg = OpcPackage.createEmpty();

    const docRel = pkg.addRelationship('', REL_TYPE_DOCUMENT, 'visio/document.xml');
    expect(docRel).toEqual({
      id: 'rId1',
      type: REL_TYPE_DOCUMENT,
      target: 'visio/document.xml',
    });

    // Adding the exact same relationship returns the existing entry
    const dupRel = pkg.addRelationship('', REL_TYPE_DOCUMENT, 'visio/document.xml');
    expect(dupRel).toEqual(docRel);
    expect(pkg.getRelationships('')).toHaveLength(1);

    // Explicit ID and auto-ID next available
    const propsRel = pkg.addRelationship(
      '',
      REL_TYPE_CORE_PROPS,
      '/docProps/core.xml',
      'rId3',
    );
    expect(propsRel.id).toBe('rId3');

    const autoRel = pkg.addRelationship('', REL_TYPE_APP_PROPS, 'docProps/app.xml');
    expect(autoRel.id).toBe('rId2');

    // Explicit ID collision with different type/target throws
    expect(() =>
      pkg.addRelationship('', REL_TYPE_THEME, 'visio/theme/theme1.xml', 'rId1'),
    ).toThrow(/already exists/i);

    // Nested relative + external relationships
    const imgRel = pkg.addRelationship(
      'visio/pages/page1.xml',
      REL_TYPE_IMAGE,
      '../media/image1.png',
    );
    const extRel = pkg.addRelationship(
      'visio/pages/page1.xml',
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      'https://example.com/spec?a=1&b=2',
      undefined,
      'External',
    );

    expect(pkg.resolveRelationshipTarget('visio/pages/page1.xml', imgRel.id)).toBe(
      'visio/media/image1.png',
    );
    expect(pkg.resolveRelationshipTarget('', propsRel.id)).toBe('docProps/core.xml');
    expect(pkg.resolveRelationshipTarget('visio/pages/page1.xml', extRel.id)).toBe(
      'https://example.com/spec?a=1&b=2',
    );
    expect(pkg.resolveRelationshipTarget('visio/pages/page1.xml', 'rId999')).toBeUndefined();
  });

  it('round-trips through toBytes/fromBytes preserving untouched binary and XML parts byte-for-byte', async () => {
    const pkg = OpcPackage.createEmpty();

    // Create opaque binary vbaProject.bin containing every byte value 0..255
    const vbaBytes = new Uint8Array(256);
    for (let i = 0; i < 256; i++) {
      vbaBytes[i] = i;
    }

    // Create PNG stub bytes
    const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0xff]);

    // Deliberately non-normalized formatting & comment in theme1.xml to detect accidental re-serialization
    const rawThemeText =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<!-- preserve exact bytes and whitespace -->\r\n' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">\r\n' +
      '    <a:themeElements/>\r\n' +
      '</a:theme>\r\n';
    const rawThemeBytes = new TextEncoder().encode(rawThemeText);

    const docXml = parseXml(
      `<VisioDocument xmlns="${VISIO_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}"><DocumentSettings/></VisioDocument>`,
    );
    const page1Xml = parseXml(
      `<PageContents xmlns="${VISIO_MAIN_NS}"><Shapes><Shape ID="1" NameU="Box"><Cell N="PinX" V="2.5"/></Shape></Shapes></PageContents>`,
    );

    pkg.setXml('visio/document.xml', docXml, CONTENT_TYPE_VSDM);
    pkg.setXml('visio/pages/page1.xml', page1Xml, CONTENT_TYPE_PAGE);
    pkg.setBinary('visio/theme/theme1.xml', rawThemeBytes, CONTENT_TYPE_THEME);
    pkg.setBinary('visio/vbaProject.bin', vbaBytes, CONTENT_TYPE_VBA);
    pkg.setDefaultContentType('png', 'image/png');
    pkg.setBinary('visio/media/image1.png', pngBytes);

    pkg.addRelationship('', REL_TYPE_DOCUMENT, 'visio/document.xml');
    pkg.addRelationship('visio/document.xml', REL_TYPE_PAGES, 'pages/pages.xml');
    pkg.addRelationship('visio/document.xml', REL_TYPE_THEME, 'theme/theme1.xml');
    pkg.addRelationship('visio/document.xml', REL_TYPE_VBA, 'vbaProject.bin');
    pkg.addRelationship('visio/pages/page1.xml', REL_TYPE_IMAGE, '../media/image1.png');

    // First round-trip: save -> reload
    const firstBytes = await pkg.toBytes();
    const loaded1 = await OpcPackage.fromBytes(firstBytes);

    // Mutate ONLY visio/pages/page1.xml
    const loadedPage1 = loaded1.getXml('visio/pages/page1.xml');
    expect(loadedPage1).toBeDefined();
    if (!loadedPage1) return;
    const cell = loadedPage1.getElementsByTagName('Cell').item(0);
    expect(cell?.getAttribute('V')).toBe('2.5');
    cell?.setAttribute('V', '6.75');
    loaded1.setXml('visio/pages/page1.xml', loadedPage1, CONTENT_TYPE_PAGE);

    // Second round-trip: save -> reload
    const secondBytes = await loaded1.toBytes();
    const loaded2 = await OpcPackage.fromBytes(secondBytes);

    // Verify mutation persisted
    const finalPage1 = loaded2.getXml('visio/pages/page1.xml');
    expect(finalPage1?.getElementsByTagName('Cell').item(0)?.getAttribute('V')).toBe('6.75');

    // Verify untouched binary and XML parts survived BYTE-FOR-BYTE
    expect(loaded2.getBinary('visio/vbaProject.bin')).toEqual(vbaBytes);
    expect(loaded2.getBinary('visio/theme/theme1.xml')).toEqual(rawThemeBytes);
    expect(loaded2.getBinary('visio/media/image1.png')).toEqual(pngBytes);

    // Verify relationships and content types survived intact
    expect(loaded2.resolveRelationshipTarget('visio/document.xml', 'rId3')).toBe(
      'visio/vbaProject.bin',
    );
    expect(loaded2.resolveRelationshipTarget('visio/pages/page1.xml', 'rId1')).toBe(
      'visio/media/image1.png',
    );
    expect(loaded2.getContentTypes().overrides['visio/document.xml']).toBe(
      CONTENT_TYPE_VSDM,
    );
    expect(loaded2.getContentTypes().overrides['visio/vbaProject.bin']).toBe(
      CONTENT_TYPE_VBA,
    );
    expect(loaded2.getContentTypes().defaults.png).toBe('image/png');
  });

  it('fromBytes skips directory entries and normalizes ZIP entry names', async () => {
    const zip = new JSZip();
    zip.folder('visio/pages');
    zip.file('visio\\pages\\page1.xml', '<PageContents/>');
    zip.file('[Content_Types].xml', `<Types xmlns="${CONTENT_TYPES_NS}"/>`);
    const bytes = await zip.generateAsync({ type: 'uint8array' });

    const pkg = await OpcPackage.fromBytes(bytes);
    expect(pkg.listParts()).toEqual([CONTENT_TYPES_PART, 'visio/pages/page1.xml']);
    expect(pkg.getText('visio/pages/page1.xml')).toBe('<PageContents/>');
  });

  it('throws when setting a part with an empty path', () => {
    const pkg = OpcPackage.createEmpty();
    expect(() => pkg.setText('', 'nope')).toThrow(/empty path/i);
    expect(() => pkg.setBinary('/', new Uint8Array([1]))).toThrow(/empty path/i);
  });
});
