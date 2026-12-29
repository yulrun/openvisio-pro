import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import { loadStencilFromBytes } from '@/core/stencils/stencilManager';
import { useEditorStore } from '@/store/useEditorStore';

const FILE = path.resolve(__dirname, '../references/Stencils/TDP - Rack Items.vssx');
describe.skipIf(!fs.existsSync(FILE))('rack clamp', () => {
  it('clamps', async () => {
    const { stencil } = await loadStencilFromBytes(new Uint8Array(fs.readFileSync(FILE)), 'TDP - Rack Items.vssx');
    const m = stencil.masters.find((x) => x.name.includes('Fiber Rack'))!;
    const st = useEditorStore.getState();
    st.newDocument('blank');
    const shape = st.dropMaster(m, 8, 5)!;
    const get = () => {
      const s = useEditorStore.getState();
      const sh = s.doc.pages.find((p) => p.id === s.activePageId)!.shapes.find((x) => x.id === shape.id)!;
      const ru = sh.sheet.sections.User?.rows.find((r) => r.name === 'RUCount')?.cells.Value;
      return { h: sh.sheet.cells.Height?.numericValue, py: sh.sheet.cells.PinY?.numericValue, ru: ru?.numericValue, hf: sh.sheet.cells.Height?.formula };
    };
    const o = get();
    useEditorStore.getState().resizeShape(shape.id, { width: 2, height: 3, pinX: 8, pinY: o.py! + (3 - o.h!) / 2 }, { mergeKey: 'a' });
    expect(get()).toMatchObject({ h: 6, py: 5, ru: 24 });
    useEditorStore.getState().resizeShape(shape.id, { width: 2, height: 15, pinX: 8, pinY: o.py! + (15 - o.h!) / 2 }, { mergeKey: 'a' });
    expect(get()).toMatchObject({ h: 12, py: 8, ru: 48 });
    // corner drag: locked width must not slide horizontally
    useEditorStore.getState().resizeShape(shape.id, { width: 4, height: 3, pinX: 9, pinY: 5 }, { mergeKey: 'b' });
    const sh = useEditorStore.getState().doc.pages[0].shapes.find((x) => x.id === shape.id)!;
    expect(sh.sheet.cells.PinX?.numericValue).toBeCloseTo(8, 6);
    expect(get()).toMatchObject({ h: 6, ru: 24 });
    expect(useEditorStore.getState().activityLog.filter((l) => l.severity === 'error')).toEqual([]);
  });

  it('follows page scale', async () => {
    const { stencil } = await loadStencilFromBytes(new Uint8Array(fs.readFileSync(FILE)), 'TDP - Rack Items.vssx');
    const m = stencil.masters.find((x) => x.name.includes('Fiber Rack'))!;
    useEditorStore.getState().newDocument('blank');
    const shape = useEditorStore.getState().dropMaster(m, 8, 5)!;
    const pid = useEditorStore.getState().activePageId;
    useEditorStore.getState().updatePageDocumentSetup(pid, {
      pageScaleIn: 1, pageScaleUnit: 'IN', drawingScaleIn: 2, drawingScaleUnit: 'IN',
    });
    const sh = useEditorStore.getState().doc.pages.find((p) => p.id === pid)!.shapes.find((x) => x.id === shape.id)!;
    expect(sh.sheet.cells.DropOnPageScale?.numericValue).toBeCloseTo(0.5, 6);
    expect(sh.sheet.cells.Height?.numericValue).toBeCloseTo(3, 4);
  });

  it('keeps Rack Unit Legend callout aligned with RU markers on Rack Layouts scale and evaluates brace/text', async () => {
    const { stencil } = await loadStencilFromBytes(new Uint8Array(fs.readFileSync(FILE)), 'TDP - Rack Items.vssx');
    const legend = stencil.masters.find((x) => x.name.includes('Rack Unit Legend'))!;
    expect(legend).toBeDefined();

    useEditorStore.getState().newDocument('blank');
    const shape = useEditorStore.getState().dropMaster(legend, 4, 5)!;
    const pid = useEditorStore.getState().activePageId;

    // Swap page scale to Rack Layouts (1" = 1.5")
    useEditorStore.getState().updatePageDocumentSetup(pid, {
      pageScaleIn: 1,
      pageScaleUnit: 'IN',
      drawingScaleIn: 1.5,
      drawingScaleUnit: 'IN',
    });

    const s = useEditorStore.getState();
    const sh = s.doc.pages.find((p) => p.id === pid)!.shapes.find((x) => x.id === shape.id)!;
    const callout = sh.shapes[sh.shapes.length - 1];
    const ru24 = sh.shapes[23];

    // 24 RUs * (0.25 / 1.5) = 4.0 inches; both callout width and 24th RU top must match
    const scale15 = 1 / 1.5;
    expect(sh.sheet.cells.Width?.numericValue).toBeCloseTo(0.25 * scale15, 4);
    expect(sh.sheet.cells.Height?.numericValue).toBeCloseTo(4, 4);
    expect(callout.sheet.cells.Width?.numericValue).toBeCloseTo(4, 4);
    expect(callout.sheet.cells.Height?.numericValue).toBeCloseTo(0.125 * scale15, 4);
    expect(callout.sheet.cells.PinX?.numericValue).toBeCloseTo(0.1125 * scale15, 4);
    expect(callout.sheet.sections.Control?.rows.find((r) => r.name === 'Row_2')?.cells.Y?.numericValue).toBeCloseTo(-0.125 * scale15, 4);
    expect(callout.sheet.sections.Character?.rows[0]?.cells.Size?.numericValue).toBeCloseTo((12 / 72) * scale15, 4);
    expect(callout.sheet.cells.TxtWidth?.numericValue).toBeCloseTo(5 * (12 / 72) * scale15, 4);
    expect(ru24.sheet.cells.Width?.numericValue).toBeCloseTo(0.25 * scale15, 4);
    expect(ru24.sheet.cells.Height?.numericValue).toBeCloseTo(0.25 * scale15, 4);
    expect(ru24.sheet.sections.Character?.rows[0]?.cells.Size?.numericValue).toBeCloseTo((8 / 72) * scale15, 4);
    expect((ru24.sheet.cells.PinY?.numericValue ?? 0) + (ru24.sheet.cells.Height?.numericValue ?? 0) * 0.5).toBeCloseTo(4, 4);

    // Callout text angle via GRAVITY(Angle, -60DEG, 120DEG) must be 180 deg (pi), not -60 deg
    expect(callout.sheet.cells.TxtAngle?.numericValue).toBeCloseTo(Math.PI, 4);

    // Callout brace ArcTo rows must emit valid SVG arcs (first corner sweep=1 in Y-up)
    const paths = buildShapePaths(callout, { doc: s.doc, precision: 3 });
    expect(paths.length).toBe(1);
    const arcMatches = [...paths[0].d.matchAll(/A\s+[\d.]+\s+[\d.]+\s+0\s+\d\s+(\d)/g)].map((m) => Number(m[1]));
    expect(arcMatches).toEqual([1, 0, 0, 1]);

    // Also verify 1:4 scale scales every dimension & font proportionally without overlap
    useEditorStore.getState().updatePageDocumentSetup(pid, {
      pageScaleIn: 1,
      pageScaleUnit: 'IN',
      drawingScaleIn: 4,
      drawingScaleUnit: 'IN',
    });
    const s4 = useEditorStore.getState();
    const sh4 = s4.doc.pages.find((p) => p.id === pid)!.shapes.find((x) => x.id === shape.id)!;
    const callout4 = sh4.shapes[sh4.shapes.length - 1];
    const ru24_4 = sh4.shapes[23];
    const scale4 = 0.25;
    expect(sh4.sheet.cells.Width?.numericValue).toBeCloseTo(0.25 * scale4, 4);
    expect(sh4.sheet.cells.Height?.numericValue).toBeCloseTo(24 * 0.25 * scale4, 4);
    expect(ru24_4.sheet.cells.Width?.numericValue).toBeCloseTo(0.25 * scale4, 4);
    expect(ru24_4.sheet.cells.Height?.numericValue).toBeCloseTo(0.25 * scale4, 4);
    expect(ru24_4.sheet.sections.Character?.rows[0]?.cells.Size?.numericValue).toBeCloseTo((8 / 72) * scale4, 4);
    expect(callout4.sheet.cells.Height?.numericValue).toBeCloseTo(0.125 * scale4, 4);
    expect(callout4.sheet.cells.PinX?.numericValue).toBeCloseTo(0.1125 * scale4, 4);
    expect(callout4.sheet.sections.Control?.rows.find((r) => r.name === 'Row_2')?.cells.Y?.numericValue).toBeCloseTo(-0.125 * scale4, 4);
    expect(callout4.sheet.sections.Character?.rows[0]?.cells.Size?.numericValue).toBeCloseTo((12 / 72) * scale4, 4);
    expect(callout4.sheet.cells.TxtWidth?.numericValue).toBeCloseTo(5 * (12 / 72) * scale4, 4);
  });

  const TWR_FILE = path.resolve(__dirname, '../references/drawings/FIG 2-02 - REM - RACK 01 - 126.200 MHz - TWR PRI.vsdx');
  it.skipIf(!fs.existsSync(TWR_FILE))('scales Rack Unit Legend (Standalone) on a new page in existing TWR PRI.vsdx', async () => {
    const { stencil } = await loadStencilFromBytes(new Uint8Array(fs.readFileSync(FILE)), 'TDP - Rack Items.vssx');
    const legend = stencil.masters.find((x) => x.nameU === 'Rack Unit Legend (Standalone)')!;
    expect(legend).toBeDefined();

    const docBytes = new Uint8Array(fs.readFileSync(TWR_FILE));
    await useEditorStore.getState().openFileBytes(docBytes, 'FIG 2-02 - REM - RACK 01 - 126.200 MHz - TWR PRI.vsdx');
    useEditorStore.getState().addPage({ name: 'Test Page' });
    const pid = useEditorStore.getState().activePageId;
    useEditorStore.getState().updatePageDocumentSetup(pid, {
      pageScaleIn: 1,
      pageScaleUnit: 'IN',
      drawingScaleIn: 4,
      drawingScaleUnit: 'IN',
    });

    const shape = useEditorStore.getState().dropMaster(legend, 4, 5)!;
    expect(shape).toBeDefined();

    const s = useEditorStore.getState();
    const sh = s.doc.pages.find((p) => p.id === pid)!.shapes.find((x) => x.id === shape.id)!;
    const callout = sh.shapes[sh.shapes.length - 1];
    const ru24 = sh.shapes[23];
    const scale4 = 0.25;

    expect(sh.sheet.cells.Width?.numericValue).toBeCloseTo(0.25 * scale4, 4);
    expect(sh.sheet.cells.Height?.numericValue).toBeCloseTo(24 * 0.25 * scale4, 4);
    expect(ru24.sheet.cells.Width?.numericValue).toBeCloseTo(0.25 * scale4, 4);
    expect(ru24.sheet.cells.Height?.numericValue).toBeCloseTo(0.25 * scale4, 4);
    expect(ru24.sheet.sections.Character?.rows[0]?.cells.Size?.numericValue).toBeCloseTo((8 / 72) * scale4, 4);
    expect(callout.sheet.cells.Height?.numericValue).toBeCloseTo(0.125 * scale4, 4);
    expect(callout.sheet.cells.PinX?.numericValue).toBeCloseTo(0.1125 * scale4, 4);
    expect(callout.sheet.sections.Control?.rows.find((r) => r.name === 'Row_2')?.cells.Y?.numericValue).toBeCloseTo(-0.125 * scale4, 4);
    expect(callout.sheet.sections.Character?.rows[0]?.cells.Size?.numericValue).toBeCloseTo((12 / 72) * scale4, 4);
    expect(callout.sheet.cells.TxtWidth?.numericValue).toBeCloseTo(5 * (12 / 72) * scale4, 4);
  });
});

describe.skipIf(!fs.existsSync(FILE))('sanitize colouring', () => {
  it('freezes colours to flagged value then removes actions and flags', async () => {
    const { stencil } = await loadStencilFromBytes(new Uint8Array(fs.readFileSync(FILE)), 'TDP - Rack Items.vssx');
    const m = stencil.masters.find((x) => x.name.includes('Fiber Rack'))!;
    useEditorStore.getState().newDocument('blank');
    const shape = useEditorStore.getState().dropMaster(m, 8, 5)!;
    const pid = useEditorStore.getState().activePageId;
    const find = () =>
      useEditorStore.getState().doc.pages.find((p) => p.id === pid)!.shapes.find((x) => x.id === shape.id)!;
    const dump = (sh: ReturnType<typeof find>): string => JSON.stringify(sh);
    expect(dump(find())).toMatch(/IsForInstall/);
    const child = find().shapes[0];
    const colorBefore = child.sheet.cells.LineColor?.value;
    useEditorStore.getState().selectShapes([shape.id]);
    useEditorStore.getState().sanitizeStencilColouring();
    expect(dump(find())).not.toMatch(/IsFor(Install|Remove|Verification)/);
    expect(find().shapes[0].sheet.cells.LineColor?.value).toBe(colorBefore);
    expect(find().shapes[0].sheet.cells.LineColor?.formula).toBeUndefined();
  });
});
