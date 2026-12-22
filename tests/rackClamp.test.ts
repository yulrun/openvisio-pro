import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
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
