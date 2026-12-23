import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { createCell, createShape } from '@/core/document/factory';
import { resolveEffectiveSections, resolveShapeCell } from '@/core/shapesheet/inheritance';
import { hasColouringFlags, sanitizeColouring } from '@/core/shapesheet/sanitizeColouring';
import { loadStencilFromBytes } from '@/core/stencils/stencilManager';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VMaster, VShape } from '@/types/visio';

const TWR_PRI_FILE = path.resolve(
  __dirname,
  '../references/Drawings/FIG 2-02 - REM - RACK 01 - 126.200 MHz - TWR PRI.vsdx',
);
const STENCILS_DIR = path.resolve(__dirname, '../references/Stencils');

function findShapeDeep(shapes: VShape[], id: number): VShape | undefined {
  for (const s of shapes) {
    if (s.id === id) return s;
    const nested = findShapeDeep(s.shapes, id);
    if (nested) return nested;
  }
  return undefined;
}

function countFlagRefs(shape: VShape): number {
  const flagRe = /\bIsFor(?:Install|Remove|Verification)\b/i;
  let count = 0;
  for (const cell of Object.values(shape.sheet.cells)) {
    if (cell.formula && flagRe.test(cell.formula)) count += 1;
  }
  for (const sec of Object.values(shape.sheet.sections)) {
    for (const cell of Object.values(sec.cells)) {
      if (cell.formula && flagRe.test(cell.formula)) count += 1;
    }
    for (const row of sec.rows) {
      if (row.del) continue;
      for (const cell of Object.values(row.cells)) {
        if (cell.formula && flagRe.test(cell.formula)) count += 1;
      }
    }
  }
  for (const child of shape.shapes) {
    count += countFlagRefs(child);
  }
  return count;
}

function createMasterWithFlags(masterId: number): VMaster {
  const masterShape = createShape({
    id: 1,
    width: 2,
    height: 1,
    pinX: 1,
    pinY: 0.5,
    text: 'Master Label',
  });
  masterShape.sheet.cells.LineColor = createCell('LineColor', '#000000', {
    unit: 'COLOR',
    formula:
      'IF(User.IsForInstall,RGB(0,176,80),IF(User.IsForRemove,RGB(255,0,0),RGB(0,0,0)))',
  });
  masterShape.sheet.cells.LinePattern = createCell('LinePattern', 1, { unit: 'NUM' });
  masterShape.sheet.cells.LineWeight = createCell('LineWeight', 1 / 72, { unit: 'PT' });
  masterShape.sheet.cells.LockFormat = createCell('LockFormat', 1, { unit: 'BOOL' });
  masterShape.sheet.sections.Character = {
    name: 'Character',
    cells: {},
    rows: [
      {
        index: 0,
        cells: {
          Color: createCell('Color', '#000000', {
            unit: 'COLOR',
            formula:
              'IF(User.IsForInstall,RGB(0,176,80),IF(User.IsForRemove,RGB(255,0,0),RGB(0,0,0)))',
          }),
        },
      },
      {
        index: 1,
        cells: {
          Color: createCell('Color', '#000000', {
            unit: 'COLOR',
            formula:
              'IF(User.IsForInstall,RGB(0,176,80),IF(User.IsForRemove,RGB(255,0,0),RGB(0,0,0)))',
          }),
        },
      },
    ],
  };
  masterShape.sheet.sections.User = {
    name: 'User',
    cells: {},
    rows: [
      { name: 'IsForInstall', cells: { Value: createCell('Value', 0, { unit: 'BOOL' }) } },
      { name: 'IsForRemove', cells: { Value: createCell('Value', 0, { unit: 'BOOL' }) } },
      { name: 'IsForVerification', cells: { Value: createCell('Value', 0, { unit: 'BOOL' }) } },
      { name: 'IsLocked', cells: { Value: createCell('Value', 1, { unit: 'BOOL' }) } },
    ],
  };
  masterShape.sheet.sections.Actions = {
    name: 'Actions',
    cells: {},
    rows: [
      {
        index: 0,
        name: 'Install',
        cells: {
          Action: createCell('Action', '', { formula: 'SETF(GetRef(User.IsForInstall),1)' }),
          Checked: createCell('Checked', 0, { formula: 'User.IsForInstall' }),
        },
      },
      {
        index: 1,
        name: 'Other',
        cells: {
          Action: createCell('Action', '', { formula: 'SETF(GetRef(User.IsLocked),0)' }),
        },
      },
    ],
  };

  return {
    id: masterId,
    name: 'FlaggedMaster',
    nameU: 'FlaggedMaster',
    uniqueId: '{00000000-0000-0000-0000-000000000123}',
    pageSheet: { cells: {}, sections: {} },
    shapes: [masterShape],
  };
}

function createSparseInstance(id: number, masterId: number, install: boolean): VShape {
  const inst = createShape({
    id,
    width: 2,
    height: 1,
    pinX: 4,
    pinY: 4,
  });
  inst.masterId = masterId;
  inst.masterShapeId = 1;
  // Inherit text & Character section from master; override only User.IsForInstall when true
  delete inst.text;
  delete inst.sheet.sections.Character;
  if (install) {
    inst.sheet.sections.User = {
      name: 'User',
      cells: {},
      rows: [
        { name: 'IsForInstall', cells: { Value: createCell('Value', 1, { unit: 'BOOL' }) } },
      ],
    };
  }
  return inst;
}

describe('sanitizeColouring & sanitizeStencilColouring (synthetic)', () => {
  it('sanitizes the entire active sheet regardless of selection and freezes evaluated colours', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const baseDoc = useEditorStore.getState().doc;
    const masterId = 9001;
    const master = createMasterWithFlags(masterId);

    const shapeA = createSparseInstance(101, masterId, true);
    // Second shape has dynamic LockFormat formula which must NOT be overwritten
    const shapeB = createSparseInstance(102, masterId, false);
    shapeB.sheet.cells.LockFormat = createCell('LockFormat', 1, {
      unit: 'BOOL',
      formula: 'IF(User.IsLocked,1,0)',
    });

    const pageId = baseDoc.pages[0].id;
    const nextDoc: VDocument = {
      ...baseDoc,
      masters: { ...baseDoc.masters, [masterId]: master },
      pages: [
        {
          ...baseDoc.pages[0],
          shapes: [...baseDoc.pages[0].shapes, shapeA, shapeB],
        },
      ],
    };
    useEditorStore.setState({ doc: nextDoc, activePageId: pageId, selectedShapeIds: [101] });

    // Even with only shape 101 selected, Sanitize Sheet must sanitize BOTH 101 and 102
    useEditorStore.getState().sanitizeStencilColouring();

    const afterDoc = useEditorStore.getState().doc;
    const afterA = findShapeDeep(afterDoc.pages[0].shapes, 101)!;
    const afterB = findShapeDeep(afterDoc.pages[0].shapes, 102)!;
    const afterMaster = afterDoc.masters[masterId].shapes[0];

    expect(afterA.sheet.cells.LineColor?.value.toLowerCase()).toBe('#00b050');
    expect(afterA.sheet.cells.LineColor?.formula).toBeUndefined();

    // Inherited Character rows 0 and 1 must be frozen to evaluated green #00b050
    const charA = afterA.sheet.sections.Character;
    expect(charA).toBeDefined();
    expect(charA.rows.find((r) => r.index === 0)?.cells.Color?.value.toLowerCase()).toBe('#00b050');
    expect(charA.rows.find((r) => r.index === 0)?.cells.Color?.formula).toBeUndefined();
    expect(charA.rows.find((r) => r.index === 1)?.cells.Color?.value.toLowerCase()).toBe('#00b050');
    expect(charA.rows.find((r) => r.index === 1)?.cells.Color?.formula).toBeUndefined();

    // Literal LockFormat=1 on shapeA unlocked; dynamic LockFormat formula on shapeB preserved
    expect(afterA.sheet.cells.LockFormat?.value).toBe('0');
    expect(afterB.sheet.cells.LockFormat?.formula).toBe('IF(User.IsLocked,1,0)');

    // shapeB was NOT selected, yet must still be sanitized (frozen to black #000000)
    expect(afterB.sheet.cells.LineColor?.value.toLowerCase()).toBe('#000000');
    expect(afterB.sheet.cells.LineColor?.formula).toBeUndefined();
    expect(afterB.sheet.sections.Character?.rows.find((r) => r.index === 0)?.cells.Color?.value.toLowerCase()).toBe('#000000');

    expect(hasColouringFlags(afterA)).toBe(false);
    expect(hasColouringFlags(afterB)).toBe(false);
    expect(hasColouringFlags(afterMaster)).toBe(false);
    // Unrelated action row must survive
    expect(afterMaster.sheet.sections.Actions?.rows.some((r) => r.name === 'Other')).toBe(true);
    expect(afterMaster.sheet.sections.Actions?.rows.some((r) => r.name === 'Install')).toBe(false);
  });

  it('sanitizes with zero shapes selected', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const baseDoc = useEditorStore.getState().doc;
    const masterId = 9002;
    const master = createMasterWithFlags(masterId);
    const shape = createSparseInstance(201, masterId, true);

    useEditorStore.setState({
      doc: {
        ...baseDoc,
        masters: { ...baseDoc.masters, [masterId]: master },
        pages: [{ ...baseDoc.pages[0], shapes: [shape] }],
      },
      activePageId: baseDoc.pages[0].id,
      selectedShapeIds: [],
    });

    useEditorStore.getState().sanitizeStencilColouring();
    const afterDoc = useEditorStore.getState().doc;
    const after = findShapeDeep(afterDoc.pages[0].shapes, 201)!;
    expect(after.sheet.cells.LineColor?.value.toLowerCase()).toBe('#00b050');
    expect(after.sheet.cells.LineColor?.formula).toBeUndefined();
    expect(hasColouringFlags(afterDoc.masters[masterId].shapes[0])).toBe(false);
  });

  it('keeps shared masters intact for other pages and tombstones inherited rows locally', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const baseDoc = useEditorStore.getState().doc;
    const masterId = 9003;
    const master = createMasterWithFlags(masterId);
    const p1Shape = createSparseInstance(301, masterId, true);
    const p2Shape = createSparseInstance(302, masterId, false);
    const page2 = { ...structuredClone(baseDoc.pages[0]), id: baseDoc.pages[0].id + 1, name: 'Page-2', shapes: [p2Shape] };

    useEditorStore.setState({
      doc: {
        ...baseDoc,
        masters: { ...baseDoc.masters, [masterId]: master },
        pages: [{ ...baseDoc.pages[0], shapes: [p1Shape] }, page2],
      },
      activePageId: baseDoc.pages[0].id,
      selectedShapeIds: [],
    });

    useEditorStore.getState().sanitizeStencilColouring();
    const afterDoc = useEditorStore.getState().doc;
    const afterP1 = findShapeDeep(afterDoc.pages[0].shapes, 301)!;
    const afterMaster = afterDoc.masters[masterId].shapes[0];

    // Master still has IsFor* formulas for page 2
    expect(hasColouringFlags(afterMaster)).toBe(true);
    // Page 1 instance is frozen to green and tombstones inherited Actions & User flag rows
    expect(afterP1.sheet.cells.LineColor?.value.toLowerCase()).toBe('#00b050');
    expect(afterP1.sheet.cells.LineColor?.formula).toBeUndefined();
    expect(hasColouringFlags(afterP1)).toBe(false);
    const effP1 = resolveEffectiveSections(afterDoc, afterP1);
    expect(effP1.Actions?.section.rows.some((r) => r.name === 'Install')).toBe(false);
    expect(effP1.Actions?.section.rows.some((r) => r.name === 'Other')).toBe(true);
    expect(effP1.User?.section.rows.some((r) => r.name === 'IsForInstall')).toBe(false);
  });
});

describe('applyQuickStyle text colouring (synthetic)', () => {
  it('recolors master-inherited text, multi-row Character sections, field-only text, and locked children while skipping locked root', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const baseDoc = useEditorStore.getState().doc;
    const masterId = 9010;
    const masterShape = createShape({ id: 1, width: 2, height: 1, pinX: 1, pinY: 0.5, text: 'Inherited' });
    masterShape.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [
        { index: 0, cells: { Color: createCell('Color', '#111111', { unit: 'COLOR' }) } },
        { index: 1, cells: { Color: createCell('Color', '#222222', { unit: 'COLOR' }) } },
        { index: 2, cells: { Color: createCell('Color', '#333333', { unit: 'COLOR' }) } },
      ],
    };
    const master: VMaster = {
      id: masterId,
      name: 'TextMaster',
      nameU: 'TextMaster',
      uniqueId: '{00000000-0000-0000-0000-000000000910}',
      pageSheet: { cells: {}, sections: {} },
      shapes: [masterShape],
    };

    // 1. Sparse instance inheriting both text and all 3 Character rows
    const sparseShape = createShape({ id: 401, width: 2, height: 1, pinX: 3, pinY: 3 });
    sparseShape.masterId = masterId;
    sparseShape.masterShapeId = 1;
    delete sparseShape.text;
    delete sparseShape.sheet.sections.Character;

    // 2. Partial local Character (only row 0 local; rows 1 & 2 inherited from master)
    const partialShape = createShape({ id: 402, width: 2, height: 1, pinX: 6, pinY: 3, text: 'A\nB\nC' });
    partialShape.masterId = masterId;
    partialShape.masterShapeId = 1;
    partialShape.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [{ index: 0, cells: { Color: createCell('Color', '#444444', { unit: 'COLOR' }) } }],
    };

    // 3. Field-only text with no Character section
    const fieldShape = createShape({ id: 403, width: 2, height: 1, pinX: 3, pinY: 5 });
    fieldShape.text = [{ text: '', fld: 0 }];
    delete fieldShape.sheet.sections.Character;

    // 4. Unlocked group containing a child with LockFormat=1
    const groupShape = createShape({ id: 404, type: 'Group', width: 2, height: 1, pinX: 6, pinY: 5 });
    const lockedChild = createShape({ id: 405, width: 1, height: 0.5, pinX: 1, pinY: 0.5, text: 'M → F' });
    lockedChild.sheet.cells.LockFormat = createCell('LockFormat', 1, { unit: 'BOOL' });
    lockedChild.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [{ index: 0, cells: { Color: createCell('Color', '#000000', { unit: 'COLOR' }) } }],
    };
    groupShape.shapes = [lockedChild];

    // 5. Directly selected standalone shape with LockFormat=1 (must be skipped)
    const lockedRoot = createShape({ id: 406, width: 2, height: 1, pinX: 9, pinY: 5, text: 'Locked' });
    lockedRoot.sheet.cells.LockFormat = createCell('LockFormat', 1, { unit: 'BOOL' });
    lockedRoot.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [{ index: 0, cells: { Color: createCell('Color', '#000000', { unit: 'COLOR' }) } }],
    };

    const pageId = baseDoc.pages[0].id;
    useEditorStore.setState({
      doc: {
        ...baseDoc,
        masters: { ...baseDoc.masters, [masterId]: master },
        pages: [
          {
            ...baseDoc.pages[0],
            shapes: [sparseShape, partialShape, fieldShape, groupShape, lockedRoot],
          },
        ],
      },
      activePageId: pageId,
      selectedShapeIds: [401, 402, 403, 404, 406],
    });

    useEditorStore.getState().applyQuickStyle('#F2DCDA', '#FF0000', '#FF0000', 'Removal');
    const afterDoc = useEditorStore.getState().doc;
    const shapes = afterDoc.pages[0].shapes;

    const afterSparse = findShapeDeep(shapes, 401)!;
    for (const ix of [0, 1, 2]) {
      expect(resolveShapeCell(afterDoc, afterSparse, 'Color', 'Character', ix)?.cell.value.toUpperCase()).toBe('#FF0000');
    }

    const afterPartial = findShapeDeep(shapes, 402)!;
    for (const ix of [0, 1, 2]) {
      expect(resolveShapeCell(afterDoc, afterPartial, 'Color', 'Character', ix)?.cell.value.toUpperCase()).toBe('#FF0000');
    }

    const afterField = findShapeDeep(shapes, 403)!;
    expect(resolveShapeCell(afterDoc, afterField, 'Color', 'Character', 0)?.cell.value.toUpperCase()).toBe('#FF0000');

    const afterLockedChild = findShapeDeep(shapes, 405)!;
    expect(resolveShapeCell(afterDoc, afterLockedChild, 'Color', 'Character', 0)?.cell.value.toUpperCase()).toBe('#FF0000');

    const afterLockedRoot = findShapeDeep(shapes, 406)!;
    expect(resolveShapeCell(afterDoc, afterLockedRoot, 'Color', 'Character', 0)?.cell.value.toUpperCase()).toBe('#000000');

    // Undo and Redo must cleanly restore & reapply Character sections
    useEditorStore.getState().undo();
    const undoneDoc = useEditorStore.getState().doc;
    const undoneSparse = findShapeDeep(undoneDoc.pages[0].shapes, 401)!;
    expect(undoneSparse.sheet.sections.Character).toBeUndefined();
    expect(resolveShapeCell(undoneDoc, findShapeDeep(undoneDoc.pages[0].shapes, 402)!, 'Color', 'Character', 0)?.cell.value.toUpperCase()).toBe('#444444');
    expect(findShapeDeep(undoneDoc.pages[0].shapes, 403)!.sheet.sections.Character).toBeUndefined();
    expect(resolveShapeCell(undoneDoc, findShapeDeep(undoneDoc.pages[0].shapes, 405)!, 'Color', 'Character', 0)?.cell.value.toUpperCase()).toBe('#000000');

    useEditorStore.getState().redo();
    const redoneDoc = useEditorStore.getState().doc;
    expect(resolveShapeCell(redoneDoc, findShapeDeep(redoneDoc.pages[0].shapes, 401)!, 'Color', 'Character', 2)?.cell.value.toUpperCase()).toBe('#FF0000');
    expect(resolveShapeCell(redoneDoc, findShapeDeep(redoneDoc.pages[0].shapes, 405)!, 'Color', 'Character', 0)?.cell.value.toUpperCase()).toBe('#FF0000');
  });
});

describe.skipIf(!fs.existsSync(TWR_PRI_FILE))('TWR PRI.vsdx sanitize & quick style regression', () => {
  it('sanitizes full page when only one shape is selected, preserves green flags, and recolors all target text', async () => {
    const bytes = new Uint8Array(fs.readFileSync(TWR_PRI_FILE));
    await useEditorStore.getState().openFileBytes(bytes, path.basename(TWR_PRI_FILE));

    const loadedDoc = useEditorStore.getState().doc;
    const page0 = loadedDoc.pages[0];
    expect(page0.shapes.length).toBeGreaterThan(0);

    // Select only ONE shape (not Select All)
    useEditorStore.getState().selectShapes([page0.shapes[0].id]);
    useEditorStore.getState().sanitizeStencilColouring();

    const sanitizedDoc = useEditorStore.getState().doc;
    const sanitizedPage = sanitizedDoc.pages[0];

    const totalPageRefs = sanitizedPage.shapes.reduce((n, s) => n + countFlagRefs(s), 0);
    expect(totalPageRefs).toBe(0);

    const usedMasters = new Set<number>();
    const collectUsed = (s: VShape): void => {
      if (s.masterId !== undefined) usedMasters.add(s.masterId);
      s.shapes.forEach(collectUsed);
    };
    sanitizedPage.shapes.forEach(collectUsed);
    let totalMasterRefs = 0;
    for (const mid of usedMasters) {
      const m = sanitizedDoc.masters[mid];
      if (!m) continue;
      totalMasterRefs += m.shapes.reduce((n, s) => n + countFlagRefs(s), 0);
    }
    expect(totalMasterRefs).toBe(0);

    // Flagged green shapes must keep #00b050
    const s1127 = findShapeDeep(sanitizedPage.shapes, 1127);
    if (s1127) {
      expect(resolveShapeCell(sanitizedDoc, s1127, 'Color', 'Character', 0)?.cell.value.toLowerCase()).toBe('#00b050');
    }
    const s1437 = findShapeDeep(sanitizedPage.shapes, 1437);
    if (s1437) {
      expect(resolveShapeCell(sanitizedDoc, s1437, 'Color', 'Character', 0)?.cell.value.toLowerCase()).toBe('#00b050');
    }

    // Select all top-level shapes on page 1 and apply Removal preset
    useEditorStore.getState().selectShapes(sanitizedPage.shapes.map((s) => s.id));
    useEditorStore.getState().applyQuickStyle('#F2DCDA', '#FF0000', '#FF0000', 'Removal');

    const styledDoc = useEditorStore.getState().doc;
    const styledPage = styledDoc.pages[0];

    for (const id of [3674, 1437, 1125]) {
      const sh = findShapeDeep(styledPage.shapes, id);
      expect(sh, `Shape ${id} should exist`).toBeDefined();
      expect(
        resolveShapeCell(styledDoc, sh!, 'Color', 'Character', 0)?.cell.value.toUpperCase(),
        `Shape ${id} Character[0].Color`,
      ).toBe('#FF0000');
    }

    const s1424 = findShapeDeep(styledPage.shapes, 1424);
    expect(s1424, 'Shape 1424 should exist').toBeDefined();
    for (const ix of [0, 1, 2]) {
      expect(
        resolveShapeCell(styledDoc, s1424!, 'Color', 'Character', ix)?.cell.value.toUpperCase(),
        `Shape 1424 Character[${ix}].Color`,
      ).toBe('#FF0000');
    }
  });
});

describe.skipIf(!fs.existsSync(STENCILS_DIR))('reference stencils sanitizeColouring', () => {
  it('leaves zero remaining IsFor* references across all reference .vssx stencils and round-trips export', async () => {
    const { exportStencilToVssx } = await import('@/core/stencils/stencilManager');
    const files = fs.readdirSync(STENCILS_DIR).filter((f) => f.endsWith('.vssx')).sort();
    expect(files.length).toBeGreaterThan(0);
    for (const file of files) {
      const { stencil } = await loadStencilFromBytes(
        new Uint8Array(fs.readFileSync(path.join(STENCILS_DIR, file))),
        file,
      );
      let remaining = 0;
      let hasFlagsAfter = false;
      const sanitizedMasters = stencil.masters.map((m) => {
        const clone = structuredClone(m);
        const r = sanitizeColouring(clone.shapes);
        remaining += r.remainingReferences;
        if (clone.shapes.some((s) => hasColouringFlags(s))) {
          hasFlagsAfter = true;
        }
        return clone;
      });
      expect(remaining, `${file} should have 0 remaining IsFor* refs`).toBe(0);
      expect(hasFlagsAfter, `${file} should have no colouring flags after`).toBe(false);

      const exportedBytes = await exportStencilToVssx({ ...stencil, masters: sanitizedMasters });
      const { stencil: reloaded, warnings } = await loadStencilFromBytes(exportedBytes, file);
      expect(warnings, `${file} reload warnings`).toEqual([]);
      expect(reloaded.masters.length, `${file} master count`).toBe(stencil.masters.length);
      for (const rm of reloaded.masters) {
        expect(rm.shapes.some((s) => hasColouringFlags(s)), `${file} ${rm.name} reloaded flags`).toBe(false);
      }
    }
  }, 15_000);

  it('tracks isDirty on opened stencils across sanitizeOpenStencilsColouring, exportStencil, and closeStencil', async () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');

    // Open two real stencils (one with flags, one already clean)
    const sheetBasicsBytes = new Uint8Array(
      fs.readFileSync(path.join(STENCILS_DIR, 'TDP - Sheet Basics.vssx')),
    );
    const om200LayoutBytes = new Uint8Array(
      fs.readFileSync(path.join(STENCILS_DIR, 'TDP - OM-200 Config Layout.vssx')),
    );
    await useEditorStore.getState().openStencilFile(sheetBasicsBytes, 'TDP - Sheet Basics.vssx');
    await useEditorStore.getState().openStencilFile(om200LayoutBytes, 'TDP - OM-200 Config Layout.vssx');

    const loaded = useEditorStore.getState().stencils.filter((s) => !s.id.startsWith('builtin-'));
    expect(loaded.length).toBeGreaterThanOrEqual(2);
    const basics = loaded.find((s) => s.fileName === 'TDP - Sheet Basics.vssx')!;
    const clean = loaded.find((s) => s.fileName === 'TDP - OM-200 Config Layout.vssx')!;
    expect(basics.isDirty).toBe(false);
    expect(clean.isDirty).toBe(false);

    useEditorStore.getState().sanitizeOpenStencilsColouring();

    const afterSanitize = useEditorStore.getState().stencils;
    const basicsAfter = afterSanitize.find((s) => s.id === basics.id)!;
    const cleanAfter = afterSanitize.find((s) => s.id === clean.id)!;
    expect(basicsAfter.isDirty).toBe(true);
    expect(cleanAfter.isDirty).toBe(false);
    for (const m of basicsAfter.masters) {
      expect(m.shapes.some((s) => hasColouringFlags(s))).toBe(false);
    }

    await useEditorStore.getState().exportStencil(basics.id);
    expect(
      useEditorStore.getState().stencils.find((s) => s.id === basics.id)?.isDirty,
    ).toBe(false);

    // Built-in stencils cannot be closed; opened stencils can
    const builtinId = useEditorStore.getState().stencils.find((s) => s.id.startsWith('builtin-'))!.id;
    useEditorStore.getState().closeStencil(builtinId);
    expect(useEditorStore.getState().stencils.some((s) => s.id === builtinId)).toBe(true);

    useEditorStore.getState().closeStencil(basics.id);
    useEditorStore.getState().closeStencil(clean.id);
    expect(useEditorStore.getState().stencils.some((s) => s.id === basics.id)).toBe(false);
    expect(useEditorStore.getState().stencils.some((s) => s.id === clean.id)).toBe(false);
  });
});

describe('Tooling Recolor & Remove by Color (with Undo/Redo)', () => {
  it('recolors matching shapes from one style to another and removes shapes by color with Undo/Redo', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');

    // Create 3 shapes: Installing green, Removal red, and a borderless Removal red text box
    const installBox = createShape({ id: 701, width: 2, height: 1, pinX: 3, pinY: 5, text: 'Install' });
    installBox.sheet.cells.LineColor = createCell('LineColor', '#00B050', { unit: 'COLOR' });
    installBox.sheet.cells.FillForegnd = createCell('FillForegnd', '#EBF1DF', { unit: 'COLOR' });
    installBox.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [{ index: 0, cells: { Color: createCell('Color', '#00B050', { unit: 'COLOR' }) } }],
    };

    const removeBox = createShape({ id: 702, width: 2, height: 1, pinX: 6, pinY: 5, text: 'Remove' });
    removeBox.sheet.cells.LineColor = createCell('LineColor', '#FF0000', { unit: 'COLOR' });
    removeBox.sheet.cells.FillForegnd = createCell('FillForegnd', '#F2DCDA', { unit: 'COLOR' });
    removeBox.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [{ index: 0, cells: { Color: createCell('Color', '#FF0000', { unit: 'COLOR' }) } }],
    };

    const borderlessRedText = createShape({ id: 703, width: 2, height: 1, pinX: 9, pinY: 5, text: 'Note' });
    borderlessRedText.sheet.cells.LinePattern = createCell('LinePattern', 0, { unit: 'NUM' });
    borderlessRedText.sheet.cells.FillPattern = createCell('FillPattern', 0, { unit: 'NUM' });
    borderlessRedText.sheet.sections.Character = {
      name: 'Character',
      cells: {},
      rows: [{ index: 0, cells: { Color: createCell('Color', '#FF0000', { unit: 'COLOR' }) } }],
    };

    const baseDoc = useEditorStore.getState().doc;
    const pid = baseDoc.pages[0].id;
    useEditorStore.setState({
      doc: {
        ...baseDoc,
        pages: [{ ...baseDoc.pages[0], shapes: [installBox, removeBox, borderlessRedText] }],
      },
      activePageId: pid,
    });

    // 1. Recolor Installing -> Default
    useEditorStore.getState().recolorShapesByStyle('Installing', 'Default');
    let d = useEditorStore.getState().doc;
    let s701 = findShapeDeep(d.pages[0].shapes, 701)!;
    expect(s701.sheet.cells.LineColor?.value.toUpperCase()).toBe('#000000');
    expect(s701.sheet.cells.FillForegnd?.value.toUpperCase()).toBe('#FFFFFF');
    expect(s701.sheet.sections.Character?.rows[0].cells.Color?.value.toUpperCase()).toBe('#000000');

    // Undo Recolor restores Installing green
    useEditorStore.getState().undo();
    d = useEditorStore.getState().doc;
    s701 = findShapeDeep(d.pages[0].shapes, 701)!;
    expect(s701.sheet.cells.LineColor?.value.toUpperCase()).toBe('#00B050');

    // Redo Recolor reapplies Default
    useEditorStore.getState().redo();
    d = useEditorStore.getState().doc;
    expect(findShapeDeep(d.pages[0].shapes, 701)!.sheet.cells.LineColor?.value.toUpperCase()).toBe('#000000');

    // 2. Remove by Color (Removal) deletes 702 & 703, keeps 701
    useEditorStore.getState().removeShapesByStyle('Removal');
    d = useEditorStore.getState().doc;
    expect(d.pages[0].shapes.map((s) => s.id)).toEqual([701]);

    // Undo Remove restores 702 & 703
    useEditorStore.getState().undo();
    d = useEditorStore.getState().doc;
    expect(d.pages[0].shapes.map((s) => s.id)).toEqual([701, 702, 703]);

    // Redo Remove deletes them again
    useEditorStore.getState().redo();
    d = useEditorStore.getState().doc;
    expect(d.pages[0].shapes.map((s) => s.id)).toEqual([701]);
  });

  it('recolors and removes all #00B050 Installing shapes on TWR PRI.vsdx including LockDelete=1 and text-only shapes', async () => {
    if (!fs.existsSync(TWR_PRI_FILE)) return;
    const bytes = new Uint8Array(fs.readFileSync(TWR_PRI_FILE));
    await useEditorStore.getState().openFileBytes(bytes, path.basename(TWR_PRI_FILE));
    useEditorStore.getState().sanitizeStencilColouring();

    const countGreenShapes = (doc: VDocument): number => {
      let count = 0;
      const walk = (s: VShape): void => {
        const lp = Number(resolveShapeCell(doc, s, 'LinePattern')?.cell.value ?? 1);
        const lw = Number(resolveShapeCell(doc, s, 'LineWeight')?.cell.value ?? 0.01);
        const fp = Number(resolveShapeCell(doc, s, 'FillPattern')?.cell.value ?? 1);
        const lc = lp !== 0 && lw > 0 ? resolveShapeCell(doc, s, 'LineColor')?.cell.value?.toUpperCase() : undefined;
        const ff = fp !== 0 ? resolveShapeCell(doc, s, 'FillForegnd')?.cell.value?.toUpperCase() : undefined;
        const c0 = resolveShapeCell(doc, s, 'Color', 'Character', 0)?.cell.value?.toUpperCase();
        if (lc === '#00B050' || ff === '#00B050' || c0 === '#00B050') count += 1;
        s.shapes.forEach(walk);
      };
      doc.pages[0].shapes.forEach(walk);
      return count;
    };

    expect(countGreenShapes(useEditorStore.getState().doc)).toBeGreaterThan(0);

    // Recolor Installing -> Default must catch Shape 1127 & LockDelete=1 subshapes
    useEditorStore.getState().recolorShapesByStyle('Installing', 'Default');
    expect(countGreenShapes(useEditorStore.getState().doc)).toBe(0);

    // Undo restores Installing green, then Remove by Color (Installing) removes all of them
    useEditorStore.getState().undo();
    expect(countGreenShapes(useEditorStore.getState().doc)).toBeGreaterThan(0);
    useEditorStore.getState().removeShapesByStyle('Installing');
    expect(countGreenShapes(useEditorStore.getState().doc)).toBe(0);
  });
});
