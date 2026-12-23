import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { createCell, createDocument, createPage, createShape } from '@/core/document/factory';
import {
  buildShapeTextLayout,
  renderPageToSvgString,
  trimTrailingWhitespaceSpans,
} from '@/core/formats/print/pdfExport';
import { readVsd } from '@/core/formats/vsd/chunkParsers';
import { readVsdx } from '@/core/formats/vsdx/reader';
import { writeVsdx } from '@/core/formats/vsdx/writer';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import { findShapeChain, getShapeBoundingBoxInPage } from '@/core/geometry/transforms';
import { detectLineJumps } from '@/core/routing/connectorRouter';
import {
  evaluateSetAtRefWrite,
  executeShapeAction,
  ShapeSheetEvaluator,
} from '@/core/shapesheet/evaluator';
import { resolveEffectiveSections, resolveShapeCell } from '@/core/shapesheet/inheritance';
import {
  cleanVisioActionLabel,
  collectShapeActionGroups,
  collectShapeActions,
} from '@/core/shapesheet/shapeActions';
import { instantiateMaster, loadStencilFromBytes } from '@/core/stencils/stencilManager';
import { computeDynamicGrid, SCREEN_DPI } from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VPage, VShape } from '@/types/visio';

const REF_DIR = path.resolve(process.cwd(), 'references');
const MODERN_DRAWING = path.join(
  REF_DIR,
  'drawings',
  'FIG 2-02 - REM - RACK 01 - 126.200 MHz - TWR PRI.vsdx',
);
const LEGACY_DRAWING = path.join(
  REF_DIR,
  'drawings',
  'legacy',
  'CCR BARRINGTON Fig 01 - 234.7.vsd',
);
const STENCILS_DIR = path.join(REF_DIR, 'stencils');

const hasModern = fs.existsSync(MODERN_DRAWING);
const hasLegacy = fs.existsSync(LEGACY_DRAWING);
const hasStencils = fs.existsSync(STENCILS_DIR);

const STENCIL_FILES = hasStencils
  ? fs
      .readdirSync(STENCILS_DIR)
      .filter((f) => f.toLowerCase().endsWith('.vssx'))
      .sort()
  : [];

function countAllShapes(shapes: readonly VShape[]): number {
  let count = 0;
  for (const s of shapes) {
    count += 1;
    if (s.shapes.length > 0) count += countAllShapes(s.shapes);
  }
  return count;
}

function countGeometryRows(shapes: readonly VShape[]): number {
  let count = 0;
  for (const s of shapes) {
    for (const sec of Object.values(s.sheet.sections)) {
      if (sec.name === 'Geometry') {
        count += sec.rows.length;
      }
    }
    if (s.shapes.length > 0) count += countGeometryRows(s.shapes);
  }
  return count;
}

function collectShapeStats(shapes: readonly VShape[]) {
  let flipX = 0;
  let flipY = 0;
  let txtXform = 0;
  let nurbsFormula = 0;
  let objType2 = 0;
  const walk = (list: readonly VShape[]) => {
    for (const s of list) {
      if ((s.sheet.cells.FlipX?.numericValue ?? 0) !== 0) flipX += 1;
      if ((s.sheet.cells.FlipY?.numericValue ?? 0) !== 0) flipY += 1;
      if (s.sheet.cells.TxtPinX !== undefined && s.sheet.cells.TxtWidth !== undefined && s.text?.length) {
        txtXform += 1;
      }
      if ((s.sheet.cells.ObjType?.numericValue ?? 0) === 2) objType2 += 1;
      for (const sec of Object.values(s.sheet.sections)) {
        if (sec.name === 'Geometry') {
          for (const row of sec.rows) {
            if (row.type === 'NURBSTo' && (row.cells.E?.value ?? '').startsWith('NURBS(')) {
              nurbsFormula += 1;
            }
          }
        }
      }
      if (s.shapes.length > 0) walk(s.shapes);
    }
  };
  walk(shapes);
  return { flipX, flipY, txtXform, nurbsFormula, objType2 };
}

function readBytes(filePath: string): Uint8Array {
  return new Uint8Array(fs.readFileSync(filePath));
}

describe.skipIf(!hasModern)('Modern Visio Pro drawing compatibility (FIG 2-02)', () => {
  it('loads, evaluates with 0 errors, exposes Master-inherited Property rows, and round-trips metadata', async () => {
    const fileName = path.basename(MODERN_DRAWING);
    const { document: doc, warnings } = await readVsdx(readBytes(MODERN_DRAWING), { fileName });

    expect(warnings).toEqual([]);
    expect(doc.pages.length).toBeGreaterThanOrEqual(1);
    expect(countAllShapes(doc.pages[0].shapes)).toBe(1666);

    const evaluator = new ShapeSheetEvaluator();
    const report = evaluator.evaluateDocument(doc);
    expect(report.cycles).toEqual([]);
    expect(report.errors).toEqual([]);

    // Verify Master-inherited User rows on Page 0 and Property rows on Document Stencil masters (e.g. Master 102 R&S 4200)
    let inheritedUserShapes = 0;
    const scanUsers = (shapes: readonly VShape[]) => {
      for (const s of shapes) {
        const eff = resolveEffectiveSections(doc, s).User;
        if (eff && eff.rows.length > 0) {
          inheritedUserShapes += 1;
        }
        if (s.shapes.length > 0) scanUsers(s.shapes);
      }
    };
    scanUsers(doc.pages[0].shapes);
    expect(inheritedUserShapes).toBeGreaterThan(0);

    const rsMaster = doc.masters[102];
    expect(rsMaster).toBeDefined();
    const instRs = instantiateMaster(doc, doc.pages[0], rsMaster, { pinX: 5, pinY: 5, shapeId: 90000 });
    const effProp = resolveEffectiveSections(doc, instRs.shape).Property;
    expect(effProp?.rows.length).toBe(5);

    // Verify metadata round-trip
    doc.metadata.manager = 'QA Lead';
    doc.metadata.company = 'OpenVisio';
    doc.metadata.customProperties = {
      ...(doc.metadata.customProperties ?? {}),
      OpenVisioCheck: 'PASS',
    };
    const saved = await writeVsdx(doc);
    const { document: reloaded, warnings: reloadWarnings } = await readVsdx(saved, { fileName });
    expect(reloadWarnings).toEqual([]);
    expect(reloaded.metadata.manager).toBe('QA Lead');
    expect(reloaded.metadata.company).toBe('OpenVisio');
    expect(reloaded.metadata.customProperties?.OpenVisioCheck).toBe('PASS');
  });
});

describe.skipIf(!hasStencils || STENCIL_FILES.length === 0)(
  'Real Visio Pro stencils compatibility, dropping, custom data & Actions',
  () => {
    for (const stencilFile of STENCIL_FILES) {
      it(`loads, evaluates, and drops every non-divider master in ${stencilFile} with 0 errors`, async () => {
        const bytes = readBytes(path.join(STENCILS_DIR, stencilFile));
        const { stencil, warnings } = await loadStencilFromBytes(bytes, stencilFile);
        expect(warnings).toEqual([]);
        expect(stencil.masters.length).toBeGreaterThan(0);

        const evaluator = new ShapeSheetEvaluator();
        const page = createPage({ id: 0, name: 'DropTest', width: 17, height: 11 });
        const doc = createDocument({
          title: 'DropTest',
          fileName: 'DropTest.vsdx',
          pages: [page],
        });

        let cursor = 100;
        let droppedCount = 0;

        for (const master of stencil.masters) {
          if (master.shapes.length === 0) continue; // skip divider headers
          const inst = instantiateMaster(doc, page, master, {
            pinX: 5,
            pinY: 5,
            shapeId: cursor,
          });
          cursor += Math.max(200, countAllShapes([inst.shape]) + 10);
          page.shapes.push(inst.shape);
          droppedCount += 1;
        }

        expect(droppedCount).toBeGreaterThan(0);
        const report = evaluator.evaluateDocument(doc);
        expect(report.cycles, `Cycles in ${stencilFile}`).toEqual([]);
        expect(report.errors, `Errors in ${stencilFile}`).toEqual([]);
      });
    }

    it('avoids cross-stencil Master ID collisions and anchors multi-top-shape masters as a single Group', async () => {
      const auxBytes = readBytes(path.join(STENCILS_DIR, 'TDP - Auxiliary Equipment.vssx'));
      const omBytes = readBytes(path.join(STENCILS_DIR, 'TDP - OM-200 Config Layout.vssx'));
      const rsBytes = readBytes(path.join(STENCILS_DIR, 'TDP - Rohde & Schwartz.vssx'));

      const aux = (await loadStencilFromBytes(auxBytes, 'TDP - Auxiliary Equipment.vssx')).stencil;
      const om = (await loadStencilFromBytes(omBytes, 'TDP - OM-200 Config Layout.vssx')).stencil;
      const rs = (await loadStencilFromBytes(rsBytes, 'TDP - Rohde & Schwartz.vssx')).stencil;

      const pmu = aux.masters.find((m) => m.name.includes('PMU'));
      const sl4 = om.masters.find((m) => m.name.includes('SL4'));
      const xu4200 = rs.masters.find((m) => m.name.includes('XU4200') && m.name.includes('FULL'));
      expect(pmu).toBeDefined();
      expect(sl4).toBeDefined();
      expect(xu4200).toBeDefined();
      expect(pmu!.id).toBe(sl4!.id); // confirms collision case exists

      const page = createPage({ id: 0, name: 'CollisionTest', width: 17, height: 11 });
      const doc = createDocument({ title: 'CollisionTest', fileName: 'c.vsdx', pages: [page] });

      const instPmu = instantiateMaster(doc, page, pmu!, { pinX: 3, pinY: 5, shapeId: 100 });
      const instSl4 = instantiateMaster(doc, page, sl4!, { pinX: 7, pinY: 5, shapeId: 500 });
      const instXu = instantiateMaster(doc, page, xu4200!, { pinX: 12, pinY: 5, shapeId: 900 });
      page.shapes.push(instPmu.shape, instSl4.shape, instXu.shape);

      // Distinct master IDs registered
      expect(instPmu.registeredMaster.id).not.toBe(instSl4.registeredMaster.id);
      expect(instXu.shape.type).toBe('Group');
      expect(instXu.shape.shapes.length).toBe(48);

      const ev = new ShapeSheetEvaluator();
      const report = ev.evaluateDocument(doc);
      expect(report.cycles).toEqual([]);
      expect(report.errors).toEqual([]);

      const xuChain = findShapeChain(page.shapes, instXu.shape.id)!;
      const xuBox = getShapeBoundingBoxInPage(xuChain, doc);
      expect(xuBox.width).toBeGreaterThan(0);
      expect(xuBox.height).toBeGreaterThan(0);
      expect(xuBox.x + xuBox.width * 0.5).toBeCloseTo(12, 1);
      expect(xuBox.y + xuBox.height * 0.5).toBeCloseTo(5, 1);

      const paths = buildShapePaths(instXu.shape.shapes[0], { doc });
      expect(paths.length).toBeGreaterThanOrEqual(0);
    });

    it('recalculates custom User.RUCount / SETATREF resize and executes mutually exclusive Actions', async () => {
      const rackBytes = readBytes(path.join(STENCILS_DIR, 'TDP - Rack Items.vssx'));
      const auxBytes = readBytes(path.join(STENCILS_DIR, 'TDP - Auxiliary Equipment.vssx'));

      const rack = (await loadStencilFromBytes(rackBytes, 'TDP - Rack Items.vssx')).stencil;
      const aux = (await loadStencilFromBytes(auxBytes, 'TDP - Auxiliary Equipment.vssx')).stencil;

      const rackItem = rack.masters.find((m) => m.name.includes('1-40 RU Rack Item'));
      const pmu = aux.masters.find((m) => m.name.includes('PMU'));
      expect(rackItem).toBeDefined();
      expect(pmu).toBeDefined();

      const page = createPage({ id: 0, name: 'CustomDataTest', width: 17, height: 11 });
      const doc = createDocument({ title: 'CustomData', fileName: 'cd.vsdx', pages: [page] });

      const instRack = instantiateMaster(doc, page, rackItem!, { pinX: 5, pinY: 5, shapeId: 100 });
      const instPmu = instantiateMaster(doc, page, pmu!, { pinX: 10, pinY: 5, shapeId: 500 });
      page.shapes.push(instRack.shape, instPmu.shape);

      const ev = new ShapeSheetEvaluator();
      ev.evaluateDocument(doc);

      // SETATREF resize on 1-40 RU Rack Item (0.25" per RU -> Height 1.0" = 4 RUs)
      const setTarget = evaluateSetAtRefWrite(doc, page, instRack.shape, 'Height', 1.0);
      expect(setTarget).not.toBeNull();
      expect(setTarget!.rowKey).toBe('RUCount');
      expect(Math.round(setTarget!.computedValue)).toBe(4);

      // Update User.RUCount -> Height updates live while preserving formula
      const rackUserSec = instRack.shape.sheet.sections.User;
      const ruRow = rackUserSec?.rows.find((r) => r.name === 'RUCount');
      expect(ruRow).toBeDefined();
      ruRow!.cells.Value = createCell('Value', 4, { unit: 'NUM' });
      ev.evaluateDocument(doc);
      const newH = resolveShapeCell(doc, instRack.shape, 'Height')?.cell.numericValue ?? 0;
      expect(newH).toBeCloseTo(1.0, 2);

      // Execute Actions.Install on PMU / MEV (lives on child shape[0])
      const actionOwner = Object.values(resolveEffectiveSections(doc, instPmu.shape)).some(
        (e) => e.section.name === 'Actions',
      )
        ? instPmu.shape
        : instPmu.shape.shapes[0];
      expect(actionOwner).toBeDefined();

      const res = executeShapeAction(doc, page, actionOwner, 'Install');
      expect(res).not.toBeNull();
      expect(res!.patches.length).toBeGreaterThan(0);
      for (const patch of res!.patches) {
        const target = findShapeChain(page.shapes, patch.shapeId)?.at(-1);
        expect(target).toBeDefined();
        if (patch.sectionKey && patch.rowKey !== undefined) {
          const sec = (target!.sheet.sections[patch.sectionKey] ??= {
            name: patch.sectionKey,
            cells: {},
            rows: [],
          });
          let row = sec.rows.find((r) => r.name === patch.rowKey || r.index === patch.rowKey);
          if (!row && patch.clonedFromMasterRow) {
            row = structuredClone(patch.clonedFromMasterRow);
            sec.rows.push(row);
          }
          if (row) row.cells[patch.cellName] = patch.cell;
        }
      }
      ev.evaluateDocument(doc);
      const isInstall = resolveShapeCell(doc, actionOwner, 'Value', 'User', 'IsForInstall')?.cell
        .numericValue;
      const isRemove = resolveShapeCell(doc, actionOwner, 'Value', 'User', 'IsForRemove')?.cell
        .numericValue;
      expect(isInstall).toBe(1);
      expect(isRemove).toBe(0);
    });
  },
);

describe.skipIf(!hasLegacy)('Legacy binary VSD v11 compatibility & performance (CCR BARRINGTON)', () => {
  it('orders geometry rows by the GeometryList child order (MoveTo first, no stray diagonal segments)', () => {
    const result = readVsd(readBytes(LEGACY_DRAWING), path.basename(LEGACY_DRAWING));
    let sections = 0;
    let leadingLineTo = 0;

    const visit = (shapes: VShape[]): void => {
      for (const shape of shapes) {
        for (const section of Object.values(shape.sheet.sections)) {
          if (section.name !== 'Geometry' || section.rows.length === 0) continue;
          sections += 1;
          const first = section.rows[0].type;
          if (first === 'LineTo' || first === 'ArcTo') leadingLineTo += 1;
          section.rows.forEach((row, i) => expect(row.index).toBe(i + 1));
        }
        visit(shape.shapes);
      }
    };
    for (const page of result.document.pages) visit(page.shapes);

    expect(sections).toBeGreaterThan(500);
    expect(leadingLineTo).toBe(0);
  });

  it('defaults legacy shapes without a local fill to no fill (text boxes must not clip lines)', () => {
    const result = readVsd(readBytes(LEGACY_DRAWING), path.basename(LEGACY_DRAWING));
    let textOnlyNoFill = 0;
    let total = 0;
    const visit = (shapes: VShape[]): void => {
      for (const shape of shapes) {
        total += 1;
        const hasText = !!shape.text && shape.text.length > 0;
        const hasGeom = Object.values(shape.sheet.sections).some((x) => x.name === 'Geometry');
        if (hasText && !hasGeom) {
          expect(Number(shape.sheet.cells.FillPattern?.value)).toBe(0);
          textOnlyNoFill += 1;
        }
        visit(shape.shapes);
      }
    };
    for (const page of result.document.pages) visit(page.shapes);
    expect(total).toBeGreaterThan(500);
    expect(textOnlyNoFill).toBeGreaterThan(100);
  });

  it('reads the legacy font face table so Character Font ids resolve (Arial)', () => {
    const result = readVsd(readBytes(LEGACY_DRAWING), path.basename(LEGACY_DRAWING));
    expect(result.document.faceNames[4]).toBe('Arial');
    expect(result.warnings).toEqual([]);
  });

  it('decodes 3 pages with 0 warnings, FlipX, TxtXForm, real NURBS, no forced ObjType=2, and fast jump detection', () => {
    const fileName = path.basename(LEGACY_DRAWING);
    const result = readVsd(readBytes(LEGACY_DRAWING), fileName);

    expect(result.version).toBe(11);
    expect(result.warnings).toEqual([]);
    expect(result.document.pages.length).toBe(3);

    let totalFlipX = 0;
    let totalTxtXform = 0;
    let totalNurbs = 0;
    let totalObjType2 = 0;

    for (const page of result.document.pages) {
      expect(page.sheet.cells.PageWidth?.numericValue).toBeCloseTo(17, 1);
      expect(page.sheet.cells.PageHeight?.numericValue).toBeCloseTo(11, 1);
      expect(countAllShapes(page.shapes)).toBeGreaterThan(100);
      expect(countGeometryRows(page.shapes)).toBeGreaterThan(500);

      const stats = collectShapeStats(page.shapes);
      totalFlipX += stats.flipX;
      totalTxtXform += stats.txtXform;
      totalNurbs += stats.nurbsFormula;
      totalObjType2 += stats.objType2;
    }

    expect(totalFlipX).toBeGreaterThan(0);
    expect(totalTxtXform).toBeGreaterThan(0);
    expect(totalNurbs).toBeGreaterThan(0);
    expect(totalObjType2).toBe(0);

    const page0Text = result.document.pages[0].shapes
      .map((s) => (s.text ?? []).map((t) => t.text).join(''))
      .join(' ');
    expect(page0Text).toContain('234.7');

    // Performance check: line-jump detection across Page-1 polylines completes well under 100 ms
    const polylines = result.document.pages[0].shapes
      .map((s) => {
        const g0 = s.sheet.sections['Geometry:0'];
        if (!g0 || g0.rows.length < 2) return null;
        return g0.rows
          .filter((r) => r.type === 'MoveTo' || r.type === 'LineTo')
          .map((r) => ({
            x: (s.sheet.cells.PinX?.numericValue ?? 0) + (r.cells.X?.numericValue ?? 0),
            y: (s.sheet.cells.PinY?.numericValue ?? 0) + (r.cells.Y?.numericValue ?? 0),
          }));
      })
      .filter((p): p is Array<{ x: number; y: number }> => p !== null && p.length >= 2);

    const t0 = performance.now();
    for (let i = 0; i < polylines.length; i += 1) {
      detectLineJumps(polylines[i], polylines.slice(i + 1));
    }
    const elapsedMs = performance.now() - t0;
    expect(elapsedMs).toBeLessThan(100);
  });
});

function applyShapeAction(
  doc: VDocument,
  page: VPage,
  ownerShape: VShape,
  actionKey: string | number,
  ev: ShapeSheetEvaluator,
) {
  const res = executeShapeAction(doc, page, ownerShape, actionKey);
  expect(res).not.toBeNull();
  for (const patch of res!.patches) {
    const target = findShapeChain(page.shapes, patch.shapeId)?.at(-1);
    expect(target).toBeDefined();
    if (!patch.sectionKey || patch.rowKey === undefined) {
      target!.sheet.cells[patch.cellName] = patch.cell;
      continue;
    }
    const sec = (target!.sheet.sections[patch.sectionKey] ??= {
      name: patch.sectionKey,
      cells: {},
      rows: [],
    });
    let row = sec.rows.find((r) => r.name === patch.rowKey || r.index === patch.rowKey);
    if (!row && patch.clonedFromMasterRow) {
      row = structuredClone(patch.clonedFromMasterRow);
      sec.rows.push(row);
    }
    if (row) {
      row.cells[patch.cellName] = patch.cell;
    }
  }
  ev.evaluateDocument(doc);
  return res!;
}

describe('Shape actions, wrapped line alignment & arrow-key nudging regressions', () => {
  it('cleans Visio hotkey markers from action menu labels', () => {
    expect(cleanVisioActionLabel('Hide E&nvelope')).toBe('Hide Envelope');
    expect(cleanVisioActionLabel('_Set to Bi-&directional')).toBe('Set to Bi-directional');
    expect(cleanVisioActionLabel('A && B')).toBe('A & B');
    expect(cleanVisioActionLabel('F→M')).toBe('F→M');
  });

  it('trims trailing whitespace spans on wrapped lines without mutating input', () => {
    const spans = [{ text: '126.200 MHz' }, { text: '                         ' }];
    expect(trimTrailingWhitespaceSpans(spans)).toEqual([{ text: '126.200 MHz' }]);
    expect(spans[1].text.length).toBe(25);
  });

  it('nudges selected shapes with zoom-scoped minor grid step', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const shape = createShape({
      id: 42,
      name: 'NudgeRect',
      pinX: 5,
      pinY: 5,
      width: 1,
      height: 1,
    });
    useEditorStore.getState().addShape(shape);
    useEditorStore.getState().setZoom(2);
    const step = computeDynamicGrid(2).minorStepIn;
    expect(step).toBeGreaterThan(0);

    useEditorStore.getState().selectShapes([shape.id]);
    useEditorStore.getState().moveSelectedShapes(step, 0);
    useEditorStore.getState().moveSelectedShapes(0, step);

    const movedPage = useEditorStore.getState().doc.pages[0];
    const moved = movedPage.shapes.find((s) => s.id === shape.id)!;
    expect(moved.sheet.cells.PinX?.numericValue).toBeCloseTo(5 + step, 6);
    expect(moved.sheet.cells.PinY?.numericValue).toBeCloseTo(5 + step, 6);
  });

  it.skipIf(!hasStencils)(
    'exposes Bix/Connector F→M↔M→F & ShowCON actions, toggles text field, and finds nested child actions in composite Groups',
    async () => {
      const basicsBytes = readBytes(path.join(STENCILS_DIR, 'TDP - Sheet Basics.vssx'));
      const auxBytes = readBytes(path.join(STENCILS_DIR, 'TDP - Auxiliary Equipment.vssx'));
      const basics = (await loadStencilFromBytes(basicsBytes, 'TDP - Sheet Basics.vssx')).stencil;
      const aux = (await loadStencilFromBytes(auxBytes, 'TDP - Auxiliary Equipment.vssx')).stencil;

      const bixMaster = basics.masters.find((m) => m.name === 'Bix / Connector');
      const pmuMaster = aux.masters.find((m) => m.name.includes('PMU'));
      expect(bixMaster).toBeDefined();
      expect(pmuMaster).toBeDefined();

      const page = createPage({ id: 0, name: 'BixActions', width: 17, height: 11 });
      const doc = createDocument({ title: 'BixActions', fileName: 'bix.vsdx', pages: [page] });

      const instBix = instantiateMaster(doc, page, bixMaster!, { pinX: 4, pinY: 5, shapeId: 100 });
      const instPmu = instantiateMaster(doc, page, pmuMaster!, { pinX: 9, pinY: 5, shapeId: 500 });
      page.shapes.push(instBix.shape, instPmu.shape);

      const ev = new ShapeSheetEvaluator();
      ev.evaluateDocument(doc);

      const initialActions = collectShapeActions(doc, instBix.shape);
      const labels = initialActions.map((a) => a.label);
      expect(labels).toContain('F→M');
      expect(labels).toContain('Hide Connection');
      expect(labels).toContain('Orientation: Left');
      expect(labels).toContain('Set Bix Mode');
      expect(labels.indexOf('Set Bix Mode')).toBeLessThan(labels.indexOf('Orientation: Left'));
      expect(labels.indexOf('Orientation: Left')).toBeLessThan(labels.indexOf('Hide Connection'));
      expect(labels.indexOf('Hide Connection')).toBeLessThan(labels.indexOf('F→M'));

      // Toggle IsMF -> M→F and verify child Field text updates
      applyShapeAction(doc, page, instBix.shape, 'IsMF', ev);
      expect(resolveShapeCell(doc, instBix.shape, 'Value', 'User', 'IsMF')?.cell.numericValue).toBe(1);
      expect(collectShapeActions(doc, instBix.shape).map((a) => a.label)).toContain('M→F');

      const findFieldText = (s: VShape): string[] => {
        const vals: string[] = [];
        for (const r of resolveEffectiveSections(doc, s).Field?.rows ?? []) {
          if (r.row.cells.Value?.value) vals.push(r.row.cells.Value.value);
        }
        for (const ch of s.shapes) vals.push(...findFieldText(ch));
        return vals;
      };
      expect(findFieldText(instBix.shape)).toContain('M → F');

      // Switch to Bix Mode -> hides IsMF & ShowCON
      applyShapeAction(doc, page, instBix.shape, 'ConnectorMode', ev);
      const bixModeLabels = collectShapeActions(doc, instBix.shape).map((a) => a.label);
      expect(bixModeLabels).toContain('Set Connector Mode');
      expect(bixModeLabels).not.toContain('M→F');
      expect(bixModeLabels).not.toContain('F→M');
      expect(bixModeLabels).not.toContain('Hide Connection');

      // Switch back to Connector Mode -> restores IsMF & ShowCON
      applyShapeAction(doc, page, instBix.shape, 'ConnectorMode', ev);
      const connModeLabels = collectShapeActions(doc, instBix.shape).map((a) => a.label);
      expect(connModeLabels).toContain('Set Bix Mode');
      expect(connModeLabels).toContain('Hide Connection');
      expect(connModeLabels).toContain('M→F');

      // Multi-child composite Group exposes nested Bix/Connector actions
      const pmuGroups = collectShapeActionGroups(doc, instPmu.shape);
      const hasNestedConnectorActions = pmuGroups.some((g) =>
        g.actions.some((a) => a.label === 'Set Bix Mode' || a.label === 'Set Connector Mode'),
      );
      expect(hasNestedConnectorActions).toBe(true);
    },
  );

  it.skipIf(!hasModern)(
    'strips trailing spaces on wrapped right-aligned Sheet.1127 text and toggles FIG 2-02 Shape 1866 ConnectorMode',
    async () => {
      const { document: doc } = await readVsdx(readBytes(MODERN_DRAWING), {
        fileName: path.basename(MODERN_DRAWING),
      });
      const page = doc.pages[0];
      const ev = new ShapeSheetEvaluator();
      ev.evaluateDocument(doc);

      // 1. Sheet.1127 wrapped right-aligned label
      const sheet1127 = findShapeChain(page.shapes, 1127)?.at(-1);
      expect(sheet1127).toBeDefined();
      const width = resolveShapeCell(doc, sheet1127!, 'Width')?.cell.numericValue ?? 2.75;
      const height = resolveShapeCell(doc, sheet1127!, 'Height')?.cell.numericValue ?? 1.75;
      const layout = buildShapeTextLayout(
        doc,
        sheet1127!,
        width * SCREEN_DPI,
        height * SCREEN_DPI,
        SCREEN_DPI,
      );
      expect(layout).not.toBeNull();
      const lineTexts = layout!.lines.map((l) => l.spans.map((sp) => sp.text).join(''));
      const twrIdx = lineTexts.findIndex((t) => t.includes('TWR PRI'));
      expect(twrIdx).toBeGreaterThan(0);
      const freqLine = lineTexts[twrIdx - 1];
      expect(freqLine).toBe('126.200 MHz');
      expect(layout!.lines[twrIdx - 1].horzAlign).toBe(2);
      expect(layout!.lines[twrIdx].horzAlign).toBe(2);

      // 2. Shape 1866 (Bix / Connector.161) starts in Bix Mode with F="Inh" overrides
      const shape1866 = findShapeChain(page.shapes, 1866)?.at(-1);
      expect(shape1866).toBeDefined();
      const beforeLabels = collectShapeActions(doc, shape1866!).map((a) => a.label);
      expect(beforeLabels).toContain('Set Connector Mode');
      expect(beforeLabels).not.toContain('F→M');

      applyShapeAction(doc, page, shape1866!, 'ConnectorMode', ev);
      const afterLabels = collectShapeActions(doc, shape1866!).map((a) => a.label);
      expect(afterLabels).toContain('Set Bix Mode');
      expect(afterLabels).toContain('Hide Connection');
      expect(afterLabels).toContain('F→M');
    },
  );

  it.skipIf(!hasModern)(
    'keeps FIG 2-02 Shape 4052 ("RX - REC") on a single line in layout and SVG export',
    async () => {
      const { document: doc } = await readVsdx(readBytes(MODERN_DRAWING), {
        fileName: path.basename(MODERN_DRAWING),
      });
      const page = doc.pages[0];
      const ev = new ShapeSheetEvaluator();
      ev.evaluateDocument(doc);

      const shape4052 = findShapeChain(page.shapes, 4052)?.at(-1);
      expect(shape4052).toBeDefined();
      const width = resolveShapeCell(doc, shape4052!, 'Width')?.cell.numericValue ?? 0.484375;
      const height = resolveShapeCell(doc, shape4052!, 'Height')?.cell.numericValue ?? 0.25;
      const layout = buildShapeTextLayout(
        doc,
        shape4052!,
        width * SCREEN_DPI,
        height * SCREEN_DPI,
        SCREEN_DPI,
      );
      expect(layout).not.toBeNull();
      const lineTexts = layout!.lines.map((l) => l.spans.map((sp) => sp.text).join('').trim());
      expect(lineTexts).toEqual(['RX - REC']);

      const svg = renderPageToSvgString(doc, page, { includeBackground: true, dpi: 96 });
      expect(svg).toContain('RX - REC');
    },
  );

  it.skipIf(!hasStencils)(
    'preserves exact XML master order and section headers in TDP - Rack Items.vssx',
    async () => {
      const rackPath = path.join(STENCILS_DIR, 'TDP - Rack Items.vssx');
      if (!fs.existsSync(rackPath)) return;
      const { stencil } = await loadStencilFromBytes(readBytes(rackPath), 'TDP - Rack Items.vssx');
      expect(stencil.masters).toHaveLength(26);
      expect(stencil.masters[0].id).toBe(31);
      expect(stencil.masters[13].id).toBe(70); // ------------ RANDOM RACK ITEMS
      expect(stencil.masters[13].shapes).toHaveLength(0);
      expect(stencil.masters[14].id).toBe(69); // MONITOR right after RANDOM RACK ITEMS
      expect(stencil.masters[15].id).toBe(47); // ----------- RADIOS -----------
      expect(stencil.masters[15].shapes).toHaveLength(0);
      expect(stencil.masters.slice(16).map((m) => m.id)).toEqual([
        38, 75, 76, 41, 44, 42, 64, 43, 86, 89,
      ]);
    },
  );
});
