import { beforeEach, describe, expect, it } from 'vitest';
import { createShape } from '@/core/document/factory';
import { applyMatrix, findShapeChain, getShapeLocalToPageMatrix } from '@/core/geometry/transforms';
import { useEditorStore } from '@/store/useEditorStore';

describe('useEditorStore', () => {
  beforeEach(() => {
    useEditorStore.getState().newDocument('flowchart');
  });

  it('starts on a Tabloid 11x17 Landscape sheet with Sheet Title, Sheet Info, and the 4 built-in stencils', () => {
    useEditorStore.getState().newDocument('blank');
    const blankState = useEditorStore.getState();
    const blankPage = blankState.doc.pages[0];
    expect(blankPage.sheet.cells.PageWidth?.numericValue).toBeCloseTo(17, 4);
    expect(blankPage.sheet.cells.PageHeight?.numericValue).toBeCloseTo(11, 4);
    expect(blankPage.sheet.cells.PrintPageOrientation?.numericValue).toBe(2);
    expect(blankPage.sheet.cells.PaperKind?.numericValue).toBe(4);
    expect(blankPage.sheet.cells.DrawingResizeType?.numericValue).toBe(2);
    expect(blankPage.shapes).toHaveLength(2);
    expect(blankState.selectedShapeIds).toHaveLength(0);
    expect(blankState.stencils).toHaveLength(4);
    const totalMasters = blankState.stencils.reduce((sum, st) => sum + st.masters.length, 0);
    expect(totalMasters).toBe(25);
  });

  it('initializes flowchart template with evaluated shapes and built-in stencils', () => {
    const state = useEditorStore.getState();
    const page = state.doc.pages[0];

    expect(state.stencils).toHaveLength(4);
    const totalMasters = state.stencils.reduce((sum, st) => sum + st.masters.length, 0);
    expect(totalMasters).toBe(25);

    // Start, Process Step 1, Decision + 2 glued connectors
    expect(page.shapes).toHaveLength(5);
    expect(page.connects).toHaveLength(4);

    // Selected shape is Process Step 1 with Owner, Status, Cost Shape Data rows
    expect(state.selectedShapeIds).toHaveLength(1);
    const selected = page.shapes.find((s) => s.id === state.selectedShapeIds[0]);
    expect(selected).toBeDefined();
    expect(selected?.text?.map((r) => r.text).join('')).toBe('Process Step 1');
    const propNames = selected?.sheet.sections.Property?.rows.map((r) => r.name) ?? [];
    expect(propNames).toContain('Owner');
    expect(propNames).toContain('Status');
    expect(propNames).toContain('Cost');

    // LocPinX/LocPinY evaluated for 2 x 1 Process Step 1
    expect(selected?.sheet.cells.LocPinX?.numericValue).toBeCloseTo(1.0, 4);
    expect(selected?.sheet.cells.LocPinY?.numericValue).toBeCloseTo(0.5, 4);
  });

  it('supports undo, redo, and explicit transactions (commit and rollback)', () => {
    const store = useEditorStore.getState();
    const shapeId = store.selectedShapeIds[0];
    const initialX = store.doc.pages[0].shapes.find((s) => s.id === shapeId)?.sheet.cells.PinX?.numericValue ?? 0;

    store.updateShapeCell(shapeId, 'PinX', '5.5', { formula: '5.5 in' });
    expect(useEditorStore.getState().canUndo).toBe(true);
    expect(useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)?.sheet.cells.PinX?.numericValue).toBeCloseTo(5.5, 4);

    store.undo();
    expect(useEditorStore.getState().canRedo).toBe(true);
    expect(useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)?.sheet.cells.PinX?.numericValue).toBeCloseTo(initialX, 4);

    store.redo();
    expect(useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)?.sheet.cells.PinX?.numericValue).toBeCloseTo(5.5, 4);

    // Transaction rollback
    store.beginTransaction('Test Rollback');
    store.updateShapeCell(shapeId, 'PinX', '7.25', { formula: '7.25 in' });
    store.updateShapeCell(shapeId, 'PinY', '3.0', { formula: '3.0 in' });
    store.rollbackTransaction();

    const afterRollback = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId);
    expect(afterRollback?.sheet.cells.PinX?.numericValue).toBeCloseTo(5.5, 4);
  });

  it('drops a master onto the active page and supports undo/redo', () => {
    const store = useEditorStore.getState();
    const beforeCount = store.doc.pages[0].shapes.length;
    const calloutsStencil = store.stencils.find((s) => s.id === 'builtin-callouts');
    const calloutMaster = calloutsStencil?.masters.find((m) => m.name === 'Right Brace Callout (})');
    expect(calloutMaster).toBeDefined();

    const dropped = store.dropMaster(calloutMaster!, 6.5, 5.5);
    expect(dropped).not.toBeNull();

    let state = useEditorStore.getState();
    expect(state.doc.pages[0].shapes).toHaveLength(beforeCount + 1);
    expect(state.doc.masters[calloutMaster!.id]).toBeDefined();
    expect(state.selectedShapeIds).toEqual([dropped!.id]);

    store.undo();
    state = useEditorStore.getState();
    expect(state.doc.pages[0].shapes).toHaveLength(beforeCount);

    store.redo();
    state = useEditorStore.getState();
    expect(state.doc.pages[0].shapes).toHaveLength(beforeCount + 1);
  });

  it('moves, resizes, rotates shapes and respects LockMoveX protection', () => {
    const store = useEditorStore.getState();
    const shapeId = store.selectedShapeIds[0];
    const orig = store.doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    const origX = orig.sheet.cells.PinX!.numericValue!;
    const origY = orig.sheet.cells.PinY!.numericValue!;

    // Glued connector 1 ends at Process Step 1 top
    store.moveSelectedShapes(1.0, -0.5);
    let moved = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    expect(moved.sheet.cells.PinX?.numericValue).toBeCloseTo(origX + 1.0, 4);
    expect(moved.sheet.cells.PinY?.numericValue).toBeCloseTo(origY - 0.5, 4);

    // Glued connector endpoint automatically tracked the moved shape
    const page = useEditorStore.getState().doc.pages[0];
    const connToProcess = page.connects.find((c) => c.toSheet === shapeId && c.fromCell === 'EndX');
    expect(connToProcess).toBeDefined();
    const connShape = page.shapes.find((s) => s.id === connToProcess!.fromSheet)!;
    expect(connShape.sheet.cells.EndX?.numericValue).toBeCloseTo(origX + 1.0, 4);

    // LockMoveX prevents horizontal movement while allowing vertical
    store.updateShapeCell(shapeId, 'LockMoveX', '1', { unit: 'BOOL' });
    store.moveSelectedShapes(2.0, 0.5);
    moved = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    expect(moved.sheet.cells.PinX?.numericValue).toBeCloseTo(origX + 1.0, 4);
    expect(moved.sheet.cells.PinY?.numericValue).toBeCloseTo(origY, 4);

    // Resize updates Width/Height and LocPinX/LocPinY via evaluation
    store.resizeShape(shapeId, { width: 3.0, height: 1.5 });
    moved = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    expect(moved.sheet.cells.Width?.numericValue).toBeCloseTo(3.0, 4);
    expect(moved.sheet.cells.Height?.numericValue).toBeCloseTo(1.5, 4);
    expect(moved.sheet.cells.LocPinX?.numericValue).toBeCloseTo(1.5, 4);
    expect(moved.sheet.cells.LocPinY?.numericValue).toBeCloseTo(0.75, 4);

    // Rotate updates Angle
    store.rotateShape(shapeId, Math.PI / 4);
    moved = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    expect(moved.sheet.cells.Angle?.numericValue).toBeCloseTo(Math.PI / 4, 4);
  });

  it('glues and unglues connector endpoints with PAR(PNT(...)) formulas', () => {
    const store = useEditorStore.getState();
    const page = store.doc.pages[0];
    const startShape = page.shapes.find((s) => s.text?.some((r) => r.text === 'Start'))!;
    const conn = page.shapes.find((s) => s.sheet.cells.ObjType?.numericValue === 2)!;

    // Glue begin to Right connection point (row 4)
    store.updateConnectorEndpoint(
      conn.id,
      'begin',
      { x: 5.0, y: 8.75 },
      {
        shapeId: startShape.id,
        toPart: 104,
        toCell: 'Connections.X4',
        point: { x: 5.0, y: 8.75 },
        kind: 'connectionPoint',
      },
    );

    let updatedPage = useEditorStore.getState().doc.pages[0];
    let updatedConn = updatedPage.shapes.find((s) => s.id === conn.id)!;
    expect(updatedConn.sheet.cells.BeginX?.formula).toBe(
      `PAR(PNT(Sheet.${startShape.id}!Connections.X4,Sheet.${startShape.id}!Connections.Y4))`,
    );
    expect(
      updatedPage.connects.some(
        (c) => c.fromSheet === conn.id && c.fromCell === 'BeginX' && c.toPart === 104,
      ),
    ).toBe(true);

    // Unglue
    store.updateConnectorEndpoint(conn.id, 'begin', { x: 2.0, y: 8.0 }, null);
    updatedPage = useEditorStore.getState().doc.pages[0];
    updatedConn = updatedPage.shapes.find((s) => s.id === conn.id)!;
    expect(updatedConn.sheet.cells.BeginX?.formula).toBe('2 in');
    expect(
      updatedPage.connects.some((c) => c.fromSheet === conn.id && c.fromCell === 'BeginX'),
    ).toBe(false);
  });

  it('groups and ungroups shapes while preserving page positions', () => {
    const store = useEditorStore.getState();
    const shapes = store.doc.pages[0].shapes.filter((s) => s.sheet.cells.ObjType?.numericValue !== 2);
    const s1 = shapes[0];
    const s2 = shapes[1];
    const s1Pos = { x: s1.sheet.cells.PinX!.numericValue!, y: s1.sheet.cells.PinY!.numericValue! };
    const s2Pos = { x: s2.sheet.cells.PinX!.numericValue!, y: s2.sheet.cells.PinY!.numericValue! };

    store.selectShapes([s1.id, s2.id]);
    store.groupSelectedShapes();

    let page = useEditorStore.getState().doc.pages[0];
    const groupId = useEditorStore.getState().selectedShapeIds[0];
    const group = page.shapes.find((s) => s.id === groupId);
    expect(group?.type).toBe('Group');
    expect(group?.shapes).toHaveLength(2);

    store.ungroupSelectedShapes();
    page = useEditorStore.getState().doc.pages[0];
    const u1 = page.shapes.find((s) => s.id === s1.id)!;
    const u2 = page.shapes.find((s) => s.id === s2.id)!;
    expect(u1.sheet.cells.PinX?.numericValue).toBeCloseTo(s1Pos.x, 3);
    expect(u1.sheet.cells.PinY?.numericValue).toBeCloseTo(s1Pos.y, 3);
    expect(u2.sheet.cells.PinX?.numericValue).toBeCloseTo(s2Pos.x, 3);
    expect(u2.sheet.cells.PinY?.numericValue).toBeCloseTo(s2Pos.y, 3);
  });

  it('applies boolean operations on overlapping shapes in a single undo step', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const baseCount = useEditorStore.getState().doc.pages[0].shapes.length;

    const rectA = createShape({ id: 100, name: 'RectA', pinX: 2, pinY: 2, width: 2, height: 2 });
    const rectB = createShape({ id: 101, name: 'RectB', pinX: 3, pinY: 2, width: 2, height: 2 });
    store.addShape(rectA);
    store.addShape(rectB);
    store.selectShapes([100, 101]);

    store.applyBooleanOp('union');
    let page = useEditorStore.getState().doc.pages[0];
    expect(page.shapes).toHaveLength(baseCount + 1);
    const unionShape = page.shapes.find((s) => s.id === useEditorStore.getState().selectedShapeIds[0])!;
    expect(unionShape.sheet.cells.Width?.numericValue).toBeCloseTo(3, 2);

    store.undo();
    page = useEditorStore.getState().doc.pages[0];
    expect(page.shapes).toHaveLength(baseCount + 2);
  });

  it('imports Shape Data from CSV and links values undoably', () => {
    const store = useEditorStore.getState();
    const csv = ['Name,Owner,Budget,Department', 'Process Step 1,Platform Team,45000,Core R&D'].join('\n');

    const summary = store.importShapeDataCsv(csv, 'Name');
    expect(summary.rowsParsed).toBe(1);
    expect(summary.matched).toBe(1);
    expect(summary.updated).toBe(3);

    const shape = useEditorStore
      .getState()
      .doc.pages[0].shapes.find((s) => s.text?.some((r) => r.text === 'Process Step 1'))!;
    const ownerRow = shape.sheet.sections.Property?.rows.find((r) => r.name === 'Owner');
    const budgetRow = shape.sheet.sections.Property?.rows.find((r) => r.name === 'Budget');
    expect(ownerRow?.cells.Value?.value).toBe('Platform Team');
    expect(budgetRow?.cells.Value?.numericValue).toBe(45000);

    // Single undo reverts CSV import
    store.undo();
    const reverted = useEditorStore
      .getState()
      .doc.pages[0].shapes.find((s) => s.id === shape.id)!;
    const revertedOwner = reverted.sheet.sections.Property?.rows.find((r) => r.name === 'Owner');
    expect(revertedOwner?.cells.Value?.value).toBe('Engineering');
  });

  it('manages layers and shape layer membership', () => {
    const store = useEditorStore.getState();
    store.addLayer('Flowchart', '#2B579A');
    store.addLayer('Annotations', '#B45309');

    let layers = useEditorStore.getState().doc.pages[0].sheet.sections.Layer?.rows ?? [];
    expect(layers).toHaveLength(2);

    store.updateLayer(1, { Visible: '0' });
    layers = useEditorStore.getState().doc.pages[0].sheet.sections.Layer?.rows ?? [];
    expect(layers[1].cells.Visible?.numericValue).toBe(0);

    const shapeId = useEditorStore.getState().selectedShapeIds[0];
    store.assignSelectedToLayers([0, 1]);
    let shape = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    expect(shape.sheet.cells.LayerMember?.value).toBe('0;1');

    store.deleteLayer(1);
    layers = useEditorStore.getState().doc.pages[0].sheet.sections.Layer?.rows ?? [];
    expect(layers).toHaveLength(1);
    shape = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === shapeId)!;
    expect(shape.sheet.cells.LayerMember?.value).toBe('0');
  });

  it('creates all document templates cleanly', () => {
    const store = useEditorStore.getState();

    store.newDocument('blank');
    expect(useEditorStore.getState().doc.pages[0].shapes).toHaveLength(2);

    store.newDocument('flowchart');
    expect(useEditorStore.getState().doc.pages[0].shapes.length).toBeGreaterThanOrEqual(5);

    store.newDocument('network');
    expect(useEditorStore.getState().doc.pages[0].shapes.length).toBeGreaterThanOrEqual(11);

    store.newDocument('floorplan');
    expect(useEditorStore.getState().doc.pages[0].shapes.length).toBeGreaterThanOrEqual(4);
  });

  it('round-trips documents through saveDocumentBytes and openFileBytes', async () => {
    const store = useEditorStore.getState();
    const origPageCount = store.doc.pages.length;
    const origShapeCount = store.doc.pages[0].shapes.length;
    const origConnectCount = store.doc.pages[0].connects.length;

    const bytes = await store.saveDocumentBytes('vsdx');
    expect(bytes.byteLength).toBeGreaterThan(0);

    store.newDocument('blank');
    expect(useEditorStore.getState().doc.pages[0].shapes).toHaveLength(2);

    await store.openFileBytes(bytes, 'RoundTrip.vsdx');
    const reopened = useEditorStore.getState();
    expect(reopened.doc.pages).toHaveLength(origPageCount);
    expect(reopened.doc.pages[0].shapes).toHaveLength(origShapeCount);
    expect(reopened.doc.pages[0].connects).toHaveLength(origConnectCount);
    expect(reopened.canUndo).toBe(false);
    expect(reopened.legacyUpgradePrompt).toBe(false);
  });

  it('supports copy, cut, paste (with target point), format painter, connector reversal, picture insert, and clearGuides', () => {
    const store = useEditorStore.getState();
    store.newDocument('flowchart');

    const initialShapes = useEditorStore.getState().doc.pages[0].shapes;
    const process = initialShapes.find((s) => s.text?.[0]?.text === 'Process Step 1')!;
    const decision = initialShapes.find((s) => s.text?.[0]?.text === 'Approved?')!;
    const connector = initialShapes.find((s) => s.sheet.cells.ObjType?.numericValue === 2)!;
    expect(process).toBeDefined();
    expect(decision).toBeDefined();
    expect(connector).toBeDefined();

    // Copy & Paste Here
    store.selectShapes([process.id]);
    store.copySelectedShapes();
    expect(useEditorStore.getState().clipboard).toHaveLength(1);
    const beforePaste = useEditorStore.getState().doc.pages[0].shapes.length;
    store.pasteShapes({ x: 2.0, y: 3.0 });
    const afterPasteShapes = useEditorStore.getState().doc.pages[0].shapes;
    expect(afterPasteShapes).toHaveLength(beforePaste + 1);
    const pastedId = useEditorStore.getState().selectedShapeIds[0];
    const pasted = afterPasteShapes.find((s) => s.id === pastedId)!;
    expect(pasted.sheet.cells.PinX?.numericValue).toBeCloseTo(2.0, 4);
    expect(pasted.sheet.cells.PinY?.numericValue).toBeCloseTo(3.0, 4);

    // Cut removes pasted shape and puts it on clipboard
    store.cutSelectedShapes();
    expect(useEditorStore.getState().doc.pages[0].shapes).toHaveLength(beforePaste);
    expect(useEditorStore.getState().clipboard).toHaveLength(1);

    // Format Painter copies visual style from Process onto Decision
    store.selectShapes([process.id]);
    store.updateShapeCell(process.id, 'FillForegnd', '#123456', { formula: '#123456', unit: 'COLOR' });
    store.updateShapeCell(process.id, 'LineColor', '#ABCDEF', { formula: '#ABCDEF', unit: 'COLOR' });
    store.startFormatPainter();
    expect(useEditorStore.getState().formatPainterStyle).not.toBeNull();
    store.applyFormatPainterToShape(decision.id);
    expect(useEditorStore.getState().formatPainterStyle).toBeNull();
    const paintedDecision = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === decision.id)!;
    expect(paintedDecision.sheet.cells.FillForegnd?.value).toBe('#123456');
    expect(paintedDecision.sheet.cells.LineColor?.value).toBe('#ABCDEF');

    // Reverse Connector Direction swaps endpoints, arrows, and connects
    const origConn = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === connector.id)!;
    const origBeginArrow = origConn.sheet.cells.BeginArrow?.numericValue ?? 0;
    const origEndArrow = origConn.sheet.cells.EndArrow?.numericValue ?? 0;
    const origBeginFormula = origConn.sheet.cells.BeginX?.formula;
    const origEndFormula = origConn.sheet.cells.EndX?.formula;
    const origConnRecord = useEditorStore.getState().doc.pages[0].connects.find(
      (c) => c.fromSheet === connector.id && c.fromCell === 'BeginX',
    );
    store.selectShapes([connector.id]);
    store.reverseSelectedConnectors();
    const revConn = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === connector.id)!;
    expect(revConn.sheet.cells.BeginArrow?.numericValue ?? 0).toBe(origEndArrow);
    expect(revConn.sheet.cells.EndArrow?.numericValue ?? 0).toBe(origBeginArrow);
    expect(revConn.sheet.cells.BeginX?.formula).toBe(origEndFormula);
    expect(revConn.sheet.cells.EndX?.formula).toBe(origBeginFormula);
    const revConnRecord = useEditorStore.getState().doc.pages[0].connects.find(
      (c) => c.fromSheet === connector.id && c.fromCell === 'EndX' && c.toSheet === origConnRecord?.toSheet,
    );
    expect(revConnRecord?.fromPart).toBe(12);

    // Insert Image Shape
    store.insertImageShape('data:image/png;base64,iVBORw0KGgo=', 2.5, 1.5, 'Logo.png');
    const insertedImgId = useEditorStore.getState().selectedShapeIds[0];
    const insertedImg = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === insertedImgId)!;
    expect(insertedImg.type).toBe('Foreign');
    expect(insertedImg.foreignData?.dataUrl).toContain('data:image/png');

    // Clear Guides
    store.addGuide('horizontal', 5.5);
    store.addGuide('vertical', 4.25);
    expect(useEditorStore.getState().guidesByPage[0]).toHaveLength(2);
    store.clearGuidesOnPage();
    expect(useEditorStore.getState().guidesByPage[0]).toHaveLength(0);
  });

  it('syncs viewport metrics without redundant updates and emits scroll requests', () => {
    const store = useEditorStore.getState();
    const initialMetrics = store.viewportMetrics;
    expect(initialMetrics).toEqual({
      viewportWidthPx: 820,
      viewportHeightPx: 600,
      pageOriginLeftPx: 40,
      pageOriginTopPx: 40,
      scrollLeftPx: 0,
      scrollTopPx: 0,
      scrollWidthPx: 900,
      scrollHeightPx: 1100,
    });

    // No-op when all supplied numeric fields match current state
    let notifyCount = 0;
    const unsubscribe = useEditorStore.subscribe(() => {
      notifyCount += 1;
    });
    store.syncViewportScroll({ scrollLeftPx: 0, viewportWidthPx: 820 });
    expect(notifyCount).toBe(0);
    expect(useEditorStore.getState().viewportMetrics).toBe(initialMetrics);

    // Partial update merges and notifies once
    store.syncViewportScroll({
      viewportWidthPx: 1000,
      viewportHeightPx: 750,
      scrollLeftPx: 120,
      scrollTopPx: 80,
    });
    expect(notifyCount).toBe(1);
    expect(useEditorStore.getState().viewportMetrics).toEqual({
      ...initialMetrics,
      viewportWidthPx: 1000,
      viewportHeightPx: 750,
      scrollLeftPx: 120,
      scrollTopPx: 80,
    });

    // Repeating same values is a no-op again
    store.syncViewportScroll({ scrollLeftPx: 120, scrollTopPx: 80 });
    expect(notifyCount).toBe(1);
    unsubscribe();

    // requestViewportScroll clamps negative coordinates and assigns a new nonce
    store.requestViewportScroll(-25, 140);
    const req1 = useEditorStore.getState().scrollRequest;
    expect(req1).not.toBeNull();
    expect(req1!.left).toBe(0);
    expect(req1!.top).toBe(140);

    store.requestViewportScroll(50, -10);
    const req2 = useEditorStore.getState().scrollRequest;
    expect(req2).not.toBeNull();
    expect(req2!.left).toBe(50);
    expect(req2!.top).toBe(0);
    expect(req2!.nonce).not.toBe(req1!.nonce);

    // fitPageToViewport without args uses viewportMetrics and requests scroll to (0, 0)
    store.fitPageToViewport();
    const afterFit = useEditorStore.getState();
    expect(afterFit.panX).toBe(0);
    expect(afterFit.panY).toBe(0);
    expect(afterFit.scrollRequest?.left).toBe(0);
    expect(afterFit.scrollRequest?.top).toBe(0);
    expect(afterFit.scrollRequest?.nonce).not.toBe(req2!.nonce);
    // Page is 8.5 x 11 in (816 x 1056 px); floor((750 - 84) / 1056 * 1000) / 1000 = 0.63
    expect(afterFit.zoom).toBeCloseTo(0.63, 3);
  });

  it('stores, merges, resets, and undoes/redoes connector route waypoints', () => {
    const store = useEditorStore.getState();
    const page = store.doc.pages[0];
    const conn = page.shapes.find((s) => s.sheet.cells.ObjType?.numericValue === 2)!;
    expect(conn).toBeDefined();

    // Calling reset when no RouteWaypoints row exists is a no-op
    store.resetConnectorRoute(conn.id);
    expect(useEditorStore.getState().canUndo).toBe(false);

    // Store waypoints with mergeKey (two drag updates collapse into one undo step)
    store.updateConnectorWaypoints(
      conn.id,
      [
        { x: 1.25, y: 2.5 },
        { x: 3.123456, y: 4.5 },
      ],
      { mergeKey: `route-drag-${conn.id}` },
    );
    store.updateConnectorWaypoints(
      conn.id,
      [
        { x: 1.5, y: 2.5 },
        { x: 3.5, y: 4.75 },
      ],
      { mergeKey: `route-drag-${conn.id}` },
    );

    const getRouteValue = (): string | undefined => {
      const target = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id);
      return target?.sheet.sections.User?.rows.find((r) => r.name === 'RouteWaypoints')?.cells
        .Value?.value;
    };

    expect(getRouteValue()).toBe('1.5,2.5;3.5,4.75');
    expect(useEditorStore.getState().canUndo).toBe(true);

    // Single undo removes the created RouteWaypoints row completely
    store.undo();
    expect(getRouteValue()).toBeUndefined();
    expect(useEditorStore.getState().canUndo).toBe(false);

    // Redo restores the merged final waypoints
    store.redo();
    expect(getRouteValue()).toBe('1.5,2.5;3.5,4.75');

    // Reset removes the RouteWaypoints row undoably
    store.resetConnectorRoute(conn.id);
    expect(getRouteValue()).toBeUndefined();

    // Undo restores the RouteWaypoints row
    store.undo();
    expect(getRouteValue()).toBe('1.5,2.5;3.5,4.75');

    // Redo removes it again
    store.redo();
    expect(getRouteValue()).toBeUndefined();
  });

  it('selects, moves (with parametric edge snap), and deletes connection points undoably', () => {
    const store = useEditorStore.getState();
    const page = store.doc.pages[0];
    const process = page.shapes.find((s) => s.text?.[0]?.text === 'Process Step 1')!;
    const width = process.sheet.cells.Width?.numericValue ?? 2;

    store.addConnectionPoint(process.id, 0.4, 0.25);
    const updatedShape = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === process.id)!;
    const rows = updatedShape.sheet.sections.Connection?.rows ?? [];
    const addedRow = rows[rows.length - 1];
    expect(addedRow).toBeDefined();

    store.selectConnectionPoint({ shapeId: process.id, rowIndex: addedRow.index!, rowName: addedRow.name });
    expect(useEditorStore.getState().selectedConnectionPoint?.rowName).toBe(addedRow.name);

    // Move near center X and top edge Y -> snaps to parametric Width*0.5 and Height*1
    const height = updatedShape.sheet.cells.Height?.numericValue ?? 1;
    store.moveConnectionPoint(process.id, addedRow.name!, width * 0.5 + 0.002, height - 0.002, {
      mergeKey: 'cp-drag',
    });
    const movedShape = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === process.id)!;
    const movedRow = movedShape.sheet.sections.Connection?.rows.find((r) => r.name === addedRow.name)!;
    expect(movedRow.cells.X?.formula).toBe('Width*0.5');
    expect(movedRow.cells.Y?.formula).toBe('Height*1');

    // Selecting another shape clears selectedConnectionPoint
    store.selectShapes([process.id]);
    expect(useEditorStore.getState().selectedConnectionPoint).toBeNull();

    // Re-select and delete connection point undoably
    store.selectConnectionPoint({ shapeId: process.id, rowIndex: addedRow.index!, rowName: addedRow.name });
    const countBefore = movedShape.sheet.sections.Connection!.rows.length;
    store.deleteSelectedConnectionPoint();
    expect(useEditorStore.getState().selectedConnectionPoint).toBeNull();
    const afterDelete = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === process.id)!;
    expect(afterDelete.sheet.sections.Connection!.rows).toHaveLength(countBefore - 1);

    // Undo restores the deleted connection point
    store.undo();
    const afterUndo = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === process.id)!;
    expect(afterUndo.sheet.sections.Connection!.rows).toHaveLength(countBefore);
  });

  it('auto-updates vertex-glued dimension endpoints when the target shape resizes', () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');

    const rect = createShape({ id: 200, name: 'Box', pinX: 3, pinY: 5, width: 2, height: 1 });
    store.addShape(rect);

    const dimStencil = useEditorStore.getState().stencils.find((s) => s.id === 'builtin-dimensioning')!;
    const horizMaster = dimStencil.masters.find((m) => m.name === 'Horizontal Dimension')!;
    const dim = store.dropMaster(horizMaster, 3, 6.2)!;
    expect(dim).not.toBeNull();

    // Glue begin to top-left corner (0, 1) and end to top-right corner (1, 1)
    store.updateConnectorEndpoint(dim.id, 'begin', { x: 2, y: 5.5 }, {
      shapeId: rect.id,
      toPart: 1,
      toCell: 'PinX',
      point: { x: 2, y: 5.5 },
      kind: 'vertex',
      localRatio: { x: 0, y: 1 },
    });
    store.updateConnectorEndpoint(dim.id, 'end', { x: 4, y: 5.5 }, {
      shapeId: rect.id,
      toPart: 1,
      toCell: 'PinX',
      point: { x: 4, y: 5.5 },
      kind: 'vertex',
      localRatio: { x: 1, y: 1 },
    });

    // Resize Box width from 2 -> 4 (pinX stays 3, so corners span x=1..5)
    store.resizeShape(rect.id, { width: 4 });
    const updatedDim = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === dim.id)!;
    expect(updatedDim.sheet.cells.BeginX?.numericValue).toBeCloseTo(1, 3);
    expect(updatedDim.sheet.cells.EndX?.numericValue).toBeCloseTo(5, 3);
    expect(updatedDim.sheet.cells.BeginY?.numericValue).toBeCloseTo(5.5, 3);
    expect(updatedDim.sheet.cells.EndY?.numericValue).toBeCloseTo(5.5, 3);
  });

  it('preserves glued connectors rigidly when grouping, moving the group, moving sub-shapes, and ungrouping', () => {
    const store = useEditorStore.getState();
    const page = store.doc.pages[0];
    const start = page.shapes.find((s) => s.text?.[0]?.text === 'Start')!;
    const process = page.shapes.find((s) => s.text?.[0]?.text === 'Process Step 1')!;
    const conn = page.shapes.find(
      (s) =>
        s.sheet.cells.ObjType?.numericValue === 2 &&
        page.connects.some((c) => c.fromSheet === s.id && c.fromCell === 'BeginX' && c.toSheet === start.id) &&
        page.connects.some((c) => c.fromSheet === s.id && c.fromCell === 'EndX' && c.toSheet === process.id),
    )!;
    expect(conn).toBeDefined();

    const origBeginPage = {
      x: conn.sheet.cells.BeginX?.numericValue ?? 0,
      y: conn.sheet.cells.BeginY?.numericValue ?? 0,
    };
    const origEndPage = {
      x: conn.sheet.cells.EndX?.numericValue ?? 0,
      y: conn.sheet.cells.EndY?.numericValue ?? 0,
    };

    // Group Start, Process Step 1, and their glued connector
    store.selectShapes([start.id, process.id, conn.id]);
    store.groupSelectedShapes();
    const groupId = useEditorStore.getState().selectedShapeIds[0];
    const group = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === groupId)!;
    expect(group.type).toBe('Group');

    // Connector inside group keeps its PAR(PNT(...)) glue formula
    const groupedConn = group.shapes.find((s) => s.id === conn.id)!;
    expect(groupedConn.sheet.cells.BeginX?.formula).toMatch(/^PAR\(/i);
    expect(groupedConn.sheet.cells.EndX?.formula).toMatch(/^PAR\(/i);

    // Move the group by (+1.5, -0.5) and verify page-space connector endpoints shift identically
    store.moveSelectedShapes(1.5, -0.5);
    const movedPage = useEditorStore.getState().doc.pages[0];
    const connChain = findShapeChain(movedPage.shapes, conn.id)!;
    const parentMat = getShapeLocalToPageMatrix(connChain.slice(0, -1));
    const movedConn = connChain[connChain.length - 1];
    const movedBeginPage = applyMatrix(parentMat, {
      x: movedConn.sheet.cells.BeginX?.numericValue ?? 0,
      y: movedConn.sheet.cells.BeginY?.numericValue ?? 0,
    });
    const movedEndPage = applyMatrix(parentMat, {
      x: movedConn.sheet.cells.EndX?.numericValue ?? 0,
      y: movedConn.sheet.cells.EndY?.numericValue ?? 0,
    });
    expect(movedBeginPage.x).toBeCloseTo(origBeginPage.x + 1.5, 3);
    expect(movedBeginPage.y).toBeCloseTo(origBeginPage.y - 0.5, 3);
    expect(movedEndPage.x).toBeCloseTo(origEndPage.x + 1.5, 3);
    expect(movedEndPage.y).toBeCloseTo(origEndPage.y - 0.5, 3);

    // Move a sub-shape inside the group directly -> connector follows!
    const groupedStartBefore = group.shapes.find((s) => s.id === start.id)!;
    const prevLocalX = groupedStartBefore.sheet.cells.PinX?.numericValue ?? 0;
    store.selectShapes([start.id]);
    store.moveSelectedShapes(0.5, 0);
    const afterSubMovePage = useEditorStore.getState().doc.pages[0];
    const startChainAfter = findShapeChain(afterSubMovePage.shapes, start.id)!;
    expect(startChainAfter[startChainAfter.length - 1].sheet.cells.PinX?.numericValue).toBeCloseTo(
      prevLocalX + 0.5,
      3,
    );

    // Ungroup restores page-space coordinates and keeps glue intact
    store.selectShapes([groupId]);
    store.ungroupSelectedShapes();
    const ungroupedPage = useEditorStore.getState().doc.pages[0];
    const ungroupedConn = ungroupedPage.shapes.find((s) => s.id === conn.id)!;
    expect(ungroupedConn.sheet.cells.BeginX?.formula).toMatch(/^PAR\(/i);
    expect(ungroupedConn.sheet.cells.BeginX?.numericValue).toBeCloseTo(origBeginPage.x + 2.0, 3);
    expect(ungroupedConn.sheet.cells.BeginY?.numericValue).toBeCloseTo(origBeginPage.y - 0.5, 3);
  });

  it('defaults showPageMargins to true and toggles it cleanly', () => {
    const store = useEditorStore.getState();
    expect(store.showPageMargins).toBe(true);
    store.toggleViewOption('showPageMargins');
    expect(useEditorStore.getState().showPageMargins).toBe(false);
    store.toggleViewOption('showPageMargins');
    expect(useEditorStore.getState().showPageMargins).toBe(true);
  });

  it('sets text background to No Fill (0) or color with transparency and supports undo/redo', () => {
    const store = useEditorStore.getState();
    const page = store.doc.pages[0];
    const conn = page.shapes.find((s) => s.sheet.cells.ObjType?.numericValue === 2)!;
    expect(conn).toBeDefined();

    store.selectShapes([conn.id]);
    store.setSelectedTextBackground(null);

    let updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TextBkgnd?.value).toBe('0');
    expect(updated.sheet.cells.TextBkgndTrans?.numericValue).toBe(0);

    store.setSelectedTextBackground('#FFF2CC', 25);
    updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TextBkgnd?.value).toBe('#FFF2CC');
    expect(updated.sheet.cells.TextBkgndTrans?.numericValue).toBeCloseTo(0.25, 4);
    expect(updated.sheet.cells.TextBkgndTrans?.formula).toBe('25%');

    // Undo restores No Fill
    store.undo();
    updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TextBkgnd?.value).toBe('0');

    // Redo re-applies #FFF2CC / 25%
    store.redo();
    updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TextBkgnd?.value).toBe('#FFF2CC');
    expect(updated.sheet.cells.TextBkgndTrans?.numericValue).toBeCloseTo(0.25, 4);
  });

  it('resets custom connector TxtPinX/TxtPinY overrides undoably', () => {
    const store = useEditorStore.getState();
    const page = store.doc.pages[0];
    const conn = page.shapes.find((s) => s.sheet.cells.ObjType?.numericValue === 2)!;
    expect(conn).toBeDefined();

    // No-op when no local overrides exist
    store.resetConnectorTextPosition(conn.id);
    expect(useEditorStore.getState().canUndo).toBe(false);

    store.beginTransaction('Move Line Label');
    store.updateShapeCell(conn.id, 'TxtPinX', '2.5', { unit: 'IN', formula: '2.5 in' });
    store.updateShapeCell(conn.id, 'TxtPinY', '1.25', { unit: 'IN', formula: '1.25 in' });
    store.commitTransaction();

    let updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TxtPinX?.numericValue).toBeCloseTo(2.5, 4);
    expect(updated.sheet.cells.TxtPinY?.numericValue).toBeCloseTo(1.25, 4);

    store.resetConnectorTextPosition(conn.id);
    updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TxtPinX).toBeUndefined();
    expect(updated.sheet.cells.TxtPinY).toBeUndefined();

    store.undo();
    updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TxtPinX?.numericValue).toBeCloseTo(2.5, 4);
    expect(updated.sheet.cells.TxtPinY?.numericValue).toBeCloseTo(1.25, 4);

    store.redo();
    updated = useEditorStore.getState().doc.pages[0].shapes.find((s) => s.id === conn.id)!;
    expect(updated.sheet.cells.TxtPinX).toBeUndefined();
    expect(updated.sheet.cells.TxtPinY).toBeUndefined();
  });

  it('duplicates selected shapes in-place and moves the copy in one undoable Ctrl+Drag transaction', () => {
    const store = useEditorStore.getState();
    const rect = store.doc.pages[0].shapes.find((s) => s.sheet.cells.ObjType?.numericValue !== 2)!;
    expect(rect).toBeDefined();
    const origPinX = rect.sheet.cells.PinX!.numericValue!;
    const origPinY = rect.sheet.cells.PinY!.numericValue!;
    const initialCount = store.doc.pages[0].shapes.length;

    store.selectShapes([rect.id]);
    store.beginTransaction('Duplicate Shapes');
    const newIds = store.duplicateSelectedShapes({ offsetX: 0, offsetY: 0 });
    expect(newIds).toHaveLength(1);
    expect(newIds[0]).not.toBe(rect.id);
    expect(useEditorStore.getState().selectedShapeIds).toEqual(newIds);

    store.moveSelectedShapes(2.0, -1.0, { mergeKey: 'ctrl-drag-test' });
    store.commitTransaction();

    const afterPage = useEditorStore.getState().doc.pages[0];
    expect(afterPage.shapes).toHaveLength(initialCount + 1);

    const origAfter = afterPage.shapes.find((s) => s.id === rect.id)!;
    const copyAfter = afterPage.shapes.find((s) => s.id === newIds[0])!;
    expect(origAfter.sheet.cells.PinX?.numericValue).toBeCloseTo(origPinX, 4);
    expect(origAfter.sheet.cells.PinY?.numericValue).toBeCloseTo(origPinY, 4);
    expect(copyAfter.sheet.cells.PinX?.numericValue).toBeCloseTo(origPinX + 2.0, 4);
    expect(copyAfter.sheet.cells.PinY?.numericValue).toBeCloseTo(origPinY - 1.0, 4);

    // Single Undo removes the duplicate and leaves the original intact
    store.undo();
    const undonePage = useEditorStore.getState().doc.pages[0];
    expect(undonePage.shapes).toHaveLength(initialCount);
    expect(undonePage.shapes.find((s) => s.id === newIds[0])).toBeUndefined();
    const origUndone = undonePage.shapes.find((s) => s.id === rect.id)!;
    expect(origUndone.sheet.cells.PinX?.numericValue).toBeCloseTo(origPinX, 4);
    expect(origUndone.sheet.cells.PinY?.numericValue).toBeCloseTo(origPinY, 4);
  });

  it('clears non-built-in saved stencils via clearRememberedStencils while preserving built-ins', async () => {
    const store = useEditorStore.getState();
    const builtinCount = store.stencils.filter((s) => s.id.startsWith('builtin-')).length;
    store.createCustomStencil('Temp Custom');
    expect(useEditorStore.getState().stencils.length).toBeGreaterThan(builtinCount);

    const cleared = await useEditorStore.getState().clearRememberedStencils();
    expect(cleared).toBeGreaterThanOrEqual(1);
    const remaining = useEditorStore.getState().stencils;
    expect(remaining).toHaveLength(builtinCount);
    expect(remaining.every((s) => s.id.startsWith('builtin-'))).toBe(true);
  });
});
