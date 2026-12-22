import { describe, expect, it } from 'vitest';
import type {
  VCell,
  VConnect,
  VDocument,
  VPage,
  VRow,
  VShape,
  VShapeSheet,
  VTextRun,
} from '../../types/visio';
import {
  CommandStack,
  createAddPageCommand,
  createAddShapeCommand,
  createDeletePageCommand,
  createDeleteShapeCommand,
  createSetCellCommand,
  createSetConnectsCommand,
  createSetLayerCommand,
  createUpdateTextCommand,
  type Command,
} from './commandStack';

function cell(name: string, value: string, extra?: Partial<VCell>): VCell {
  return { name, value, ...extra };
}

function emptySheet(cells: Record<string, VCell> = {}): VShapeSheet {
  return { cells, sections: {} };
}

function makeShape(id: number, name: string, overrides?: Partial<VShape>): VShape {
  return {
    id,
    name,
    nameU: name,
    type: 'Shape',
    sheet: emptySheet({
      PinX: cell('PinX', '1', { numericValue: 1, unit: 'IN' }),
      PinY: cell('PinY', '2', { numericValue: 2, unit: 'IN' }),
      Width: cell('Width', '2', { numericValue: 2, unit: 'IN' }),
      Height: cell('Height', '1', { numericValue: 1, unit: 'IN' }),
    }),
    shapes: [],
    ...overrides,
  };
}

function makePage(id: number, name: string, shapes: VShape[] = [], connects: VConnect[] = []): VPage {
  return {
    id,
    name,
    nameU: name,
    isBackground: false,
    sheet: emptySheet({
      PageWidth: cell('PageWidth', '8.5', { numericValue: 8.5, unit: 'IN' }),
      PageHeight: cell('PageHeight', '11', { numericValue: 11, unit: 'IN' }),
    }),
    shapes,
    connects,
  };
}

function makeDoc(): VDocument {
  const childA = makeShape(101, 'ChildA');
  const childB = makeShape(102, 'ChildB');
  const group = makeShape(10, 'Group1', { type: 'Group', shapes: [childA, childB] });
  const shape1 = makeShape(1, 'Box1', { text: [{ text: 'Hello', cp: 0 }] });
  const shape2 = makeShape(2, 'Box2');
  const connector = makeShape(3, 'Connector1');

  const connects: VConnect[] = [
    { fromSheet: 3, fromCell: 'BeginX', fromPart: 9, toSheet: 1, toCell: 'PinX', toPart: 3 },
    { fromSheet: 3, fromCell: 'EndX', fromPart: 12, toSheet: 2, toCell: 'PinX', toPart: 3 },
    { fromSheet: 99, fromCell: 'BeginX', fromPart: 9, toSheet: 102, toCell: 'PinX', toPart: 3 },
  ];

  const page1 = makePage(1, 'Page-1', [shape1, group, shape2, connector], connects);
  const page2 = makePage(2, 'Page-2', [makeShape(20, 'OtherBox')]);

  return {
    metadata: {
      title: 'Test Drawing',
      creator: 'OpenVisio Pro Tests',
      createdAt: '2026-01-01T00:00:00.000Z',
      modifiedAt: '2026-01-01T00:00:00.000Z',
      sourceFormat: 'new',
      fileName: 'test.vsdx',
    },
    documentSheet: emptySheet({
      OutputFormat: cell('OutputFormat', '0', { numericValue: 0 }),
    }),
    colors: { 0: '#000000', 1: '#FFFFFF' },
    faceNames: { 0: 'Calibri' },
    styleSheets: {},
    masters: {},
    pages: [page1, page2],
    rawOpcArchive: new Uint8Array([1, 2, 3, 4]),
  };
}

function makeCounterCommand(delta: number, label = `Add ${delta}`, mergeKey?: string): Command<number> {
  const cmd: Command<number> & { _mergeKey?: string } = {
    label,
    execute: (n) => n + delta,
    undo: (n) => n - delta,
  };
  if (mergeKey !== undefined) {
    cmd._mergeKey = mergeKey;
    cmd.canMerge = (other) => (other as typeof cmd)._mergeKey === mergeKey;
    cmd.merge = (other) => makeCounterCommand(delta + (other.execute(0)), label, mergeKey);
  }
  return cmd;
}

describe('CommandStack core behavior', () => {
  it('supports basic execute, undo, redo, labels, and history sizes', () => {
    const stack = new CommandStack<number>();
    let state = 10;

    expect(stack.canUndo).toBe(false);
    expect(stack.canRedo).toBe(false);
    expect(stack.undoLabel).toBeNull();
    expect(stack.redoLabel).toBeNull();
    expect(stack.getHistorySize()).toEqual({ undo: 0, redo: 0 });

    state = stack.execute(makeCounterCommand(5, 'Plus 5'), state);
    state = stack.execute(makeCounterCommand(3, 'Plus 3'), state);

    expect(state).toBe(18);
    expect(stack.canUndo).toBe(true);
    expect(stack.canRedo).toBe(false);
    expect(stack.undoLabel).toBe('Plus 3');
    expect(stack.redoLabel).toBeNull();
    expect(stack.getHistorySize()).toEqual({ undo: 2, redo: 0 });

    const undo1 = stack.undo(state);
    state = undo1.state;
    expect(state).toBe(15);
    expect(undo1.command?.label).toBe('Plus 3');
    expect(stack.undoLabel).toBe('Plus 5');
    expect(stack.redoLabel).toBe('Plus 3');
    expect(stack.canRedo).toBe(true);
    expect(stack.getHistorySize()).toEqual({ undo: 1, redo: 1 });

    const redo1 = stack.redo(state);
    state = redo1.state;
    expect(state).toBe(18);
    expect(redo1.command?.label).toBe('Plus 3');
    expect(stack.getHistorySize()).toEqual({ undo: 2, redo: 0 });

    stack.clear();
    expect(stack.canUndo).toBe(false);
    expect(stack.canRedo).toBe(false);
    expect(stack.getHistorySize()).toEqual({ undo: 0, redo: 0 });
  });

  it('returns null command when undoing or redoing an empty stack', () => {
    const stack = new CommandStack<number>();
    expect(stack.undo(42)).toEqual({ state: 42, command: null });
    expect(stack.redo(42)).toEqual({ state: 42, command: null });
  });

  it('clears redo stack on new execute and on non-empty outermost commit', () => {
    const stack = new CommandStack<number>();
    let state = 0;

    state = stack.execute(makeCounterCommand(1), state);
    state = stack.execute(makeCounterCommand(2), state);
    state = stack.undo(state).state;
    expect(stack.canRedo).toBe(true);

    // Executing a standalone command clears redo
    state = stack.execute(makeCounterCommand(10), state);
    expect(stack.canRedo).toBe(false);
    expect(state).toBe(11);

    // Undo to create redo history again
    state = stack.undo(state).state;
    expect(stack.canRedo).toBe(true);

    // Empty transaction commit must NOT clear redo
    stack.beginTransaction('Empty');
    stack.commit();
    expect(stack.canRedo).toBe(true);

    // Rollback must NOT clear redo
    stack.beginTransaction('Rolled Back');
    state = stack.execute(makeCounterCommand(5), state);
    state = stack.rollback(state);
    expect(state).toBe(1);
    expect(stack.canRedo).toBe(true);

    // Non-empty outermost commit clears redo
    stack.beginTransaction('Batch');
    state = stack.execute(makeCounterCommand(4), state);
    stack.commit();
    expect(state).toBe(5);
    expect(stack.canRedo).toBe(false);
  });

  it('handles transactions and nested transactions as a single compound undo entry', () => {
    const log: string[] = [];
    const tracked = (name: string): Command<number> => ({
      label: name,
      execute(n) {
        log.push(`exec:${name}`);
        return n + 1;
      },
      undo(n) {
        log.push(`undo:${name}`);
        return n - 1;
      },
    });

    const stack = new CommandStack<number>();
    let state = 0;

    expect(stack.isInTransaction()).toBe(false);
    stack.beginTransaction('Outer');
    expect(stack.isInTransaction()).toBe(true);

    state = stack.execute(tracked('A'), state);
    stack.beginTransaction('Inner');
    state = stack.execute(tracked('B'), state);
    state = stack.execute(tracked('C'), state);
    stack.commit(); // folds into Outer

    expect(stack.isInTransaction()).toBe(true);
    expect(stack.getHistorySize()).toEqual({ undo: 0, redo: 0 });

    state = stack.execute(tracked('D'), state);
    stack.commit(); // commits Outer

    expect(stack.isInTransaction()).toBe(false);
    expect(state).toBe(4);
    expect(stack.getHistorySize()).toEqual({ undo: 1, redo: 0 });
    expect(stack.undoLabel).toBe('Outer');

    log.length = 0;
    state = stack.undo(state).state;
    expect(state).toBe(0);
    expect(log).toEqual(['undo:D', 'undo:C', 'undo:B', 'undo:A']);

    log.length = 0;
    state = stack.redo(state).state;
    expect(state).toBe(4);
    expect(log).toEqual(['exec:A', 'exec:B', 'exec:C', 'exec:D']);
  });

  it('supports rollback of inner and outer transactions in reverse order', () => {
    const order: string[] = [];
    const make = (id: string, delta: number): Command<number> => ({
      label: id,
      execute: (n) => n + delta,
      undo: (n) => {
        order.push(id);
        return n - delta;
      },
    });

    const stack = new CommandStack<number>();
    let state = 10;

    stack.beginTransaction('Outer');
    state = stack.execute(make('A', 2), state);

    stack.beginTransaction('Inner');
    state = stack.execute(make('B', 5), state);
    state = stack.execute(make('C', 7), state);
    state = stack.rollback(state);

    expect(state).toBe(12);
    expect(order).toEqual(['C', 'B']);
    expect(stack.isInTransaction()).toBe(true);

    // Outer transaction still commits cleanly with only A
    stack.commit();
    expect(stack.isInTransaction()).toBe(false);
    expect(stack.getHistorySize()).toEqual({ undo: 1, redo: 0 });

    order.length = 0;
    state = stack.undo(state).state;
    expect(state).toBe(10);
    expect(order).toEqual(['A']);
  });

  it('throws when committing or rolling back with no active transaction', () => {
    const stack = new CommandStack<number>();
    expect(() => stack.commit()).toThrow();
    expect(() => stack.rollback(0)).toThrow();
  });

  it('evicts oldest commands when maxDepth is exceeded', () => {
    const stack = new CommandStack<number>({ maxDepth: 3 });
    let state = 0;
    for (let i = 1; i <= 5; i += 1) {
      state = stack.execute(makeCounterCommand(i, `Cmd ${i}`), state);
    }

    expect(state).toBe(15);
    expect(stack.getHistorySize()).toEqual({ undo: 3, redo: 0 });
    expect(stack.undoLabel).toBe('Cmd 5');

    state = stack.undo(state).state; // -5 -> 10
    state = stack.undo(state).state; // -4 -> 6
    state = stack.undo(state).state; // -3 -> 3
    expect(state).toBe(3);
    expect(stack.canUndo).toBe(false);
  });

  it('respects maxDepth = 0 without recording history', () => {
    const stack = new CommandStack<number>({ maxDepth: 0 });
    const next = stack.execute(makeCounterCommand(7), 0);
    expect(next).toBe(7);
    expect(stack.canUndo).toBe(false);
    expect(stack.getHistorySize()).toEqual({ undo: 0, redo: 0 });
  });

  it('merges consecutive mergeable commands outside transactions only', () => {
    const stack = new CommandStack<number>();
    let state = 0;

    state = stack.execute(makeCounterCommand(1, 'Drag', 'drag-1'), state);
    state = stack.execute(makeCounterCommand(2, 'Drag', 'drag-1'), state);
    state = stack.execute(makeCounterCommand(3, 'Drag', 'drag-1'), state);

    expect(state).toBe(6);
    expect(stack.getHistorySize()).toEqual({ undo: 1, redo: 0 });

    // Inside a transaction, command should not merge with prior undo entry
    stack.beginTransaction('Txn');
    state = stack.execute(makeCounterCommand(4, 'Drag', 'drag-1'), state);
    stack.commit();
    expect(state).toBe(10);
    expect(stack.getHistorySize()).toEqual({ undo: 2, redo: 0 });

    state = stack.undo(state).state;
    expect(state).toBe(6);
    state = stack.undo(state).state;
    expect(state).toBe(0);
  });

  it('preserves stacks when execute, undo, or redo throws', () => {
    const stack = new CommandStack<number>();
    let state = stack.execute(makeCounterCommand(5), 0);
    state = stack.undo(state).state;
    expect(stack.getHistorySize()).toEqual({ undo: 0, redo: 1 });

    const failingExec: Command<number> = {
      label: 'Fail Exec',
      execute: () => {
        throw new Error('boom');
      },
      undo: (n) => n,
    };

    expect(() => stack.execute(failingExec, state)).toThrow('boom');
    expect(stack.getHistorySize()).toEqual({ undo: 0, redo: 1 });

    const failingUndo: Command<number> = {
      label: 'Fail Undo',
      execute: (n) => n + 1,
      undo: () => {
        throw new Error('undo boom');
      },
    };
    state = stack.execute(failingUndo, state);
    expect(() => stack.undo(state)).toThrow('undo boom');
    expect(stack.getHistorySize()).toEqual({ undo: 1, redo: 0 });
  });
});

describe('VDocument concrete commands', () => {
  it('sets, updates, and deletes singleton cells on document, page, and nested shape sheets', () => {
    const stack = new CommandStack();
    const original = makeDoc();
    let doc = original;

    // DocumentSheet cell
    doc = stack.execute(
      createSetCellCommand({ kind: 'document' }, 'OutputFormat', cell('OutputFormat', '1')),
      doc
    );
    expect(doc.documentSheet.cells.OutputFormat.value).toBe('1');
    // Structural sharing preserves untouched pages & rawOpcArchive
    expect(doc.pages).toBe(original.pages);
    expect(doc.rawOpcArchive).toBe(original.rawOpcArchive);

    // PageSheet cell (create then delete)
    doc = stack.execute(
      createSetCellCommand({ kind: 'page', pageId: 1 }, 'DrawingScale', cell('DrawingScale', '1')),
      doc
    );
    expect(doc.pages[0].sheet.cells.DrawingScale.value).toBe('1');
    expect(doc.pages[1]).toBe(original.pages[1]);

    // Nested shape inside Group1 (id: 10 -> ChildA id: 101)
    doc = stack.execute(
      createSetCellCommand(
        { kind: 'shape', pageId: 1, shapeId: 101 },
        'PinX',
        cell('PinX', '5', { numericValue: 5, unit: 'IN' })
      ),
      doc
    );
    expect(doc.pages[0].shapes[1].shapes[0].sheet.cells.PinX.numericValue).toBe(5);

    // Delete existing cell
    doc = stack.execute(
      createSetCellCommand({ kind: 'shape', pageId: 1, shapeId: 1 }, 'Width', undefined),
      doc
    );
    expect('Width' in doc.pages[0].shapes[0].sheet.cells).toBe(false);

    // Undo all 4 commands
    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].sheet.cells.Width.value).toBe('2');

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[1].shapes[0].sheet.cells.PinX.numericValue).toBe(1);

    doc = stack.undo(doc).state;
    expect('DrawingScale' in doc.pages[0].sheet.cells).toBe(false);

    doc = stack.undo(doc).state;
    expect(doc.documentSheet.cells.OutputFormat.value).toBe('0');
  });

  it('supports section singleton and row cells (by index and by name) and removes created containers on undo', () => {
    const stack = new CommandStack();
    let doc = makeDoc();

    // Section-level singleton cell on a brand new section Geometry:0
    doc = stack.execute(
      createSetCellCommand(
        { kind: 'shape', pageId: 1, shapeId: 1, sectionKey: 'Geometry:0' },
        'NoFill',
        cell('NoFill', '1')
      ),
      doc
    );
    const geom = doc.pages[0].shapes[0].sheet.sections['Geometry:0'];
    expect(geom).toBeDefined();
    expect(geom.name).toBe('Geometry');
    expect(geom.index).toBe(0);
    expect(geom.cells.NoFill.value).toBe('1');

    // Numeric rowKey
    doc = stack.execute(
      createSetCellCommand(
        { kind: 'shape', pageId: 1, shapeId: 1, sectionKey: 'Geometry:0', rowKey: 1 },
        'X',
        cell('X', '0')
      ),
      doc
    );
    expect(doc.pages[0].shapes[0].sheet.sections['Geometry:0'].rows[0]).toEqual({
      index: 1,
      cells: { X: { name: 'X', value: '0' } },
    });

    // Named rowKey on a brand new Property section
    doc = stack.execute(
      createSetCellCommand(
        { kind: 'shape', pageId: 1, shapeId: 1, sectionKey: 'Property', rowKey: 'Cost' },
        'Value',
        cell('Value', '250')
      ),
      doc
    );
    expect(doc.pages[0].shapes[0].sheet.sections.Property.rows[0].name).toBe('Cost');
    expect(doc.pages[0].shapes[0].sheet.sections.Property.rows[0].cells.Value.value).toBe('250');

    // Delete cell inside named row
    doc = stack.execute(
      createSetCellCommand(
        { kind: 'shape', pageId: 1, shapeId: 1, sectionKey: 'Property', rowKey: 'Cost' },
        'Value',
        undefined
      ),
      doc
    );
    expect('Value' in doc.pages[0].shapes[0].sheet.sections.Property.rows[0].cells).toBe(false);

    // Undo delete -> restores Value
    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].sheet.sections.Property.rows[0].cells.Value.value).toBe('250');

    // Undo Property creation -> removes section completely
    doc = stack.undo(doc).state;
    expect('Property' in doc.pages[0].shapes[0].sheet.sections).toBe(false);

    // Undo row creation -> removes row cleanly
    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].sheet.sections['Geometry:0'].rows).toEqual([]);

    // Undo Geometry:0 creation -> removes section completely
    doc = stack.undo(doc).state;
    expect('Geometry:0' in doc.pages[0].shapes[0].sheet.sections).toBe(false);
  });

  it('merges consecutive createSetCellCommand calls with the same mergeKey', () => {
    const stack = new CommandStack();
    let doc = makeDoc();

    const target = { kind: 'shape', pageId: 1, shapeId: 1 } as const;
    const inputCell = cell('PinX', '2.5', { numericValue: 2.5 });

    doc = stack.execute(createSetCellCommand(target, 'PinX', inputCell, { mergeKey: 'drag-1-pinx' }), doc);
    // Mutating caller object must not mutate stored command state
    inputCell.value = '999';

    doc = stack.execute(
      createSetCellCommand(target, 'PinX', cell('PinX', '3.0', { numericValue: 3.0 }), {
        mergeKey: 'drag-1-pinx',
      }),
      doc
    );
    doc = stack.execute(
      createSetCellCommand(target, 'PinX', cell('PinX', '4.25', { numericValue: 4.25 }), {
        mergeKey: 'drag-1-pinx',
      }),
      doc
    );

    // Different cell with same mergeKey must NOT merge
    doc = stack.execute(
      createSetCellCommand(target, 'PinY', cell('PinY', '9.0', { numericValue: 9.0 }), {
        mergeKey: 'drag-1-pinx',
      }),
      doc
    );

    expect(stack.getHistorySize()).toEqual({ undo: 2, redo: 0 });
    expect(doc.pages[0].shapes[0].sheet.cells.PinX.numericValue).toBe(4.25);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].sheet.cells.PinY.numericValue).toBe(2);
    expect(doc.pages[0].shapes[0].sheet.cells.PinX.numericValue).toBe(4.25);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].sheet.cells.PinX.numericValue).toBe(1);

    doc = stack.redo(doc).state;
    expect(doc.pages[0].shapes[0].sheet.cells.PinX.numericValue).toBe(4.25);
  });

  it('adds top-level and nested shapes at requested z-order indices', () => {
    const stack = new CommandStack();
    let doc = makeDoc();

    const newTop = makeShape(50, 'NewTop');
    doc = stack.execute(createAddShapeCommand(1, newTop, { index: 1 }), doc);
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([1, 50, 10, 2, 3]);

    const newChild = makeShape(103, 'ChildC');
    doc = stack.execute(createAddShapeCommand(1, newChild, { parentGroupId: 10, index: 1 }), doc);
    expect(doc.pages[0].shapes[2].shapes.map((s) => s.id)).toEqual([101, 103, 102]);

    // Mutating original shape objects after execution has no effect
    newTop.name = 'MUTATED';
    newChild.name = 'MUTATED';

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[2].shapes.map((s) => s.id)).toEqual([101, 102]);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([1, 10, 2, 3]);

    doc = stack.redo(doc).state;
    expect(doc.pages[0].shapes[1].name).toBe('NewTop');
  });

  it('deletes and restores top-level shapes, z-order, and referencing connects', () => {
    const stack = new CommandStack();
    let doc = makeDoc();
    const initialConnects = structuredClone(doc.pages[0].connects);

    // Delete Box1 (id: 1, index 0), referenced by connects[0].toSheet
    doc = stack.execute(createDeleteShapeCommand(1, 1), doc);
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([10, 2, 3]);
    expect(doc.pages[0].connects.length).toBe(2);
    expect(doc.pages[0].connects.some((c) => c.toSheet === 1)).toBe(false);

    // Undo restores exact z-order index 0 AND exact connect at index 0
    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([1, 10, 2, 3]);
    expect(doc.pages[0].connects).toEqual(initialConnects);

    // Redo removes again
    doc = stack.redo(doc).state;
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([10, 2, 3]);
    expect(doc.pages[0].connects.length).toBe(2);
  });

  it('deletes and restores nested group sub-shapes and groups with descendant connects', () => {
    const stack = new CommandStack();
    let doc = makeDoc();
    const initialConnects = structuredClone(doc.pages[0].connects);

    // Delete nested ChildB (id: 102) inside Group1 (id: 10), referenced by connects[2].toSheet
    doc = stack.execute(createDeleteShapeCommand(1, 102), doc);
    expect(doc.pages[0].shapes[1].shapes.map((s) => s.id)).toEqual([101]);
    expect(doc.pages[0].connects.some((c) => c.toSheet === 102)).toBe(false);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[1].shapes.map((s) => s.id)).toEqual([101, 102]);
    expect(doc.pages[0].connects).toEqual(initialConnects);

    // Delete entire Group1 (id: 10) -> must also capture connect referencing descendant 102!
    doc = stack.execute(createDeleteShapeCommand(1, 10), doc);
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([1, 2, 3]);
    expect(doc.pages[0].connects.some((c) => c.toSheet === 102)).toBe(false);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual([1, 10, 2, 3]);
    expect(doc.pages[0].shapes[1].shapes.map((s) => s.id)).toEqual([101, 102]);
    expect(doc.pages[0].connects).toEqual(initialConnects);
  });

  it('updates and clears text runs on top-level and nested shapes', () => {
    const stack = new CommandStack();
    let doc = makeDoc();

    const updated: VTextRun[] = [{ text: 'Updated', cp: 0 }, { text: ' Text', cp: 1 }];
    doc = stack.execute(createUpdateTextCommand(1, 1, updated), doc);
    expect(doc.pages[0].shapes[0].text).toEqual(updated);

    // Set text on a nested shape that previously had no text property
    doc = stack.execute(createUpdateTextCommand(1, 101, [{ text: 'Sub' }]), doc);
    expect(doc.pages[0].shapes[1].shapes[0].text).toEqual([{ text: 'Sub' }]);

    // Clear text on Box1
    doc = stack.execute(createUpdateTextCommand(1, 1, undefined), doc);
    expect('text' in doc.pages[0].shapes[0]).toBe(false);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].text).toEqual(updated);

    doc = stack.undo(doc).state;
    expect('text' in doc.pages[0].shapes[1].shapes[0]).toBe(false);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].shapes[0].text).toEqual([{ text: 'Hello', cp: 0 }]);
  });

  it('updates page Layer section rows and removes newly created Layer section on undo', () => {
    const stack = new CommandStack();
    let doc = makeDoc();

    const rows1: VRow[] = [
      { index: 0, name: 'Flowchart', cells: { Name: cell('Name', 'Flowchart'), Visible: cell('Visible', '1') } },
    ];
    const rows2: VRow[] = [
      ...rows1,
      { index: 1, name: 'Connector', cells: { Name: cell('Name', 'Connector'), Visible: cell('Visible', '0') } },
    ];

    expect('Layer' in doc.pages[0].sheet.sections).toBe(false);
    doc = stack.execute(createSetLayerCommand(1, rows1), doc);
    expect(doc.pages[0].sheet.sections.Layer.rows).toEqual(rows1);

    doc = stack.execute(createSetLayerCommand(1, rows2), doc);
    expect(doc.pages[0].sheet.sections.Layer.rows).toEqual(rows2);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].sheet.sections.Layer.rows).toEqual(rows1);

    doc = stack.undo(doc).state;
    expect('Layer' in doc.pages[0].sheet.sections).toBe(false);
  });

  it('adds and deletes pages preserving exact index ordering', () => {
    const stack = new CommandStack();
    let doc = makeDoc();

    const page3 = makePage(3, 'Page-3');
    doc = stack.execute(createAddPageCommand(page3, { index: 1 }), doc);
    expect(doc.pages.map((p) => p.id)).toEqual([1, 3, 2]);

    doc = stack.execute(createDeletePageCommand(1), doc);
    expect(doc.pages.map((p) => p.id)).toEqual([3, 2]);

    doc = stack.undo(doc).state;
    expect(doc.pages.map((p) => p.id)).toEqual([1, 3, 2]);

    doc = stack.undo(doc).state;
    expect(doc.pages.map((p) => p.id)).toEqual([1, 2]);

    // Deleting a non-existent page is a safe no-op
    doc = stack.execute(createDeletePageCommand(999), doc);
    expect(doc.pages.map((p) => p.id)).toEqual([1, 2]);
  });

  it('replaces and restores page connects', () => {
    const stack = new CommandStack();
    let doc = makeDoc();
    const originalConnects = structuredClone(doc.pages[0].connects);

    const nextConnects: VConnect[] = [
      { fromSheet: 3, fromCell: 'BeginX', fromPart: 9, toSheet: 101, toCell: 'Connections.X1', toPart: 100 },
    ];

    doc = stack.execute(createSetConnectsCommand(1, nextConnects), doc);
    expect(doc.pages[0].connects).toEqual(nextConnects);

    doc = stack.undo(doc).state;
    expect(doc.pages[0].connects).toEqual(originalConnects);

    doc = stack.redo(doc).state;
    expect(doc.pages[0].connects).toEqual(nextConnects);
  });
});
