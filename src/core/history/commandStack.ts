/**
 * Transactional Command Pattern Undo/Redo Engine for OpenVisio Pro.
 * Pure TypeScript module (zero React / DOM dependencies).
 */

import type {
  VCell,
  VConnect,
  VDocument,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
  VTextRun,
} from '../../types/visio';

export interface Command<T> {
  readonly label: string;
  execute(state: T): T;
  undo(state: T): T;
  canMerge?(other: Command<T>): boolean;
  merge?(other: Command<T>): Command<T>;
  timestamp?: number;
}

export interface CommandStackOptions {
  /** Maximum number of undoable commands retained. Defaults to 100. */
  maxDepth?: number;
}

export interface UndoRedoResult<T> {
  state: T;
  command: Command<T> | null;
}

interface TransactionFrame<T> {
  readonly label: string;
  commands: Command<T>[];
}

function createCompoundCommand<T>(label: string, commands: Command<T>[]): Command<T> {
  const snapshot = commands.slice();
  return {
    label,
    timestamp: Date.now(),
    execute(state: T): T {
      let current = state;
      for (let i = 0; i < snapshot.length; i += 1) {
        current = snapshot[i].execute(current);
      }
      return current;
    },
    undo(state: T): T {
      let current = state;
      for (let i = snapshot.length - 1; i >= 0; i -= 1) {
        current = snapshot[i].undo(current);
      }
      return current;
    },
  };
}

export class CommandStack<T = VDocument> {
  private readonly maxDepth: number;
  private undoStack: Command<T>[] = [];
  private redoStack: Command<T>[] = [];
  private transactionStack: TransactionFrame<T>[] = [];

  constructor(options?: CommandStackOptions) {
    const rawMaxDepth = options?.maxDepth ?? 100;
    this.maxDepth = Number.isFinite(rawMaxDepth) ? Math.max(0, Math.floor(rawMaxDepth)) : 100;
  }

  /** Execute a command and record it on the undo stack or active transaction buffer. */
  execute(command: Command<T>, state: T): T {
    const nextState = command.execute(state);

    if (this.transactionStack.length > 0) {
      this.transactionStack[this.transactionStack.length - 1].commands.push(command);
      return nextState;
    }

    // Clear redo history on a new standalone execution.
    this.redoStack.length = 0;

    if (this.maxDepth === 0) {
      return nextState;
    }

    const prev = this.undoStack.length > 0 ? this.undoStack[this.undoStack.length - 1] : undefined;
    if (prev && prev.canMerge?.(command) && typeof prev.merge === 'function') {
      this.undoStack[this.undoStack.length - 1] = prev.merge(command);
    } else {
      this.undoStack.push(command);
      this.enforceMaxDepth();
    }

    return nextState;
  }

  /** Open a new transaction scope. Supports arbitrary nesting. */
  beginTransaction(label: string): void {
    this.transactionStack.push({ label, commands: [] });
  }

  /**
   * Commit the active transaction.
   * - Throws if no transaction is active.
   * - Empty transactions are discarded cleanly without altering undo/redo stacks.
   * - Nested transactions fold their commands into the parent transaction buffer.
   * - Outermost non-empty transactions commit as a single compound command.
   */
  commit(): void {
    if (this.transactionStack.length === 0) {
      throw new Error('Cannot commit: no active transaction.');
    }

    const frame = this.transactionStack.pop()!;
    if (frame.commands.length === 0) {
      return;
    }

    if (this.transactionStack.length > 0) {
      const parent = this.transactionStack[this.transactionStack.length - 1];
      parent.commands.push(...frame.commands);
      return;
    }

    this.redoStack.length = 0;

    if (this.maxDepth === 0) {
      return;
    }

    const compound = createCompoundCommand(frame.label, frame.commands);
    this.undoStack.push(compound);
    this.enforceMaxDepth();
  }

  /**
   * Roll back all commands executed within the active transaction in reverse order
   * and close that transaction level. Throws if no transaction is active.
   */
  rollback(state: T): T {
    if (this.transactionStack.length === 0) {
      throw new Error('Cannot rollback: no active transaction.');
    }

    const frame = this.transactionStack.pop()!;
    let current = state;
    for (let i = frame.commands.length - 1; i >= 0; i -= 1) {
      current = frame.commands[i].undo(current);
    }
    return current;
  }

  /** Whether one or more transaction scopes are currently active. */
  isInTransaction(): boolean {
    return this.transactionStack.length > 0;
  }

  /** Undo the most recent command on the undo stack. */
  undo(state: T): UndoRedoResult<T> {
    if (this.undoStack.length === 0) {
      return { state, command: null };
    }

    const command = this.undoStack[this.undoStack.length - 1];
    const nextState = command.undo(state);
    this.undoStack.pop();
    this.redoStack.push(command);
    return { state: nextState, command };
  }

  /** Re-execute the most recently undone command on the redo stack. */
  redo(state: T): UndoRedoResult<T> {
    if (this.redoStack.length === 0) {
      return { state, command: null };
    }

    const command = this.redoStack[this.redoStack.length - 1];
    const nextState = command.execute(state);
    this.redoStack.pop();
    this.undoStack.push(command);
    return { state: nextState, command };
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  get undoLabel(): string | null {
    return this.undoStack.length > 0 ? this.undoStack[this.undoStack.length - 1].label : null;
  }

  get redoLabel(): string | null {
    return this.redoStack.length > 0 ? this.redoStack[this.redoStack.length - 1].label : null;
  }

  clear(): void {
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.transactionStack.length = 0;
  }

  getHistorySize(): { undo: number; redo: number } {
    return { undo: this.undoStack.length, redo: this.redoStack.length };
  }

  private enforceMaxDepth(): void {
    while (this.undoStack.length > this.maxDepth) {
      this.undoStack.shift();
    }
  }
}

// ---------------------------------------------------------------------------
// Immutable Cloning & Structural-Update Helpers for VDocument
// ---------------------------------------------------------------------------

function cloneValue<V>(value: V): V {
  return structuredClone(value);
}

function clampIndex(index: number | undefined, length: number): number {
  if (index === undefined) {
    return length;
  }
  return Math.max(0, Math.min(length, Math.floor(index)));
}

function parseSectionKey(sectionKey: string): { name: string; index?: number } {
  const colonIdx = sectionKey.indexOf(':');
  if (colonIdx > 0) {
    const rawName = sectionKey.slice(0, colonIdx);
    const rawIndex = sectionKey.slice(colonIdx + 1);
    if (/^\d+$/.test(rawIndex)) {
      return { name: rawName, index: Number(rawIndex) };
    }
  }
  return { name: sectionKey };
}

function updatePage(
  doc: VDocument,
  pageId: number,
  updater: (page: VPage) => VPage
): { doc: VDocument; found: boolean } {
  const pageIdx = doc.pages.findIndex((p) => p.id === pageId);
  if (pageIdx === -1) {
    return { doc, found: false };
  }

  const currentPage = doc.pages[pageIdx];
  const nextPage = updater(currentPage);
  if (nextPage === currentPage) {
    return { doc, found: true };
  }

  const nextPages = doc.pages.slice();
  nextPages[pageIdx] = nextPage;
  return {
    doc: { ...doc, pages: nextPages },
    found: true,
  };
}

function updateShapeInList(
  shapes: VShape[],
  shapeId: number,
  updater: (shape: VShape) => VShape
): { shapes: VShape[]; found: boolean } {
  for (let i = 0; i < shapes.length; i += 1) {
    const shape = shapes[i];
    if (shape.id === shapeId) {
      const nextShape = updater(shape);
      if (nextShape === shape) {
        return { shapes, found: true };
      }
      const nextShapes = shapes.slice();
      nextShapes[i] = nextShape;
      return { shapes: nextShapes, found: true };
    }

    if (shape.shapes.length > 0) {
      const childResult = updateShapeInList(shape.shapes, shapeId, updater);
      if (childResult.found) {
        if (childResult.shapes === shape.shapes) {
          return { shapes, found: true };
        }
        const nextShapes = shapes.slice();
        nextShapes[i] = { ...shape, shapes: childResult.shapes };
        return { shapes: nextShapes, found: true };
      }
    }
  }

  return { shapes, found: false };
}

function insertShapeInParent(
  shapes: VShape[],
  parentGroupId: number | undefined,
  shapeToInsert: VShape,
  index: number | undefined
): { shapes: VShape[]; inserted: boolean; actualIndex: number } {
  if (parentGroupId === undefined) {
    const targetIdx = clampIndex(index, shapes.length);
    const nextShapes = shapes.slice();
    nextShapes.splice(targetIdx, 0, shapeToInsert);
    return { shapes: nextShapes, inserted: true, actualIndex: targetIdx };
  }

  const updated = updateShapeInList(shapes, parentGroupId, (group) => {
    const targetIdx = clampIndex(index, group.shapes.length);
    const nextChildren = group.shapes.slice();
    nextChildren.splice(targetIdx, 0, shapeToInsert);
    return { ...group, shapes: nextChildren };
  });

  if (!updated.found) {
    return { shapes, inserted: false, actualIndex: -1 };
  }

  const parent = findShapeInList(updated.shapes, parentGroupId);
  const actualIndex = parent ? parent.shape.shapes.findIndex((s) => s.id === shapeToInsert.id) : -1;
  return { shapes: updated.shapes, inserted: true, actualIndex };
}

function removeShapeFromParent(
  shapes: VShape[],
  parentGroupId: number | undefined,
  shapeId: number
): { shapes: VShape[]; removed: VShape | null; removedIndex: number } {
  if (parentGroupId === undefined) {
    const idx = shapes.findIndex((s) => s.id === shapeId);
    if (idx === -1) {
      return { shapes, removed: null, removedIndex: -1 };
    }
    const nextShapes = shapes.slice();
    const [removed] = nextShapes.splice(idx, 1);
    return { shapes: nextShapes, removed, removedIndex: idx };
  }

  let removed: VShape | null = null;
  let removedIndex = -1;
  const updated = updateShapeInList(shapes, parentGroupId, (group) => {
    const idx = group.shapes.findIndex((s) => s.id === shapeId);
    if (idx === -1) {
      return group;
    }
    removedIndex = idx;
    const nextChildren = group.shapes.slice();
    const [item] = nextChildren.splice(idx, 1);
    removed = item;
    return { ...group, shapes: nextChildren };
  });

  return { shapes: updated.shapes, removed, removedIndex };
}

interface FoundShapeLocation {
  shape: VShape;
  parentGroupId: number | undefined;
  index: number;
}

function findShapeInList(
  shapes: VShape[],
  shapeId: number,
  parentGroupId?: number
): FoundShapeLocation | null {
  for (let i = 0; i < shapes.length; i += 1) {
    const shape = shapes[i];
    if (shape.id === shapeId) {
      return { shape, parentGroupId, index: i };
    }
    if (shape.shapes.length > 0) {
      const found = findShapeInList(shape.shapes, shapeId, shape.id);
      if (found) {
        return found;
      }
    }
  }
  return null;
}

function collectShapeIds(shape: VShape, out: Set<number>): void {
  out.add(shape.id);
  for (let i = 0; i < shape.shapes.length; i += 1) {
    collectShapeIds(shape.shapes[i], out);
  }
}

function findRowIndex(rows: VRow[], rowKey: string | number): number {
  if (typeof rowKey === 'number') {
    return rows.findIndex((r) => r.index === rowKey);
  }
  return rows.findIndex((r) => r.name === rowKey);
}

// ---------------------------------------------------------------------------
// Concrete VDocument Command Factories
// ---------------------------------------------------------------------------

export type SetCellTarget = (
  | { kind: 'document' }
  | { kind: 'page'; pageId: number }
  | { kind: 'shape'; pageId: number; shapeId: number }
) & {
  sectionKey?: string;
  rowKey?: string | number;
};

export interface SetCellOptions {
  label?: string;
  mergeKey?: string;
}

interface SetCellSnapshot {
  captured: boolean;
  foundTarget: boolean;
  prevCell: VCell | undefined;
  createdSection: boolean;
  createdRow: boolean;
}

interface SetCellMeta {
  readonly target: SetCellTarget;
  readonly cellName: string;
  readonly mergeKey: string | undefined;
  readonly snapshot: SetCellSnapshot;
  readonly nextCell: VCell | undefined;
}

const setCellMetaMap = new WeakMap<Command<VDocument>, SetCellMeta>();

function targetsEqual(a: SetCellTarget, b: SetCellTarget): boolean {
  if (a.kind !== b.kind || a.sectionKey !== b.sectionKey || a.rowKey !== b.rowKey) {
    return false;
  }
  if (a.kind === 'page' && b.kind === 'page') {
    return a.pageId === b.pageId;
  }
  if (a.kind === 'shape' && b.kind === 'shape') {
    return a.pageId === b.pageId && a.shapeId === b.shapeId;
  }
  return true;
}

function getSheetFromTarget(doc: VDocument, target: SetCellTarget): VShapeSheet | undefined {
  if (target.kind === 'document') {
    return doc.documentSheet;
  }
  const page = doc.pages.find((p) => p.id === target.pageId);
  if (!page) {
    return undefined;
  }
  if (target.kind === 'page') {
    return page.sheet;
  }
  return findShapeInList(page.shapes, target.shapeId)?.shape.sheet;
}

function updateSheetAtTarget(
  doc: VDocument,
  target: SetCellTarget,
  updater: (sheet: VShapeSheet) => VShapeSheet
): { doc: VDocument; found: boolean } {
  if (target.kind === 'document') {
    const nextSheet = updater(doc.documentSheet);
    if (nextSheet === doc.documentSheet) {
      return { doc, found: true };
    }
    return { doc: { ...doc, documentSheet: nextSheet }, found: true };
  }

  if (target.kind === 'page') {
    return updatePage(doc, target.pageId, (page) => {
      const nextSheet = updater(page.sheet);
      return nextSheet === page.sheet ? page : { ...page, sheet: nextSheet };
    });
  }

  let shapeFound = false;
  const pageResult = updatePage(doc, target.pageId, (page) => {
    const shapeResult = updateShapeInList(page.shapes, target.shapeId, (shape) => {
      const nextSheet = updater(shape.sheet);
      return nextSheet === shape.sheet ? shape : { ...shape, sheet: nextSheet };
    });
    shapeFound = shapeResult.found;
    if (shapeResult.shapes === page.shapes) {
      return page;
    }
    return { ...page, shapes: shapeResult.shapes };
  });

  return { doc: pageResult.doc, found: pageResult.found && shapeFound };
}

function applyCellToSheet(
  sheet: VShapeSheet,
  sectionKey: string | undefined,
  rowKey: string | number | undefined,
  cellName: string,
  cell: VCell | undefined,
  options?: { removeCreatedSection?: boolean; removeCreatedRow?: boolean }
): VShapeSheet {
  if (sectionKey === undefined) {
    if (cell === undefined) {
      if (!(cellName in sheet.cells)) {
        return sheet;
      }
      const nextCells = { ...sheet.cells };
      delete nextCells[cellName];
      return { ...sheet, cells: nextCells };
    }
    return {
      ...sheet,
      cells: {
        ...sheet.cells,
        [cellName]: cloneValue(cell),
      },
    };
  }

  const existingSection = sheet.sections[sectionKey];

  if (rowKey === undefined) {
    if (cell === undefined) {
      if (!existingSection) {
        return sheet;
      }
      if (options?.removeCreatedSection) {
        const nextSections = { ...sheet.sections };
        delete nextSections[sectionKey];
        return { ...sheet, sections: nextSections };
      }
      if (!(cellName in existingSection.cells)) {
        return sheet;
      }
      const nextSectionCells = { ...existingSection.cells };
      delete nextSectionCells[cellName];
      return {
        ...sheet,
        sections: {
          ...sheet.sections,
          [sectionKey]: { ...existingSection, cells: nextSectionCells },
        },
      };
    }

    const baseSection: VSection = existingSection ?? {
      ...parseSectionKey(sectionKey),
      cells: {},
      rows: [],
    };
    return {
      ...sheet,
      sections: {
        ...sheet.sections,
        [sectionKey]: {
          ...baseSection,
          cells: {
            ...baseSection.cells,
            [cellName]: cloneValue(cell),
          },
        },
      },
    };
  }

  // Section row cell
  if (cell === undefined) {
    if (!existingSection) {
      return sheet;
    }
    if (options?.removeCreatedSection) {
      const nextSections = { ...sheet.sections };
      delete nextSections[sectionKey];
      return { ...sheet, sections: nextSections };
    }
    const rowIdx = findRowIndex(existingSection.rows, rowKey);
    if (rowIdx === -1) {
      return sheet;
    }
    if (options?.removeCreatedRow) {
      const nextRows = existingSection.rows.slice();
      nextRows.splice(rowIdx, 1);
      return {
        ...sheet,
        sections: {
          ...sheet.sections,
          [sectionKey]: { ...existingSection, rows: nextRows },
        },
      };
    }
    const row = existingSection.rows[rowIdx];
    if (!(cellName in row.cells)) {
      return sheet;
    }
    const nextRowCells = { ...row.cells };
    delete nextRowCells[cellName];
    const nextRows = existingSection.rows.slice();
    nextRows[rowIdx] = { ...row, cells: nextRowCells };
    return {
      ...sheet,
      sections: {
        ...sheet.sections,
        [sectionKey]: { ...existingSection, rows: nextRows },
      },
    };
  }

  const baseSection: VSection = existingSection ?? {
    ...parseSectionKey(sectionKey),
    cells: {},
    rows: [],
  };
  const rowIdx = findRowIndex(baseSection.rows, rowKey);
  const nextRows = baseSection.rows.slice();
  if (rowIdx === -1) {
    const newRow: VRow = {
      ...(typeof rowKey === 'number' ? { index: rowKey } : { name: rowKey }),
      cells: { [cellName]: cloneValue(cell) },
    };
    nextRows.push(newRow);
  } else {
    const existingRow = baseSection.rows[rowIdx];
    nextRows[rowIdx] = {
      ...existingRow,
      cells: {
        ...existingRow.cells,
        [cellName]: cloneValue(cell),
      },
    };
  }

  return {
    ...sheet,
    sections: {
      ...sheet.sections,
      [sectionKey]: {
        ...baseSection,
        rows: nextRows,
      },
    },
  };
}

function defaultSetCellLabel(target: SetCellTarget, cellName: string, nextCell: VCell | undefined): string {
  const verb = nextCell === undefined ? 'Delete' : 'Set';
  const scope = target.sectionKey
    ? target.rowKey !== undefined
      ? `${target.sectionKey}.${String(target.rowKey)}.${cellName}`
      : `${target.sectionKey}.${cellName}`
    : cellName;
  return `${verb} ${scope}`;
}

function buildSetCellCommand(
  target: SetCellTarget,
  cellName: string,
  nextCell: VCell | undefined,
  label: string,
  mergeKey: string | undefined,
  initialSnapshot?: SetCellSnapshot,
  timestamp?: number
): Command<VDocument> {
  const clonedTarget = cloneValue(target);
  const clonedNext = nextCell !== undefined ? cloneValue(nextCell) : undefined;
  const snapshot: SetCellSnapshot = initialSnapshot
    ? cloneValue(initialSnapshot)
    : {
        captured: false,
        foundTarget: false,
        prevCell: undefined,
        createdSection: false,
        createdRow: false,
      };

  const command: Command<VDocument> = {
    label,
    timestamp: timestamp ?? Date.now(),

    execute(doc: VDocument): VDocument {
      if (!snapshot.captured) {
        snapshot.captured = true;
        const sheet = getSheetFromTarget(doc, clonedTarget);
        if (!sheet) {
          snapshot.foundTarget = false;
          return doc;
        }
        snapshot.foundTarget = true;

        if (clonedTarget.sectionKey === undefined) {
          const prev = sheet.cells[cellName];
          snapshot.prevCell = prev !== undefined ? cloneValue(prev) : undefined;
        } else {
          const section = sheet.sections[clonedTarget.sectionKey];
          if (!section) {
            snapshot.createdSection = clonedNext !== undefined;
            snapshot.prevCell = undefined;
          } else if (clonedTarget.rowKey === undefined) {
            const prev = section.cells[cellName];
            snapshot.prevCell = prev !== undefined ? cloneValue(prev) : undefined;
          } else {
            const rowIdx = findRowIndex(section.rows, clonedTarget.rowKey);
            if (rowIdx === -1) {
              snapshot.createdRow = clonedNext !== undefined;
              snapshot.prevCell = undefined;
            } else {
              const prev = section.rows[rowIdx].cells[cellName];
              snapshot.prevCell = prev !== undefined ? cloneValue(prev) : undefined;
            }
          }
        }
      }

      if (!snapshot.foundTarget) {
        return doc;
      }

      return updateSheetAtTarget(doc, clonedTarget, (sheet) =>
        applyCellToSheet(sheet, clonedTarget.sectionKey, clonedTarget.rowKey, cellName, clonedNext)
      ).doc;
    },

    undo(doc: VDocument): VDocument {
      if (!snapshot.foundTarget) {
        return doc;
      }

      return updateSheetAtTarget(doc, clonedTarget, (sheet) =>
        applyCellToSheet(
          sheet,
          clonedTarget.sectionKey,
          clonedTarget.rowKey,
          cellName,
          snapshot.prevCell,
          {
            removeCreatedSection: snapshot.createdSection,
            removeCreatedRow: snapshot.createdRow,
          }
        )
      ).doc;
    },

    canMerge(other: Command<VDocument>): boolean {
      if (!mergeKey) {
        return false;
      }
      const otherMeta = setCellMetaMap.get(other);
      if (!otherMeta || otherMeta.mergeKey !== mergeKey) {
        return false;
      }
      return otherMeta.cellName === cellName && targetsEqual(otherMeta.target, clonedTarget);
    },

    merge(other: Command<VDocument>): Command<VDocument> {
      const otherMeta = setCellMetaMap.get(other);
      if (!otherMeta) {
        return command;
      }
      return buildSetCellCommand(
        clonedTarget,
        cellName,
        otherMeta.nextCell,
        label,
        mergeKey,
        snapshot,
        other.timestamp
      );
    },
  };

  setCellMetaMap.set(command, {
    target: clonedTarget,
    cellName,
    mergeKey,
    snapshot,
    nextCell: clonedNext,
  });

  return command;
}

/**
 * Create a command that sets, updates, or deletes (`nextCell === undefined`) a cell
 * on a DocumentSheet, PageSheet, or ShapeSheet (including nested shapes and section/row cells).
 */
export function createSetCellCommand(
  target: SetCellTarget,
  cellName: string,
  nextCell: VCell | undefined,
  options?: SetCellOptions
): Command<VDocument> {
  const label = options?.label ?? defaultSetCellLabel(target, cellName, nextCell);
  return buildSetCellCommand(target, cellName, nextCell, label, options?.mergeKey);
}

/**
 * Create a command that adds a shape to a page or nested parent group.
 */
export function createAddShapeCommand(
  pageId: number,
  shape: VShape,
  options?: { parentGroupId?: number; index?: number; label?: string }
): Command<VDocument> {
  const shapeSnapshot = cloneValue(shape);
  const parentGroupId = options?.parentGroupId;
  const requestedIndex = options?.index;
  const label = options?.label ?? `Add ${shapeSnapshot.name || 'Shape'}`;
  let inserted = false;

  return {
    label,
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      let didInsert = false;
      const result = updatePage(doc, pageId, (page) => {
        const res = insertShapeInParent(page.shapes, parentGroupId, cloneValue(shapeSnapshot), requestedIndex);
        didInsert = res.inserted;
        return res.inserted ? { ...page, shapes: res.shapes } : page;
      });
      inserted = result.found && didInsert;
      return result.doc;
    },

    undo(doc: VDocument): VDocument {
      if (!inserted) {
        return doc;
      }
      return updatePage(doc, pageId, (page) => {
        const res = removeShapeFromParent(page.shapes, parentGroupId, shapeSnapshot.id);
        return res.removed ? { ...page, shapes: res.shapes } : page;
      }).doc;
    },
  };
}

/**
 * Create a command that deletes a shape (including shapes nested inside groups),
 * restoring exact parent group, z-order index, and any referencing `page.connects` on undo.
 */
export function createDeleteShapeCommand(
  pageId: number,
  shapeId: number,
  options?: { label?: string }
): Command<VDocument> {
  let captured = false;
  let foundShape = false;
  let deletedShape: VShape | null = null;
  let parentGroupId: number | undefined;
  let deletedIndex = -1;
  let removedConnects: Array<{ index: number; connect: VConnect }> = [];
  let removedShapeIds = new Set<number>();

  return {
    label: options?.label ?? `Delete Shape ${shapeId}`,
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      const page = doc.pages.find((p) => p.id === pageId);
      if (!page) {
        if (!captured) {
          captured = true;
          foundShape = false;
        }
        return doc;
      }

      if (!captured) {
        captured = true;
        const loc = findShapeInList(page.shapes, shapeId);
        if (!loc) {
          foundShape = false;
          return doc;
        }
        foundShape = true;
        deletedShape = cloneValue(loc.shape);
        parentGroupId = loc.parentGroupId;
        deletedIndex = loc.index;
        removedShapeIds = new Set<number>();
        collectShapeIds(loc.shape, removedShapeIds);

        removedConnects = [];
        for (let i = 0; i < page.connects.length; i += 1) {
          const conn = page.connects[i];
          if (removedShapeIds.has(conn.fromSheet) || removedShapeIds.has(conn.toSheet)) {
            removedConnects.push({ index: i, connect: cloneValue(conn) });
          }
        }
      }

      if (!foundShape || !deletedShape) {
        return doc;
      }

      return updatePage(doc, pageId, (currentPage) => {
        const shapeRes = removeShapeFromParent(currentPage.shapes, parentGroupId, shapeId);
        if (!shapeRes.removed) {
          return currentPage;
        }
        const nextConnects =
          removedConnects.length > 0
            ? currentPage.connects.filter(
                (conn) => !removedShapeIds.has(conn.fromSheet) && !removedShapeIds.has(conn.toSheet)
              )
            : currentPage.connects;

        return {
          ...currentPage,
          shapes: shapeRes.shapes,
          connects: nextConnects,
        };
      }).doc;
    },

    undo(doc: VDocument): VDocument {
      if (!foundShape || !deletedShape) {
        return doc;
      }

      const shapeToRestore = deletedShape;
      return updatePage(doc, pageId, (currentPage) => {
        const shapeRes = insertShapeInParent(
          currentPage.shapes,
          parentGroupId,
          cloneValue(shapeToRestore),
          deletedIndex
        );
        if (!shapeRes.inserted) {
          return currentPage;
        }

        let nextConnects = currentPage.connects;
        if (removedConnects.length > 0) {
          nextConnects = currentPage.connects.slice();
          for (let i = 0; i < removedConnects.length; i += 1) {
            const entry = removedConnects[i];
            const insertAt = clampIndex(entry.index, nextConnects.length);
            nextConnects.splice(insertAt, 0, cloneValue(entry.connect));
          }
        }

        return {
          ...currentPage,
          shapes: shapeRes.shapes,
          connects: nextConnects,
        };
      }).doc;
    },
  };
}

/**
 * Create a command that updates or clears a shape's text runs (supports nested shapes).
 */
export function createUpdateTextCommand(
  pageId: number,
  shapeId: number,
  nextText: VTextRun[] | undefined,
  options?: { label?: string }
): Command<VDocument> {
  const nextSnapshot = nextText !== undefined ? cloneValue(nextText) : undefined;
  let captured = false;
  let foundShape = false;
  let prevText: VTextRun[] | undefined;

  return {
    label: options?.label ?? 'Edit Text',
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      if (!captured) {
        captured = true;
        const page = doc.pages.find((p) => p.id === pageId);
        const loc = page ? findShapeInList(page.shapes, shapeId) : null;
        if (!loc) {
          foundShape = false;
          return doc;
        }
        foundShape = true;
        prevText = loc.shape.text !== undefined ? cloneValue(loc.shape.text) : undefined;
      }

      if (!foundShape) {
        return doc;
      }

      return updatePage(doc, pageId, (page) => {
        const res = updateShapeInList(page.shapes, shapeId, (shape) => {
          if (nextSnapshot === undefined) {
            if (shape.text === undefined && !('text' in shape)) {
              return shape;
            }
            const nextShape = { ...shape };
            delete nextShape.text;
            return nextShape;
          }
          return { ...shape, text: cloneValue(nextSnapshot) };
        });
        return res.shapes === page.shapes ? page : { ...page, shapes: res.shapes };
      }).doc;
    },

    undo(doc: VDocument): VDocument {
      if (!foundShape) {
        return doc;
      }

      return updatePage(doc, pageId, (page) => {
        const res = updateShapeInList(page.shapes, shapeId, (shape) => {
          if (prevText === undefined) {
            if (shape.text === undefined && !('text' in shape)) {
              return shape;
            }
            const nextShape = { ...shape };
            delete nextShape.text;
            return nextShape;
          }
          return { ...shape, text: cloneValue(prevText) };
        });
        return res.shapes === page.shapes ? page : { ...page, shapes: res.shapes };
      }).doc;
    },
  };
}

/**
 * Create a command that replaces a page's `Layer` section rows.
 */
export function createSetLayerCommand(
  pageId: number,
  layerRows: VRow[],
  options?: { label?: string }
): Command<VDocument> {
  const nextRowsSnapshot = cloneValue(layerRows);
  let captured = false;
  let foundPage = false;
  let hadLayerSection = false;
  let prevRows: VRow[] = [];

  return {
    label: options?.label ?? 'Update Layers',
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      if (!captured) {
        captured = true;
        const page = doc.pages.find((p) => p.id === pageId);
        if (!page) {
          foundPage = false;
          return doc;
        }
        foundPage = true;
        const existingSection = page.sheet.sections['Layer'];
        hadLayerSection = existingSection !== undefined;
        prevRows = existingSection ? cloneValue(existingSection.rows) : [];
      }

      if (!foundPage) {
        return doc;
      }

      return updatePage(doc, pageId, (page) => {
        const existingSection = page.sheet.sections['Layer'];
        const nextSection: VSection = existingSection
          ? { ...existingSection, rows: cloneValue(nextRowsSnapshot) }
          : { name: 'Layer', cells: {}, rows: cloneValue(nextRowsSnapshot) };
        return {
          ...page,
          sheet: {
            ...page.sheet,
            sections: {
              ...page.sheet.sections,
              Layer: nextSection,
            },
          },
        };
      }).doc;
    },

    undo(doc: VDocument): VDocument {
      if (!foundPage) {
        return doc;
      }

      return updatePage(doc, pageId, (page) => {
        if (!hadLayerSection) {
          if (!('Layer' in page.sheet.sections)) {
            return page;
          }
          const nextSections = { ...page.sheet.sections };
          delete nextSections['Layer'];
          return {
            ...page,
            sheet: {
              ...page.sheet,
              sections: nextSections,
            },
          };
        }

        const existingSection = page.sheet.sections['Layer'];
        const nextSection: VSection = existingSection
          ? { ...existingSection, rows: cloneValue(prevRows) }
          : { name: 'Layer', cells: {}, rows: cloneValue(prevRows) };
        return {
          ...page,
          sheet: {
            ...page.sheet,
            sections: {
              ...page.sheet.sections,
              Layer: nextSection,
            },
          },
        };
      }).doc;
    },
  };
}

/**
 * Create a command that adds a page to the document at an optional index.
 */
export function createAddPageCommand(
  page: VPage,
  options?: { index?: number; label?: string }
): Command<VDocument> {
  const pageSnapshot = cloneValue(page);
  const requestedIndex = options?.index;

  return {
    label: options?.label ?? `Add Page ${pageSnapshot.name || pageSnapshot.id}`,
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      const insertAt = clampIndex(requestedIndex, doc.pages.length);
      const nextPages = doc.pages.slice();
      nextPages.splice(insertAt, 0, cloneValue(pageSnapshot));
      return { ...doc, pages: nextPages };
    },

    undo(doc: VDocument): VDocument {
      const idx = doc.pages.findIndex((p) => p.id === pageSnapshot.id);
      if (idx === -1) {
        return doc;
      }
      const nextPages = doc.pages.slice();
      nextPages.splice(idx, 1);
      return { ...doc, pages: nextPages };
    },
  };
}

/**
 * Create a command that deletes a page by ID and restores it at its exact index on undo.
 */
export function createDeletePageCommand(
  pageId: number,
  options?: { label?: string }
): Command<VDocument> {
  let captured = false;
  let deletedPage: VPage | null = null;
  let deletedIndex = -1;

  return {
    label: options?.label ?? `Delete Page ${pageId}`,
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      if (!captured) {
        captured = true;
        const idx = doc.pages.findIndex((p) => p.id === pageId);
        if (idx === -1) {
          return doc;
        }
        deletedIndex = idx;
        deletedPage = cloneValue(doc.pages[idx]);
      }

      if (!deletedPage) {
        return doc;
      }

      const idx = doc.pages.findIndex((p) => p.id === pageId);
      if (idx === -1) {
        return doc;
      }
      const nextPages = doc.pages.slice();
      nextPages.splice(idx, 1);
      return { ...doc, pages: nextPages };
    },

    undo(doc: VDocument): VDocument {
      if (!deletedPage) {
        return doc;
      }
      const insertAt = clampIndex(deletedIndex, doc.pages.length);
      const nextPages = doc.pages.slice();
      nextPages.splice(insertAt, 0, cloneValue(deletedPage));
      return { ...doc, pages: nextPages };
    },
  };
}

/**
 * Create a command that replaces a page's `connects` glue array.
 */
export function createSetConnectsCommand(
  pageId: number,
  nextConnects: VConnect[],
  options?: { label?: string }
): Command<VDocument> {
  const nextSnapshot = cloneValue(nextConnects);
  let captured = false;
  let foundPage = false;
  let prevConnects: VConnect[] = [];

  return {
    label: options?.label ?? 'Update Connections',
    timestamp: Date.now(),

    execute(doc: VDocument): VDocument {
      if (!captured) {
        captured = true;
        const page = doc.pages.find((p) => p.id === pageId);
        if (!page) {
          foundPage = false;
          return doc;
        }
        foundPage = true;
        prevConnects = cloneValue(page.connects);
      }

      if (!foundPage) {
        return doc;
      }

      return updatePage(doc, pageId, (page) => ({
        ...page,
        connects: cloneValue(nextSnapshot),
      })).doc;
    },

    undo(doc: VDocument): VDocument {
      if (!foundPage) {
        return doc;
      }

      return updatePage(doc, pageId, (page) => ({
        ...page,
        connects: cloneValue(prevConnects),
      })).doc;
    },
  };
}
