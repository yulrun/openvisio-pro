/**
 * "Sanitize Stencil Colouring" — freezes flag-driven colour formulas and then removes the
 * Installing / Removing / Request Verification actions and their `User.IsFor*` boolean flags.
 *
 * Order matters: every cell whose formula references a flag is first frozen to its current
 * evaluated value (so nothing changes colour), and only then are the flags/actions removed.
 *
 * Pure TypeScript (no React). Mutates the shapes passed in; callers should pass clones.
 */
import type { VCell, VRow, VSection, VShape } from '@/types/visio';

const FLAG_NAMES = ['IsForInstall', 'IsForRemove', 'IsForVerification'] as const;
const FLAG_RE = /\bIsFor(?:Install|Remove|Verification)\b/i;
const FLAG_ROW_NAMES = new Set(FLAG_NAMES.map((n) => n.toLowerCase()));

export interface SanitizeColouringResult {
  /** Cells frozen to their evaluated value */
  frozenCells: number;
  /** Action rows removed */
  removedActions: number;
  /** User flag rows removed */
  removedFlags: number;
  /** Cells still referencing a flag after sanitizing (should be 0) */
  remainingReferences: number;
}

export interface SanitizeColouringOptions {
  findMaster?: (shape: VShape) => VShape | undefined;
  resolveEvaluatedCell?: (
    shape: VShape,
    cellName: string,
    sectionKey?: string,
    rowSelector?: string | number,
  ) => VCell | undefined;
  shouldSuppressInheritedRows?: (shape: VShape) => boolean;
}

function referencesFlag(cell: VCell | undefined): boolean {
  return !!cell?.formula && FLAG_RE.test(cell.formula);
}

function isInhFormula(cell: VCell | undefined): boolean {
  return !!cell?.formula && /^inh$/i.test(cell.formula.trim());
}

function hasUsableValue(cell: VCell | undefined): cell is VCell {
  if (!cell) return false;
  const trimmed = (cell.value ?? '').trim();
  return trimmed !== '' && trimmed.toLowerCase() !== 'themed';
}

function freezeCell(cell: VCell): void {
  // Keep the cached value/unit, drop the formula (and any stale error).
  delete cell.formula;
  delete cell.err;
}

function pickFrozenCopy(
  local: VCell | undefined,
  masterCell: VCell,
  resolved: VCell | undefined,
): VCell {
  let source: VCell;
  if (isInhFormula(local) && hasUsableValue(local)) {
    source = local;
  } else if (hasUsableValue(resolved)) {
    source = resolved;
  } else {
    source = masterCell;
  }
  const copy: VCell = { ...source };
  freezeCell(copy);
  return copy;
}

function isLiteralLockTrue(cell: VCell | undefined): boolean {
  if (!cell) return false;
  const valStr = (cell.value ?? '').trim().toLowerCase();
  const isTruthy = cell.numericValue === 1 || valStr === '1' || valStr === 'true';
  if (!isTruthy) return false;
  if (!cell.formula) return true;
  return /^(?:1|true)$/i.test(cell.formula.trim());
}

function isActionsSection(key: string, section: VSection): boolean {
  return /^actions?$/i.test(section.name) || /^actions?$/i.test(key);
}

function isUserSection(key: string, section: VSection): boolean {
  return /^user$/i.test(section.name) || /^user$/i.test(key);
}

function rowReferencesFlag(row: VRow): boolean {
  return Object.values(row.cells).some(referencesFlag);
}

function isFlagRow(row: VRow): boolean {
  return row.name !== undefined && FLAG_ROW_NAMES.has(row.name.toLowerCase());
}

function findLocalSection(shape: VShape, secKey: string, mSec: VSection): VSection | undefined {
  if (Object.prototype.hasOwnProperty.call(shape.sheet.sections, secKey)) {
    return shape.sheet.sections[secKey];
  }
  const targetIdx = mSec.index;
  for (const sec of Object.values(shape.sheet.sections)) {
    if (sec.name === mSec.name && (targetIdx === undefined || sec.index === targetIdx)) {
      return sec;
    }
  }
  return undefined;
}

function findOrCreateLocalSection(shape: VShape, secKey: string, mSec: VSection): VSection {
  const existing = findLocalSection(shape, secKey, mSec);
  if (existing) return existing;
  const created: VSection = {
    name: mSec.name,
    ...(mSec.index !== undefined ? { index: mSec.index } : {}),
    cells: {},
    rows: [],
  };
  shape.sheet.sections[secKey] = created;
  return created;
}

function findLocalRow(section: VSection, mRow: VRow): VRow | undefined {
  if (mRow.name !== undefined) {
    return section.rows.find((r) => r.name === mRow.name);
  }
  if (mRow.index !== undefined) {
    return section.rows.find((r) => r.index === mRow.index);
  }
  return undefined;
}

/**
 * Materialise master-inherited flag formulas on a sparse instance so they can be frozen
 * locally using the instance's evaluated value (falling back to cached/master value).
 * Returns true if any inherited cell was frozen.
 */
function materialiseInherited(
  shape: VShape,
  master: VShape | undefined,
  res: SanitizeColouringResult,
  opts: SanitizeColouringOptions,
): boolean {
  if (!master) return false;
  let frozenAny = false;

  // 1. Top-level cells
  for (const [name, mCell] of Object.entries(master.sheet.cells)) {
    if (!referencesFlag(mCell)) continue;
    const local = shape.sheet.cells[name];
    if (local && !isInhFormula(local)) continue;
    const resolved = opts.resolveEvaluatedCell?.(shape, name);
    shape.sheet.cells[name] = pickFrozenCopy(local, mCell, resolved);
    res.frozenCells += 1;
    frozenAny = true;
  }

  // 2. Section cells & section rows
  for (const [secKey, mSec] of Object.entries(master.sheet.sections)) {
    if (isActionsSection(secKey, mSec)) continue;

    for (const [cellName, mCell] of Object.entries(mSec.cells)) {
      if (!referencesFlag(mCell)) continue;
      const existingSec = findLocalSection(shape, secKey, mSec);
      const local = existingSec?.cells[cellName];
      if (local && !isInhFormula(local)) continue;
      const localSec = existingSec ?? findOrCreateLocalSection(shape, secKey, mSec);
      const resolved = opts.resolveEvaluatedCell?.(shape, cellName, secKey);
      localSec.cells[cellName] = pickFrozenCopy(local, mCell, resolved);
      res.frozenCells += 1;
      frozenAny = true;
    }

    const userSec = isUserSection(secKey, mSec);
    for (const mRow of mSec.rows) {
      if (mRow.del === true) continue;
      if (userSec && isFlagRow(mRow)) continue;

      const existingSec = findLocalSection(shape, secKey, mSec);
      const existingRow = existingSec ? findLocalRow(existingSec, mRow) : undefined;
      if (existingRow?.del === true) continue;

      for (const [cellName, mCell] of Object.entries(mRow.cells)) {
        if (!referencesFlag(mCell)) continue;
        const local = existingRow?.cells[cellName];
        if (local && !isInhFormula(local)) continue;

        const localSec = existingSec ?? findOrCreateLocalSection(shape, secKey, mSec);
        let localRow = existingRow ?? findLocalRow(localSec, mRow);
        if (!localRow) {
          localRow = {
            ...(mRow.index !== undefined ? { index: mRow.index } : {}),
            ...(mRow.name !== undefined ? { name: mRow.name } : {}),
            ...(mRow.type !== undefined ? { type: mRow.type } : {}),
            cells: {},
          };
          localSec.rows.push(localRow);
        }
        const rowSelector = mRow.name ?? mRow.index;
        const resolved = opts.resolveEvaluatedCell?.(shape, cellName, secKey, rowSelector);
        localRow.cells[cellName] = pickFrozenCopy(local, mCell, resolved);
        res.frozenCells += 1;
        frozenAny = true;
      }
    }
  }

  return frozenAny;
}

function suppressInheritedRow(
  shape: VShape,
  secKey: string,
  mSec: VSection,
  mRow: VRow,
): boolean {
  const localSec = findOrCreateLocalSection(shape, secKey, mSec);
  const existing = findLocalRow(localSec, mRow);
  if (existing) {
    if (existing.del === true) return false;
    existing.del = true;
    existing.cells = {};
    return true;
  }
  localSec.rows.push({
    ...(mRow.index !== undefined ? { index: mRow.index } : {}),
    ...(mRow.name !== undefined ? { name: mRow.name } : {}),
    ...(mRow.type !== undefined ? { type: mRow.type } : {}),
    del: true,
    cells: {},
  });
  return true;
}

function sanitizeShape(
  shape: VShape,
  res: SanitizeColouringResult,
  opts: SanitizeColouringOptions,
): void {
  const master = opts.findMaster?.(shape);
  let frozenOnThisShape = materialiseInherited(shape, master, res, opts);

  // 1. Freeze colour/any other formulas that depend on the flags (before removing them)
  const freezeSection = (key: string, section: VSection): void => {
    if (isActionsSection(key, section)) return;
    const userSec = isUserSection(key, section);
    for (const cell of Object.values(section.cells)) {
      if (referencesFlag(cell)) {
        freezeCell(cell);
        res.frozenCells += 1;
        frozenOnThisShape = true;
      }
    }
    for (const row of section.rows) {
      if (userSec && isFlagRow(row)) continue;
      for (const cell of Object.values(row.cells)) {
        if (referencesFlag(cell)) {
          freezeCell(cell);
          res.frozenCells += 1;
          frozenOnThisShape = true;
        }
      }
    }
  };
  for (const cell of Object.values(shape.sheet.cells)) {
    if (referencesFlag(cell)) {
      freezeCell(cell);
      res.frozenCells += 1;
      frozenOnThisShape = true;
    }
  }
  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    freezeSection(key, section);
  }

  // 1b. Unlock literal LockFormat=1 when we froze flag-driven colouring on this shape
  if (frozenOnThisShape) {
    const localLock = shape.sheet.cells.LockFormat;
    const masterLock = master?.sheet.cells.LockFormat;
    const shouldUnlock =
      (localLock !== undefined && isLiteralLockTrue(localLock)) ||
      ((localLock === undefined || isInhFormula(localLock)) &&
        masterLock !== undefined &&
        isLiteralLockTrue(masterLock));
    if (shouldUnlock) {
      shape.sheet.cells.LockFormat = {
        name: 'LockFormat',
        value: '0',
        numericValue: 0,
        unit: 'BOOL',
      };
    }
  }

  // 2. Remove the actions that toggle the flags
  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    if (!isActionsSection(key, section)) continue;
    const before = section.rows.length;
    section.rows = section.rows.filter((r) => !rowReferencesFlag(r));
    res.removedActions += before - section.rows.length;
  }

  // 3. Remove the boolean flags themselves
  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    if (!isUserSection(key, section)) continue;
    const before = section.rows.length;
    section.rows = section.rows.filter((r) => !isFlagRow(r));
    res.removedFlags += before - section.rows.length;
  }

  // 4. For shared masters that cannot be stripped globally, add del:true tombstones locally
  if (master && opts.shouldSuppressInheritedRows?.(shape)) {
    for (const [secKey, mSec] of Object.entries(master.sheet.sections)) {
      if (isActionsSection(secKey, mSec)) {
        for (const mRow of mSec.rows) {
          if (mRow.del === true || !rowReferencesFlag(mRow)) continue;
          if (suppressInheritedRow(shape, secKey, mSec, mRow)) {
            res.removedActions += 1;
          }
        }
      } else if (isUserSection(secKey, mSec)) {
        for (const mRow of mSec.rows) {
          if (mRow.del === true || !isFlagRow(mRow)) continue;
          if (suppressInheritedRow(shape, secKey, mSec, mRow)) {
            res.removedFlags += 1;
          }
        }
      }
    }
  }

  for (const child of shape.shapes) {
    sanitizeShape(child, res, opts);
  }
}

function countRemaining(shape: VShape): number {
  let n = 0;
  for (const cell of Object.values(shape.sheet.cells)) if (referencesFlag(cell)) n += 1;
  for (const section of Object.values(shape.sheet.sections)) {
    for (const cell of Object.values(section.cells)) if (referencesFlag(cell)) n += 1;
    for (const row of section.rows) {
      for (const cell of Object.values(row.cells)) if (referencesFlag(cell)) n += 1;
    }
  }
  for (const child of shape.shapes) n += countRemaining(child);
  return n;
}

/** Returns true when the tree still contains any flag-driven formulas or flag rows. */
export function hasColouringFlags(shape: VShape): boolean {
  if (countRemaining(shape) > 0) return true;
  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    if (isUserSection(key, section) && section.rows.some((r) => !r.del && isFlagRow(r))) return true;
  }
  return shape.shapes.some(hasColouringFlags);
}

/** Sanitize the given shape trees in place. */
export function sanitizeColouring(
  shapes: VShape[],
  optionsOrFindMaster?: SanitizeColouringOptions | ((s: VShape) => VShape | undefined),
): SanitizeColouringResult {
  const opts: SanitizeColouringOptions =
    typeof optionsOrFindMaster === 'function'
      ? { findMaster: optionsOrFindMaster }
      : (optionsOrFindMaster ?? {});
  const res: SanitizeColouringResult = {
    frozenCells: 0,
    removedActions: 0,
    removedFlags: 0,
    remainingReferences: 0,
  };
  for (const s of shapes) sanitizeShape(s, res, opts);
  res.remainingReferences = shapes.reduce((n, s) => n + countRemaining(s), 0);
  return res;
}
