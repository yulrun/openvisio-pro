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

function referencesFlag(cell: VCell | undefined): boolean {
  return !!cell?.formula && FLAG_RE.test(cell.formula);
}

function freezeCell(cell: VCell): void {
  // Keep the cached value/unit, drop the formula (and any stale error).
  delete cell.formula;
  delete cell.err;
}

function rowReferencesFlag(row: VRow): boolean {
  return Object.values(row.cells).some(referencesFlag);
}

function isFlagRow(row: VRow): boolean {
  return row.name !== undefined && FLAG_ROW_NAMES.has(row.name.toLowerCase());
}

/**
 * Materialise master-inherited flag formulas on a sparse instance so they can be frozen
 * locally using the master's cached value.
 */
function materialiseInherited(shape: VShape, master: VShape | undefined, res: SanitizeColouringResult): void {
  if (!master) return;
  for (const [name, mCell] of Object.entries(master.sheet.cells)) {
    if (!referencesFlag(mCell)) continue;
    const local = shape.sheet.cells[name];
    if (local && local.formula && !/^inh$/i.test(local.formula.trim())) continue;
    const copy: VCell = { ...mCell };
    freezeCell(copy);
    shape.sheet.cells[name] = copy;
    res.frozenCells += 1;
  }
}

function sanitizeShape(
  shape: VShape,
  res: SanitizeColouringResult,
  findMaster?: (s: VShape) => VShape | undefined,
): void {
  materialiseInherited(shape, findMaster?.(shape), res);

  // 1. Freeze colour/any other formulas that depend on the flags (before removing them)
  const freezeSection = (key: string, section: VSection): void => {
    if (/^actions?$/i.test(section.name) || /^actions?$/i.test(key)) return;
    for (const cell of Object.values(section.cells)) {
      if (referencesFlag(cell)) {
        freezeCell(cell);
        res.frozenCells += 1;
      }
    }
    for (const row of section.rows) {
      if (/^user$/i.test(section.name) && isFlagRow(row)) continue;
      for (const cell of Object.values(row.cells)) {
        if (referencesFlag(cell)) {
          freezeCell(cell);
          res.frozenCells += 1;
        }
      }
    }
  };
  for (const cell of Object.values(shape.sheet.cells)) {
    if (referencesFlag(cell)) {
      freezeCell(cell);
      res.frozenCells += 1;
    }
  }
  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    freezeSection(key, section);
  }

  // 2. Remove the actions that toggle the flags
  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    if (!(/^actions?$/i.test(section.name) || /^actions?$/i.test(key))) continue;
    const before = section.rows.length;
    section.rows = section.rows.filter((r) => !rowReferencesFlag(r));
    res.removedActions += before - section.rows.length;
  }

  // 3. Remove the boolean flags themselves
  for (const section of Object.values(shape.sheet.sections)) {
    if (!/^user$/i.test(section.name)) continue;
    const before = section.rows.length;
    section.rows = section.rows.filter((r) => !isFlagRow(r));
    res.removedFlags += before - section.rows.length;
  }

  for (const child of shape.shapes) {
    sanitizeShape(child, res, findMaster);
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
  for (const section of Object.values(shape.sheet.sections)) {
    if (/^user$/i.test(section.name) && section.rows.some(isFlagRow)) return true;
  }
  return shape.shapes.some(hasColouringFlags);
}

/** Sanitize the given shape trees in place. */
export function sanitizeColouring(
  shapes: VShape[],
  findMaster?: (s: VShape) => VShape | undefined,
): SanitizeColouringResult {
  const res: SanitizeColouringResult = {
    frozenCells: 0,
    removedActions: 0,
    removedFlags: 0,
    remainingReferences: 0,
  };
  for (const s of shapes) sanitizeShape(s, res, findMaster);
  res.remainingReferences = shapes.reduce((n, s) => n + countRemaining(s), 0);
  return res;
}
