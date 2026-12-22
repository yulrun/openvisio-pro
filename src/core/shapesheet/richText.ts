/**
 * Rich Text Run & Character Formatting Helpers (ShapeSheet-Backed).
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Implements Word/Visio-style per-selection Character section formatting,
 * run splitting/merging, and non-destructive plain-text editing across runs.
 */

import { VISIO_STANDARD_COLORS } from '@/core/document/factory';
import { findMasterShape, resolveEffectiveSections } from '@/core/shapesheet/inheritance';
import type { VCell, VDocument, VRow, VSection, VShape, VTextRun } from '@/types/visio';

const DEFAULT_FONT_ID = 0;
const DEFAULT_SIZE_PT = 11;
const DEFAULT_SIZE_IN = DEFAULT_SIZE_PT / 72;
const DEFAULT_STYLE_BITS = 0;
const DEFAULT_COLOR = '#000000';
const PT_PER_IN = 72;
const SIZE_EPS = 1e-6;

/** Partial Character-row formatting update applied to a text selection range. */
export interface CharFormatPatch {
  font?: number;
  sizeIn?: number;
  sizePt?: number;
  styleBits?: number;
  toggleStyleBit?: 1 | 2 | 4;
  color?: string;
}

/** Resolved Character formatting summary at a text offset or selection. */
export interface CharStyleSummary {
  fontId: number;
  sizePt: number;
  styleBits: number;
  color: string;
}

function readCellNumber(cell: VCell | undefined, fallback: number): number {
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) return parsed;
  }
  return fallback;
}

function normalizeColorValue(doc: VDocument, raw: string | undefined, fallback: string): string {
  if (!raw) return fallback;
  const trimmed = raw.trim();
  if (!trimmed) return fallback;
  const lower = trimmed.toLowerCase();
  if (lower === 'themed' || lower === 'inh' || lower === 'none' || lower === 'transparent') {
    return fallback;
  }

  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) {
    return trimmed.toUpperCase();
  }
  const m3 = /^#([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(trimmed);
  if (m3) {
    return `#${m3[1]}${m3[1]}${m3[2]}${m3[2]}${m3[3]}${m3[3]}`.toUpperCase();
  }
  const rgbMatch = /^RGB\s*\(\s*([-\d.]+)\s*,\s*([-\d.]+)\s*,\s*([-\d.]+)\s*\)$/i.exec(trimmed);
  if (rgbMatch) {
    const toHex = (n: number): string =>
      Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0').toUpperCase();
    return `#${toHex(Number(rgbMatch[1]))}${toHex(Number(rgbMatch[2]))}${toHex(Number(rgbMatch[3]))}`;
  }
  if (/^\d+$/.test(trimmed)) {
    const idx = Number(trimmed);
    const mapped = doc.colors[idx] ?? VISIO_STANDARD_COLORS[idx];
    if (mapped && mapped.toLowerCase() !== 'themed') {
      return normalizeColorValue(doc, mapped, fallback);
    }
  }
  return fallback;
}

function normalizePatchColor(raw: string): string {
  const trimmed = raw.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) {
    return trimmed.toUpperCase();
  }
  const m3 = /^#([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(trimmed);
  if (m3) {
    return `#${m3[1]}${m3[1]}${m3[2]}${m3[2]}${m3[3]}${m3[3]}`.toUpperCase();
  }
  return trimmed;
}

function cloneCell(cell: VCell): VCell {
  return { ...cell };
}

function cloneRow(row: VRow, fallbackIndex?: number): VRow {
  const cells: Record<string, VCell> = {};
  for (const [key, cell] of Object.entries(row.cells)) {
    cells[key] = cloneCell(cell);
  }
  const cloned: VRow = { cells };
  const resolvedIndex = row.index !== undefined ? row.index : fallbackIndex;
  if (resolvedIndex !== undefined) cloned.index = resolvedIndex;
  if (row.name !== undefined) cloned.name = row.name;
  if (row.type !== undefined) cloned.type = row.type;
  if (row.del !== undefined) cloned.del = row.del;
  return cloned;
}

function createDefaultCharRow(index = 0): VRow {
  return {
    index,
    cells: {
      Font: {
        name: 'Font',
        value: String(DEFAULT_FONT_ID),
        numericValue: DEFAULT_FONT_ID,
        unit: 'NUM',
        formula: String(DEFAULT_FONT_ID),
      },
      Size: {
        name: 'Size',
        value: String(DEFAULT_SIZE_IN),
        numericValue: DEFAULT_SIZE_IN,
        unit: 'PT',
        formula: `${DEFAULT_SIZE_PT} pt`,
      },
      Style: {
        name: 'Style',
        value: String(DEFAULT_STYLE_BITS),
        numericValue: DEFAULT_STYLE_BITS,
        unit: 'NUM',
        formula: String(DEFAULT_STYLE_BITS),
      },
      Color: {
        name: 'Color',
        value: DEFAULT_COLOR,
        unit: 'COLOR',
        formula: DEFAULT_COLOR,
      },
    },
  };
}

function getEffectiveCharacterSection(doc: VDocument, shape: VShape): VSection | undefined {
  const effective = resolveEffectiveSections(doc, shape);
  return (
    effective.Character?.section ??
    Object.values(effective).find((entry) => entry.section.name === 'Character')?.section
  );
}

function findCharRowByIndex(rows: readonly VRow[], cp: number): VRow | undefined {
  const active = rows.filter((row) => row.del !== true);
  if (active.length === 0) return undefined;
  return (
    active.find((row) => row.index === cp) ??
    active.find((row) => row.index === 0) ??
    active[0]
  );
}

function cloneBaseCharRows(doc: VDocument, shape: VShape): VRow[] {
  const charSec = getEffectiveCharacterSection(doc, shape);
  if (!charSec) {
    return [createDefaultCharRow(0)];
  }
  const cloned = charSec.rows
    .map((row, idx) => ({ row, idx }))
    .filter(({ row }) => row.del !== true)
    .map(({ row, idx }) => cloneRow(row, idx));
  return cloned.length > 0 ? cloned : [createDefaultCharRow(0)];
}

function readRowCellWithFallback(
  rows: readonly VRow[],
  targetCp: number,
  cellName: string,
): VCell | undefined {
  const row = findCharRowByIndex(rows, targetCp);
  if (row?.cells[cellName]) return row.cells[cellName];
  const row0 = findCharRowByIndex(rows, 0);
  return row0?.cells[cellName];
}

function mergeAdjacentRuns(runs: readonly VTextRun[]): VTextRun[] {
  const merged: VTextRun[] = [];
  for (const run of runs) {
    if (run.text.length === 0 && run.fld === undefined) continue;
    const prev = merged[merged.length - 1];
    if (
      prev &&
      prev.fld === undefined &&
      run.fld === undefined &&
      (prev.cp ?? 0) === (run.cp ?? 0) &&
      (prev.pp ?? 0) === (run.pp ?? 0) &&
      prev.tp === run.tp
    ) {
      prev.text += run.text;
    } else {
      const copy: VTextRun = {
        text: run.text,
        cp: run.cp ?? 0,
        pp: run.pp ?? 0,
      };
      if (run.tp !== undefined) copy.tp = run.tp;
      if (run.fld !== undefined) copy.fld = run.fld;
      merged.push(copy);
    }
  }
  return merged;
}

function formatPtFormula(sizePt: number): string {
  const rounded = Math.round(sizePt * 100) / 100;
  return `${Number.isInteger(rounded) ? rounded : rounded} pt`;
}

function cellsEqual(
  doc: VDocument,
  key: string,
  cellA: VCell | undefined,
  cellB: VCell | undefined,
): boolean {
  if (cellA === undefined && cellB === undefined) return true;
  if (key === 'Font') {
    return (
      Math.round(readCellNumber(cellA, DEFAULT_FONT_ID)) ===
      Math.round(readCellNumber(cellB, DEFAULT_FONT_ID))
    );
  }
  if (key === 'Style') {
    return (
      Math.round(readCellNumber(cellA, DEFAULT_STYLE_BITS)) ===
      Math.round(readCellNumber(cellB, DEFAULT_STYLE_BITS))
    );
  }
  if (key === 'Size') {
    const a = readCellNumber(cellA, DEFAULT_SIZE_IN);
    const b = readCellNumber(cellB, DEFAULT_SIZE_IN);
    return Math.abs(a - b) < SIZE_EPS;
  }
  if (key === 'Color') {
    const a = normalizeColorValue(doc, cellA?.value, DEFAULT_COLOR);
    const b = normalizeColorValue(doc, cellB?.value, DEFAULT_COLOR);
    return a.toUpperCase() === b.toUpperCase();
  }
  if (cellA === undefined || cellB === undefined) return false;
  return (
    cellA.value === cellB.value &&
    cellA.numericValue === cellB.numericValue &&
    cellA.formula === cellB.formula &&
    cellA.unit === cellB.unit
  );
}

function charRowsEqual(doc: VDocument, rowA: VRow, rowB: VRow): boolean {
  const keys = new Set<string>([
    'Font',
    'Size',
    'Style',
    'Color',
    ...Object.keys(rowA.cells),
    ...Object.keys(rowB.cells),
  ]);
  for (const key of keys) {
    if (!cellsEqual(doc, key, rowA.cells[key], rowB.cells[key])) {
      return false;
    }
  }
  return true;
}

function applyPatchToCharRow(
  baseRow: VRow,
  patch: CharFormatPatch,
  toggleTargetOn: boolean | undefined,
): VRow {
  const nextRow = cloneRow(baseRow);
  const cells = nextRow.cells;

  if (patch.font !== undefined) {
    const fontId = Math.max(0, Math.round(patch.font));
    cells.Font = {
      name: 'Font',
      value: String(fontId),
      numericValue: fontId,
      unit: 'NUM',
      formula: String(fontId),
    };
  }

  if (patch.sizeIn !== undefined || patch.sizePt !== undefined) {
    const rawSizeIn =
      patch.sizeIn !== undefined ? patch.sizeIn : (patch.sizePt as number) / PT_PER_IN;
    const safeSizeIn = Math.max(1 / PT_PER_IN, rawSizeIn);
    const safeSizePt =
      patch.sizePt !== undefined
        ? Math.max(1, patch.sizePt)
        : Math.round(safeSizeIn * PT_PER_IN * 10) / 10;
    cells.Size = {
      name: 'Size',
      value: String(safeSizeIn),
      numericValue: safeSizeIn,
      unit: 'PT',
      formula: formatPtFormula(safeSizePt),
    };
  }

  if (patch.styleBits !== undefined) {
    const bits = Math.max(0, Math.round(patch.styleBits));
    cells.Style = {
      name: 'Style',
      value: String(bits),
      numericValue: bits,
      unit: 'NUM',
      formula: String(bits),
    };
  } else if (patch.toggleStyleBit !== undefined) {
    const curBits = Math.round(readCellNumber(cells.Style, DEFAULT_STYLE_BITS));
    const nextBits = toggleTargetOn
      ? curBits | patch.toggleStyleBit
      : curBits & ~patch.toggleStyleBit;
    cells.Style = {
      name: 'Style',
      value: String(nextBits),
      numericValue: nextBits,
      unit: 'NUM',
      formula: String(nextBits),
    };
  }

  if (patch.color !== undefined) {
    const normalized = normalizePatchColor(patch.color);
    cells.Color = {
      name: 'Color',
      value: normalized,
      unit: 'COLOR',
      formula: normalized,
    };
  }

  return nextRow;
}

function getOrCreateCharRowIndex(
  doc: VDocument,
  charRows: VRow[],
  candidate: VRow,
): number {
  for (let i = 0; i < charRows.length; i += 1) {
    if (charRowsEqual(doc, charRows[i], candidate)) {
      return charRows[i].index ?? i;
    }
  }
  const maxIndex = charRows.reduce(
    (max, row, i) => Math.max(max, row.index ?? i),
    -1,
  );
  const newIndex = maxIndex + 1;
  candidate.index = newIndex;
  charRows.push(candidate);
  return newIndex;
}

function findStyleCpAtOffset(runs: readonly VTextRun[], offset: number): number {
  if (runs.length === 0) return 0;
  const totalLen = getPlainTextFromRuns(runs).length;
  if (totalLen === 0) return runs[0].cp ?? 0;

  const clamped = Math.max(0, Math.min(totalLen, offset));
  let cursor = 0;
  for (const run of runs) {
    const len = run.text.length;
    if (len === 0) continue;
    if (clamped >= cursor && clamped < cursor + len) {
      return run.cp ?? 0;
    }
    cursor += len;
  }

  // Offset is at the very end: return the cp of the last non-empty run
  for (let i = runs.length - 1; i >= 0; i -= 1) {
    if (runs[i].text.length > 0) {
      return runs[i].cp ?? 0;
    }
  }
  return runs[runs.length - 1].cp ?? 0;
}

/**
 * Return a shape's text runs normalized with explicit `cp` and `pp` indices
 * (defaulting to `0` and carrying forward across runs when omitted),
 * falling back to the shape's master text when the shape has no local text.
 */
export function getNormalizedTextRuns(doc: VDocument, shape: VShape): VTextRun[] {
  const source =
    shape.text && shape.text.length > 0 ? shape.text : findMasterShape(doc, shape)?.text;
  if (!source || source.length === 0) return [];

  let activeCp = 0;
  let activePp = 0;
  return source.map((run) => {
    if (run.cp !== undefined) activeCp = run.cp;
    if (run.pp !== undefined) activePp = run.pp;
    const normalized: VTextRun = {
      text: run.text,
      cp: activeCp,
      pp: activePp,
    };
    if (run.tp !== undefined) normalized.tp = run.tp;
    if (run.fld !== undefined) normalized.fld = run.fld;
    return normalized;
  });
}

/**
 * Concatenate the plain text content across a sequence of `VTextRun` items.
 */
export function getPlainTextFromRuns(runs: readonly VTextRun[]): string {
  return runs.map((run) => run.text).join('');
}

/**
 * Read the effective Character formatting summary at character offset `start`.
 */
export function getCharStyleSummaryAtRange(
  doc: VDocument,
  shape: VShape,
  start: number,
  _end?: number,
): CharStyleSummary {
  const runs = getNormalizedTextRuns(doc, shape);
  const cp = findStyleCpAtOffset(runs, start);
  const charSec = getEffectiveCharacterSection(doc, shape);
  const rows = charSec?.rows ?? [];

  const fontCell = readRowCellWithFallback(rows, cp, 'Font');
  const sizeCell = readRowCellWithFallback(rows, cp, 'Size');
  const styleCell = readRowCellWithFallback(rows, cp, 'Style');
  const colorCell = readRowCellWithFallback(rows, cp, 'Color');

  const fontId = Math.round(readCellNumber(fontCell, DEFAULT_FONT_ID));
  const rawSizeIn = readCellNumber(sizeCell, DEFAULT_SIZE_IN);
  const safeSizeIn = rawSizeIn > 0 ? rawSizeIn : DEFAULT_SIZE_IN;
  const sizePt = Math.round(safeSizeIn * PT_PER_IN * 10) / 10;
  const styleBits = Math.round(readCellNumber(styleCell, DEFAULT_STYLE_BITS));
  const color = normalizeColorValue(doc, colorCell?.value, DEFAULT_COLOR);

  return { fontId, sizePt, styleBits, color };
}

/**
 * Apply a `CharFormatPatch` to the character range `[start, end)` of a shape,
 * splitting runs at the selection boundaries, deduplicating `Character` rows,
 * and merging adjacent compatible non-field runs.
 *
 * When `start >= end` (collapsed caret) or the shape text is empty, formats
 * the entire shape range `[0, totalLen]` (or row `0` when empty).
 */
export function applyCharFormatToShapeRange(
  doc: VDocument,
  shape: VShape,
  start: number,
  end: number,
  patch: CharFormatPatch,
): { runs: VTextRun[]; charRows: VRow[] } {
  const runs = getNormalizedTextRuns(doc, shape);
  const charRows = cloneBaseCharRows(doc, shape);
  const totalLen = getPlainTextFromRuns(runs).length;

  if (totalLen === 0) {
    const baseRow = findCharRowByIndex(charRows, 0) ?? createDefaultCharRow(0);
    const curBits = Math.round(readCellNumber(baseRow.cells.Style, DEFAULT_STYLE_BITS));
    const toggleTargetOn =
      patch.toggleStyleBit !== undefined
        ? (curBits & patch.toggleStyleBit) === 0
        : undefined;
    const patched = applyPatchToCharRow(baseRow, patch, toggleTargetOn);
    const idx = baseRow.index ?? 0;
    const pos = charRows.findIndex((row, i) => (row.index ?? i) === idx);
    patched.index = idx;
    if (pos >= 0) {
      charRows[pos] = patched;
    } else {
      charRows.push(patched);
    }
    return { runs, charRows };
  }

  const formatAll = start >= end;
  const selStart = formatAll ? 0 : Math.max(0, Math.min(totalLen, start));
  const selEnd = formatAll ? totalLen : Math.max(selStart, Math.min(totalLen, end));

  interface SplitSegment {
    run: VTextRun;
    inSelection: boolean;
  }

  const segments: SplitSegment[] = [];
  let cursor = 0;

  for (const run of runs) {
    const len = run.text.length;
    if (len === 0) {
      segments.push({ run: { ...run }, inSelection: false });
      continue;
    }

    const runStart = cursor;
    const runEnd = cursor + len;
    cursor = runEnd;

    if (runEnd <= selStart || runStart >= selEnd) {
      segments.push({ run: { ...run }, inSelection: false });
      continue;
    }

    if (runStart < selStart) {
      const prefix: VTextRun = {
        text: run.text.slice(0, selStart - runStart),
        cp: run.cp ?? 0,
        pp: run.pp ?? 0,
      };
      if (run.tp !== undefined) prefix.tp = run.tp;
      segments.push({ run: prefix, inSelection: false });
    }

    const midStart = Math.max(runStart, selStart) - runStart;
    const midEnd = Math.min(runEnd, selEnd) - runStart;
    const middle: VTextRun = {
      text: run.text.slice(midStart, midEnd),
      cp: run.cp ?? 0,
      pp: run.pp ?? 0,
    };
    if (run.tp !== undefined) middle.tp = run.tp;
    if (run.fld !== undefined && midStart === 0 && midEnd === len) {
      middle.fld = run.fld;
    }
    segments.push({ run: middle, inSelection: true });

    if (runEnd > selEnd) {
      const suffix: VTextRun = {
        text: run.text.slice(selEnd - runStart),
        cp: run.cp ?? 0,
        pp: run.pp ?? 0,
      };
      if (run.tp !== undefined) suffix.tp = run.tp;
      segments.push({ run: suffix, inSelection: false });
    }
  }

  let toggleTargetOn: boolean | undefined;
  if (patch.toggleStyleBit !== undefined) {
    const firstSelected =
      segments.find((seg) => seg.inSelection && seg.run.text.length > 0) ??
      segments.find((seg) => seg.inSelection);
    const firstCp = firstSelected?.run.cp ?? 0;
    const firstStyleCell = readRowCellWithFallback(charRows, firstCp, 'Style');
    const firstStyleBits = Math.round(readCellNumber(firstStyleCell, DEFAULT_STYLE_BITS));
    toggleTargetOn = (firstStyleBits & patch.toggleStyleBit) === 0;
  }

  const nextRuns: VTextRun[] = segments.map((seg) => {
    if (!seg.inSelection) return seg.run;
    const baseCp = seg.run.cp ?? 0;
    const baseRow = findCharRowByIndex(charRows, baseCp) ?? createDefaultCharRow(baseCp);
    const patchedRow = applyPatchToCharRow(baseRow, patch, toggleTargetOn);
    const targetCp = getOrCreateCharRowIndex(doc, charRows, patchedRow);
    const updated: VTextRun = {
      text: seg.run.text,
      cp: targetCp,
      pp: seg.run.pp ?? 0,
    };
    if (seg.run.tp !== undefined) updated.tp = seg.run.tp;
    if (seg.run.fld !== undefined) updated.fld = seg.run.fld;
    return updated;
  });

  return {
    runs: mergeAdjacentRuns(nextRuns),
    charRows,
  };
}

/**
 * Update plain text across existing rich-text runs while preserving the styling
 * of untouched prefix and suffix text using longest common prefix/suffix diffing.
 */
export function updateRichTextPreservingRuns(
  prevRuns: readonly VTextRun[],
  nextPlainText: string,
): VTextRun[] {
  if (nextPlainText.length === 0) return [];
  if (prevRuns.length === 0) {
    return [{ text: nextPlainText, cp: 0, pp: 0 }];
  }

  let activeCp = 0;
  let activePp = 0;
  const normPrev: VTextRun[] = prevRuns.map((run) => {
    if (run.cp !== undefined) activeCp = run.cp;
    if (run.pp !== undefined) activePp = run.pp;
    const copy: VTextRun = { text: run.text, cp: activeCp, pp: activePp };
    if (run.tp !== undefined) copy.tp = run.tp;
    if (run.fld !== undefined) copy.fld = run.fld;
    return copy;
  });

  const prevPlain = getPlainTextFromRuns(normPrev);
  if (prevPlain === nextPlainText) {
    return mergeAdjacentRuns(normPrev);
  }

  const minLen = Math.min(prevPlain.length, nextPlainText.length);
  let prefixLen = 0;
  while (prefixLen < minLen && prevPlain[prefixLen] === nextPlainText[prefixLen]) {
    prefixLen += 1;
  }

  let suffixLen = 0;
  while (
    suffixLen < minLen - prefixLen &&
    prevPlain[prevPlain.length - 1 - suffixLen] ===
      nextPlainText[nextPlainText.length - 1 - suffixLen]
  ) {
    suffixLen += 1;
  }

  const prevMidEnd = prevPlain.length - suffixLen;
  const insertedText = nextPlainText.slice(prefixLen, nextPlainText.length - suffixLen);

  const sliceRange = (rangeStart: number, rangeEnd: number): VTextRun[] => {
    if (rangeEnd <= rangeStart) return [];
    const out: VTextRun[] = [];
    let cursor = 0;
    for (const run of normPrev) {
      const len = run.text.length;
      if (len === 0) continue;
      const runStart = cursor;
      const runEnd = cursor + len;
      cursor = runEnd;

      if (runEnd <= rangeStart || runStart >= rangeEnd) continue;
      const s0 = Math.max(runStart, rangeStart) - runStart;
      const s1 = Math.min(runEnd, rangeEnd) - runStart;
      const sliced: VTextRun = {
        text: run.text.slice(s0, s1),
        cp: run.cp ?? 0,
        pp: run.pp ?? 0,
      };
      if (run.tp !== undefined) sliced.tp = run.tp;
      if (run.fld !== undefined && s0 === 0 && s1 === len) {
        sliced.fld = run.fld;
      }
      out.push(sliced);
    }
    return out;
  };

  const findStyleAtBoundary = (): { cp: number; pp: number; tp?: number } => {
    const targetOffset =
      prefixLen > 0
        ? prefixLen - 1
        : prevMidEnd < prevPlain.length
          ? prevMidEnd
          : 0;
    let cursor = 0;
    for (const run of normPrev) {
      const len = run.text.length;
      if (len === 0) continue;
      if (targetOffset >= cursor && targetOffset < cursor + len) {
        return {
          cp: run.cp ?? 0,
          pp: run.pp ?? 0,
          ...(run.tp !== undefined ? { tp: run.tp } : {}),
        };
      }
      cursor += len;
    }
    const first = normPrev[0];
    return {
      cp: first.cp ?? 0,
      pp: first.pp ?? 0,
      ...(first.tp !== undefined ? { tp: first.tp } : {}),
    };
  };

  const result: VTextRun[] = [];
  result.push(...sliceRange(0, prefixLen));

  if (insertedText.length > 0) {
    const style = findStyleAtBoundary();
    const insertedRun: VTextRun = {
      text: insertedText,
      cp: style.cp,
      pp: style.pp,
    };
    if (style.tp !== undefined) insertedRun.tp = style.tp;
    result.push(insertedRun);
  }

  result.push(...sliceRange(prevMidEnd, prevPlain.length));

  return mergeAdjacentRuns(result);
}
