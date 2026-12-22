/**
 * Visio ShapeSheet Actions section resolver and label cleaner.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 */

import type { VDocument, VRow, VShape } from '@/types/visio';
import { resolveEffectiveSections } from './inheritance';

export interface ShapeActionItem {
  rowKey: string | number;
  label: string;
  checked: boolean;
  disabled: boolean;
  beginGroup: boolean;
  sortKey: number;
}

export interface ShapeActionGroup {
  ownerShapeId: number;
  ownerShapeName: string;
  source: 'self' | 'child' | 'ancestor';
  actions: ShapeActionItem[];
}

const UNSORTED_OFFSET = 10_000;

/**
 * Strip Visio menu hotkey ampersands (`&` -> removed, `&&` -> literal `&`),
 * remove leading `_` menu markers, and trim whitespace.
 */
export function cleanVisioActionLabel(raw: string): string {
  return raw
    .trim()
    .replace(/^_+/, '')
    .replace(/&&/g, '\u0000')
    .replace(/&/g, '')
    .replace(/\u0000/g, '&')
    .trim();
}

function isTruthyActionCell(
  cell: { numericValue?: number; value?: string } | undefined,
): boolean {
  if (!cell) return false;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue !== 0;
  }
  const trimmed = (cell.value ?? '').trim().toLowerCase();
  if (trimmed === 'true' || trimmed === '1') return true;
  if (trimmed === 'false' || trimmed === '0' || trimmed === '') return false;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) && parsed !== 0;
}

function parseActionSortKey(row: VRow, fallback: number): number {
  const cell = row.cells.SortKey;
  if (typeof cell?.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = (cell?.value ?? '').trim();
  if (trimmed !== '') {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }
  return UNSORTED_OFFSET + fallback;
}

/**
 * Collect visible, sorted `Actions` rows for a single shape using merged
 * master + local inheritance from `resolveEffectiveSections`.
 */
export function collectShapeActions(doc: VDocument, shape: VShape): ShapeActionItem[] {
  const eff = resolveEffectiveSections(doc, shape);
  const actionEntry =
    eff.Actions ??
    eff.Action ??
    Object.values(eff).find(
      (entry) => entry.section.name === 'Actions' || entry.section.name === 'Action',
    );
  if (!actionEntry || actionEntry.rows.length === 0) {
    return [];
  }

  const collected: Array<{ item: ShapeActionItem; pos: number }> = [];
  actionEntry.rows.forEach(({ row }, pos) => {
    if (row.del === true) return;
    if (isTruthyActionCell(row.cells.Invisible)) return;

    const label = cleanVisioActionLabel(row.cells.Menu?.value ?? '');
    if (!label) return;

    const fallbackIndex =
      typeof row.index === 'number' && Number.isFinite(row.index) ? row.index : pos + 1;
    const sortKey = parseActionSortKey(row, fallbackIndex);
    const rowKey = row.name ?? row.index ?? pos;

    collected.push({
      item: {
        rowKey,
        label,
        checked: isTruthyActionCell(row.cells.Checked),
        disabled: isTruthyActionCell(row.cells.Disabled),
        beginGroup: isTruthyActionCell(row.cells.BeginGroup),
        sortKey,
      },
      pos,
    });
  });

  collected.sort((a, b) =>
    a.item.sortKey !== b.item.sortKey ? a.item.sortKey - b.item.sortKey : a.pos - b.pos,
  );
  return collected.map((entry) => entry.item);
}

/**
 * Collect action groups for a shape, its group children (up to depth 2), and
 * — if the target shape itself has no actions — the nearest ancestor with actions.
 */
export function collectShapeActionGroups(
  doc: VDocument,
  targetShape: VShape,
  ancestorChain?: readonly VShape[],
): ShapeActionGroup[] {
  const groups: ShapeActionGroup[] = [];
  const seenIds = new Set<number>();

  const selfActions = collectShapeActions(doc, targetShape);
  if (selfActions.length > 0) {
    groups.push({
      ownerShapeId: targetShape.id,
      ownerShapeName: targetShape.name,
      source: 'self',
      actions: selfActions,
    });
    seenIds.add(targetShape.id);
  }

  if (targetShape.type === 'Group' && targetShape.shapes.length > 0) {
    const visitChildren = (shapes: readonly VShape[], depth: number): void => {
      if (depth > 2) return;
      for (const child of shapes) {
        if (!seenIds.has(child.id)) {
          const childActions = collectShapeActions(doc, child);
          if (childActions.length > 0) {
            groups.push({
              ownerShapeId: child.id,
              ownerShapeName: child.name,
              source: 'child',
              actions: childActions,
            });
            seenIds.add(child.id);
          }
        }
        if (child.type === 'Group' && child.shapes.length > 0 && depth < 2) {
          visitChildren(child.shapes, depth + 1);
        }
      }
    };
    visitChildren(targetShape.shapes, 1);
  }

  if (selfActions.length === 0 && ancestorChain && ancestorChain.length > 0) {
    for (let i = ancestorChain.length - 1; i >= 0; i -= 1) {
      const anc = ancestorChain[i];
      if (anc.id === targetShape.id || seenIds.has(anc.id)) continue;
      const ancActions = collectShapeActions(doc, anc);
      if (ancActions.length > 0) {
        groups.push({
          ownerShapeId: anc.id,
          ownerShapeName: anc.name,
          source: 'ancestor',
          actions: ancActions,
        });
        seenIds.add(anc.id);
        break;
      }
    }
  }

  return groups;
}
