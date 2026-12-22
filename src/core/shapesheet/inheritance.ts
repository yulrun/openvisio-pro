/**
 * Visio ShapeSheet Cell Inheritance Resolver.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Implements the exact Visio inheritance cascade:
 *   1. Local shape cell (unless formula is "Inh" or row has del: true)
 *   2. Master shape cell (via doc.masters[shape.masterId] / masterShapeId)
 *   3. StyleSheet chain (lineStyle / fillStyle / textStyle with cycle guard)
 *   4. Visio Factory Defaults
 */

import type {
  VCell,
  VDocument,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
  VStyleSheet,
} from '@/types/visio';
import {
  VISIO_FACTORY_DOCUMENT_CELLS,
  VISIO_FACTORY_PAGE_CELLS,
  VISIO_FACTORY_SECTION_ROW_DEFAULTS,
  VISIO_FACTORY_SHAPE_CELLS,
} from '@/core/document/factory';

/** Origin tier from which a ShapeSheet cell value was resolved. */
export type CellOrigin = 'local' | 'master' | 'style' | 'default';

/** Visio StyleSheet inheritance category governing a cell. */
export type StyleCategory = 'line' | 'fill' | 'text' | 'none';

/** Resolved ShapeSheet cell with provenance metadata. */
export interface ResolvedCell {
  cell: VCell;
  origin: CellOrigin;
  isLocal: boolean;
  isInherited: boolean;
  sourceId?: number | string;
}

/** Selector for a tabular section row: number matches `row.index`, string matches `row.name`. */
export type RowSelector = string | number | undefined;

/** Merged section view combining master baseline rows with local overrides. */
export interface EffectiveSection {
  key: string;
  section: VSection;
  rows: Array<{ row: VRow; origin: 'local' | 'master' }>;
}

const LINE_STYLE_CELLS = new Set<string>([
  'LineWeight',
  'LineColor',
  'LinePattern',
  'Rounding',
  'BeginArrow',
  'EndArrow',
  'BeginArrowSize',
  'EndArrowSize',
  'LineCap',
  'LineColorTrans',
]);

const FILL_STYLE_CELLS = new Set<string>([
  'FillForegnd',
  'FillBkgnd',
  'FillPattern',
  'FillForegndTrans',
  'FillBkgndTrans',
]);

const TEXT_STYLE_CELLS = new Set<string>([
  'LeftMargin',
  'RightMargin',
  'TopMargin',
  'BottomMargin',
  'VerticalAlign',
  'TextBkgnd',
  'TextBkgndTrans',
  'DefaultTabStop',
]);

type SheetLookupResult =
  | { status: 'found'; cell: VCell }
  | { status: 'inh'; cell: VCell }
  | { status: 'deleted' }
  | { status: 'missing' };

function hasOwn(obj: object, key: string): boolean {
  return Object.prototype.hasOwnProperty.call(obj, key);
}

function isInhFormula(cell: VCell | undefined): boolean {
  return cell?.formula?.trim().toLowerCase() === 'inh';
}

function hasUsableCachedInhValue(cell: VCell | undefined, doc: VDocument): cell is VCell {
  if (!isInhFormula(cell) || !cell) {
    return false;
  }
  const trimmed = (cell.value ?? '').trim();
  if (trimmed === '' || trimmed.toLowerCase() === 'themed') {
    return false;
  }
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return true;
  }
  return doc.metadata.sourceFormat !== 'new';
}

function mergeCachedInhCell(inheritedCell: VCell, localCell: VCell): VCell {
  const merged: VCell = {
    ...inheritedCell,
    value: localCell.value,
    unit: localCell.unit ?? inheritedCell.unit,
  };
  if (localCell.numericValue !== undefined) {
    merged.numericValue = localCell.numericValue;
  } else {
    delete merged.numericValue;
  }
  if (!localCell.err) {
    delete merged.err;
  }
  return merged;
}

function parseSectionKey(sectionKey: string): { baseName: string; index: number | undefined } {
  const match = /^(.+):(\d+)$/.exec(sectionKey);
  if (match) {
    return { baseName: match[1], index: Number(match[2]) };
  }
  return { baseName: sectionKey, index: undefined };
}

function getBaseSectionName(sectionKey: string): string {
  return parseSectionKey(sectionKey).baseName;
}

function getStyleIdForCategory(
  source: Pick<VShape, 'lineStyle' | 'fillStyle' | 'textStyle'> | VStyleSheet | undefined,
  category: StyleCategory,
): number | undefined {
  if (!source) {
    return undefined;
  }
  switch (category) {
    case 'line':
      return source.lineStyle;
    case 'fill':
      return source.fillStyle;
    case 'text':
      return source.textStyle;
    case 'none':
      return undefined;
  }
}

function findShapeByIdRecursive(shapes: VShape[], targetId: number): VShape | undefined {
  for (const candidate of shapes) {
    if (candidate.id === targetId) {
      return candidate;
    }
    if (candidate.shapes.length > 0) {
      const nested = findShapeByIdRecursive(candidate.shapes, targetId);
      if (nested !== undefined) {
        return nested;
      }
    }
  }
  return undefined;
}

function findSection(
  sheet: VShapeSheet,
  sectionKey: string,
): { key: string; section: VSection } | undefined {
  if (hasOwn(sheet.sections, sectionKey)) {
    return { key: sectionKey, section: sheet.sections[sectionKey] };
  }

  const { baseName, index } = parseSectionKey(sectionKey);
  const targetIndex = index ?? 0;

  if (index === undefined) {
    const zeroKey = `${baseName}:0`;
    if (hasOwn(sheet.sections, zeroKey)) {
      return { key: zeroKey, section: sheet.sections[zeroKey] };
    }
  }

  for (const [key, section] of Object.entries(sheet.sections)) {
    if (section.name === baseName && (section.index ?? 0) === targetIndex) {
      return { key, section };
    }
  }

  return undefined;
}

function findRow(section: VSection, rowSelector: Exclude<RowSelector, undefined>): VRow | undefined {
  if (typeof rowSelector === 'number') {
    return section.rows.find((row) => row.index === rowSelector);
  }
  return section.rows.find((row) => row.name === rowSelector);
}

function lookupSheetCell(
  sheet: VShapeSheet,
  cellName: string,
  sectionKey?: string,
  rowSelector?: RowSelector,
): SheetLookupResult {
  if (sectionKey === undefined) {
    if (!hasOwn(sheet.cells, cellName)) {
      return { status: 'missing' };
    }
    const cell = sheet.cells[cellName];
    if (isInhFormula(cell)) {
      return { status: 'inh', cell };
    }
    return { status: 'found', cell };
  }

  const foundSection = findSection(sheet, sectionKey);
  if (!foundSection) {
    return { status: 'missing' };
  }

  if (rowSelector === undefined) {
    if (!hasOwn(foundSection.section.cells, cellName)) {
      return { status: 'missing' };
    }
    const cell = foundSection.section.cells[cellName];
    if (isInhFormula(cell)) {
      return { status: 'inh', cell };
    }
    return { status: 'found', cell };
  }

  const row = findRow(foundSection.section, rowSelector);
  if (!row) {
    return { status: 'missing' };
  }
  if (row.del === true) {
    return { status: 'deleted' };
  }
  if (!hasOwn(row.cells, cellName)) {
    return { status: 'missing' };
  }
  const cell = row.cells[cellName];
  if (isInhFormula(cell)) {
    return { status: 'inh', cell };
  }
  return { status: 'found', cell };
}

function cloneCellMap(cells: Record<string, VCell>): Record<string, VCell> {
  const result: Record<string, VCell> = {};
  for (const [key, cell] of Object.entries(cells)) {
    result[key] = { ...cell };
  }
  return result;
}

function cloneRowData(row: VRow): VRow {
  const cloned: VRow = { cells: cloneCellMap(row.cells) };
  if (row.index !== undefined) {
    cloned.index = row.index;
  }
  if (row.name !== undefined) {
    cloned.name = row.name;
  }
  if (row.type !== undefined) {
    cloned.type = row.type;
  }
  if (row.del !== undefined) {
    cloned.del = row.del;
  }
  return cloned;
}

function rowsMatch(masterRow: VRow, localRow: VRow): boolean {
  if (localRow.name !== undefined && masterRow.name !== undefined) {
    return localRow.name === masterRow.name;
  }
  if (localRow.index !== undefined && masterRow.index !== undefined) {
    return localRow.index === masterRow.index;
  }
  return false;
}

function findMatchingSectionKey(
  sections: Map<string, { section: VSection }>,
  key: string,
  section: VSection,
): string | undefined {
  if (sections.has(key)) {
    return key;
  }
  const targetIndex = section.index ?? 0;
  for (const [existingKey, entry] of sections.entries()) {
    if (entry.section.name === section.name && (entry.section.index ?? 0) === targetIndex) {
      return existingKey;
    }
  }
  return undefined;
}

/**
 * Determine which StyleSheet chain (`line`, `fill`, `text`, or `none`)
 * governs a given ShapeSheet cell name and optional section key.
 */
export function getCellStyleCategory(cellName: string, sectionKey?: string): StyleCategory {
  if (sectionKey !== undefined && sectionKey.length > 0) {
    const baseSection = getBaseSectionName(sectionKey);
    if (baseSection === 'Character' || baseSection === 'Paragraph') {
      return 'text';
    }
    return 'none';
  }

  if (LINE_STYLE_CELLS.has(cellName)) {
    return 'line';
  }

  if (
    FILL_STYLE_CELLS.has(cellName) ||
    cellName.startsWith('Shdw') ||
    cellName.startsWith('ShapeShdw')
  ) {
    return 'fill';
  }

  if (TEXT_STYLE_CELLS.has(cellName) || cellName.startsWith('Txt')) {
    return 'text';
  }

  return 'none';
}

/**
 * Resolve the Master shape referenced by a shape instance via `masterId`
 * and optional `masterShapeId` (searching nested group sub-shapes recursively).
 */
export function findMasterShape(doc: VDocument, shape: VShape): VShape | undefined {
  if (shape.masterId === undefined) {
    return undefined;
  }
  const master = doc.masters[shape.masterId];
  if (!master) {
    return undefined;
  }
  if (shape.masterShapeId !== undefined) {
    return findShapeByIdRecursive(master.shapes, shape.masterShapeId);
  }
  return master.shapes[0];
}

/**
 * Resolve a cell on a shape using the full Visio inheritance cascade:
 *   1. Local cell (skipping `formula === 'Inh'`; `row.del === true` stops inheritance)
 *   2. Master shape cell
 *   3. StyleSheet chain (with cycle protection)
 *   4. Visio factory default cell
 */
export function resolveShapeCell(
  doc: VDocument,
  shape: VShape,
  cellName: string,
  sectionKey?: string,
  rowSelector?: RowSelector,
): ResolvedCell | undefined {
  // 1. Local cell
  const localLookup = lookupSheetCell(shape.sheet, cellName, sectionKey, rowSelector);
  if (localLookup.status === 'deleted') {
    return undefined;
  }
  if (localLookup.status === 'found') {
    return {
      cell: localLookup.cell,
      origin: 'local',
      isLocal: true,
      isInherited: false,
      sourceId: shape.id,
    };
  }
  const cachedInhCell =
    localLookup.status === 'inh' && hasUsableCachedInhValue(localLookup.cell, doc)
      ? localLookup.cell
      : undefined;

  const finalizeInherited = (inherited: ResolvedCell): ResolvedCell => {
    if (!cachedInhCell) {
      return inherited;
    }
    return {
      ...inherited,
      cell: mergeCachedInhCell(inherited.cell, cachedInhCell),
    };
  };

  // 2. Master shape cell
  const master = shape.masterId !== undefined ? doc.masters[shape.masterId] : undefined;
  const masterShape = findMasterShape(doc, shape);
  if (master && masterShape) {
    const masterLookup = lookupSheetCell(masterShape.sheet, cellName, sectionKey, rowSelector);
    if (masterLookup.status === 'deleted') {
      return undefined;
    }
    if (masterLookup.status === 'found') {
      return finalizeInherited({
        cell: masterLookup.cell,
        origin: 'master',
        isLocal: false,
        isInherited: true,
        sourceId: master.id,
      });
    }
  }

  // 3. StyleSheet chain
  const category = getCellStyleCategory(cellName, sectionKey);
  if (category !== 'none') {
    const startStyleId =
      getStyleIdForCategory(shape, category) ?? getStyleIdForCategory(masterShape, category);

    const visited = new Set<number>();
    let currentStyleId = startStyleId;

    while (currentStyleId !== undefined && !visited.has(currentStyleId)) {
      visited.add(currentStyleId);
      const styleSheet = doc.styleSheets[currentStyleId];
      if (!styleSheet) {
        break;
      }

      const styleLookup = lookupSheetCell(styleSheet.sheet, cellName, sectionKey, rowSelector);
      if (styleLookup.status === 'deleted') {
        return undefined;
      }
      if (styleLookup.status === 'found') {
        return finalizeInherited({
          cell: styleLookup.cell,
          origin: 'style',
          isLocal: false,
          isInherited: true,
          sourceId: styleSheet.id,
        });
      }

      currentStyleId = getStyleIdForCategory(styleSheet, category);
    }
  }

  // 4. Factory defaults
  if (sectionKey === undefined) {
    if (hasOwn(VISIO_FACTORY_SHAPE_CELLS, cellName)) {
      return finalizeInherited({
        cell: VISIO_FACTORY_SHAPE_CELLS[cellName],
        origin: 'default',
        isLocal: false,
        isInherited: true,
      });
    }
    return undefined;
  }

  if (rowSelector !== undefined) {
    const baseSection = getBaseSectionName(sectionKey);
    if (hasOwn(VISIO_FACTORY_SECTION_ROW_DEFAULTS, baseSection)) {
      const rowDefaults = VISIO_FACTORY_SECTION_ROW_DEFAULTS[baseSection];
      if (hasOwn(rowDefaults, cellName)) {
        return finalizeInherited({
          cell: rowDefaults[cellName],
          origin: 'default',
          isLocal: false,
          isInherited: true,
        });
      }
    }
  }

  return undefined;
}

/**
 * Resolve a singleton cell on a `VPage` PageSheet (local value or factory default).
 */
export function resolvePageCell(page: VPage, cellName: string): ResolvedCell | undefined {
  if (hasOwn(page.sheet.cells, cellName)) {
    const cell = page.sheet.cells[cellName];
    if (!isInhFormula(cell)) {
      return {
        cell,
        origin: 'local',
        isLocal: true,
        isInherited: false,
        sourceId: page.id,
      };
    }
  }

  if (hasOwn(VISIO_FACTORY_PAGE_CELLS, cellName)) {
    return {
      cell: VISIO_FACTORY_PAGE_CELLS[cellName],
      origin: 'default',
      isLocal: false,
      isInherited: true,
    };
  }

  return undefined;
}

/**
 * Resolve a singleton cell on a `VDocument` DocumentSheet (local value or factory default).
 */
export function resolveDocumentCell(doc: VDocument, cellName: string): ResolvedCell | undefined {
  if (hasOwn(doc.documentSheet.cells, cellName)) {
    const cell = doc.documentSheet.cells[cellName];
    if (!isInhFormula(cell)) {
      return {
        cell,
        origin: 'local',
        isLocal: true,
        isInherited: false,
      };
    }
  }

  if (hasOwn(VISIO_FACTORY_DOCUMENT_CELLS, cellName)) {
    return {
      cell: VISIO_FACTORY_DOCUMENT_CELLS[cellName],
      origin: 'default',
      isLocal: false,
      isInherited: true,
    };
  }

  return undefined;
}

/**
 * Merge a shape's master sections with its local sections.
 * - Master rows form the baseline.
 * - Local rows matching by `name` or `index` overlay non-`Inh` cells onto the master row.
 * - Local rows with `del: true` omit the corresponding master row.
 * - Local-only rows are appended at the end.
 */
export function resolveEffectiveSections(
  doc: VDocument,
  shape: VShape,
): Record<string, EffectiveSection> {
  const masterShape = findMasterShape(doc, shape);
  const sectionPairs = new Map<
    string,
    { key: string; section: VSection; masterSection?: VSection; localSection?: VSection }
  >();

  if (masterShape) {
    for (const [key, section] of Object.entries(masterShape.sheet.sections)) {
      sectionPairs.set(key, { key, section, masterSection: section });
    }
  }

  for (const [key, section] of Object.entries(shape.sheet.sections)) {
    const matchedKey = findMatchingSectionKey(sectionPairs, key, section);
    if (matchedKey !== undefined) {
      const existing = sectionPairs.get(matchedKey)!;
      existing.localSection = section;
      existing.section = section;
    } else {
      sectionPairs.set(key, { key, section, localSection: section });
    }
  }

  const result: Record<string, EffectiveSection> = {};

  for (const [key, pair] of sectionPairs.entries()) {
    const { masterSection, localSection } = pair;
    const baseSection = localSection ?? masterSection!;

    // Merge section-level singleton cells
    const mergedCells: Record<string, VCell> = masterSection
      ? cloneCellMap(masterSection.cells)
      : {};
    if (localSection) {
      for (const [cellName, localCell] of Object.entries(localSection.cells)) {
        if (!isInhFormula(localCell)) {
          mergedCells[cellName] = { ...localCell };
        } else if (hasUsableCachedInhValue(localCell, doc) && hasOwn(mergedCells, cellName)) {
          mergedCells[cellName] = mergeCachedInhCell(mergedCells[cellName], localCell);
        }
      }
    }

    const effectiveRows: Array<{ row: VRow; origin: 'local' | 'master' }> = [];
    const matchedLocalIndices = new Set<number>();

    if (masterSection) {
      for (const masterRow of masterSection.rows) {
        const localIdx = localSection
          ? localSection.rows.findIndex(
              (lr, idx) => !matchedLocalIndices.has(idx) && rowsMatch(masterRow, lr),
            )
          : -1;

        if (localIdx !== -1 && localSection) {
          matchedLocalIndices.add(localIdx);
          const localRow = localSection.rows[localIdx];

          if (localRow.del === true) {
            continue;
          }

          const mergedRowCells = cloneCellMap(masterRow.cells);
          let hasLocalOverride = false;

          for (const [cellName, localCell] of Object.entries(localRow.cells)) {
            if (!isInhFormula(localCell)) {
              mergedRowCells[cellName] = { ...localCell };
              hasLocalOverride = true;
            } else if (
              hasUsableCachedInhValue(localCell, doc) &&
              hasOwn(mergedRowCells, cellName)
            ) {
              mergedRowCells[cellName] = mergeCachedInhCell(mergedRowCells[cellName], localCell);
            }
          }

          if (localRow.type !== undefined && localRow.type !== masterRow.type) {
            hasLocalOverride = true;
          }

          const mergedRow: VRow = { cells: mergedRowCells };
          const rowIndex = localRow.index ?? masterRow.index;
          const rowName = localRow.name ?? masterRow.name;
          const rowType = localRow.type ?? masterRow.type;
          if (rowIndex !== undefined) {
            mergedRow.index = rowIndex;
          }
          if (rowName !== undefined) {
            mergedRow.name = rowName;
          }
          if (rowType !== undefined) {
            mergedRow.type = rowType;
          }

          effectiveRows.push({
            row: mergedRow,
            origin: hasLocalOverride ? 'local' : 'master',
          });
        } else if (masterRow.del !== true) {
          effectiveRows.push({
            row: cloneRowData(masterRow),
            origin: 'master',
          });
        }
      }
    }

    if (localSection) {
      for (let i = 0; i < localSection.rows.length; i++) {
        if (matchedLocalIndices.has(i)) {
          continue;
        }
        const localRow = localSection.rows[i];
        if (localRow.del === true) {
          continue;
        }
        effectiveRows.push({
          row: cloneRowData(localRow),
          origin: 'local',
        });
      }
    }

    const effectiveSectionObj: VSection = {
      name: baseSection.name,
      cells: mergedCells,
      rows: effectiveRows.map((entry) => entry.row),
    };
    const effectiveIndex = localSection?.index ?? masterSection?.index;
    if (effectiveIndex !== undefined) {
      effectiveSectionObj.index = effectiveIndex;
    }

    result[key] = {
      key,
      section: effectiveSectionObj,
      rows: effectiveRows,
    };
  }

  return result;
}
