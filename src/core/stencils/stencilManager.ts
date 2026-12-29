import { isDimensionShape } from '@/core/document/dimensions';
import {
  cloneSheet,
  createCell,
  createDocument,
  createShape,
  getNextShapeId,
} from '@/core/document/factory';
import { readVsd } from '@/core/formats/vsd/chunkParsers';
import { readVsdx } from '@/core/formats/vsdx/reader';
import { writeVsdx } from '@/core/formats/vsdx/writer';
import { getShapeBoundingBoxInPage } from '@/core/geometry/transforms';
import {
  findMasterShape,
  resolveEffectiveSections,
  resolveShapeCell,
} from '@/core/shapesheet/inheritance';
import { createBuiltinStencils } from '@/core/stencils/builtinStencils';
import type {
  VCell,
  VDocument,
  VMaster,
  VPage,
  VSection,
  VShape,
  VShapeSheet,
  VStencil,
} from '@/types/visio';

export interface InstantiateMasterOptions {
  /** Target PinX in Visio page inches (bottom-left Y-up). */
  pinX: number;
  /** Target PinY in Visio page inches (bottom-left Y-up). */
  pinY: number;
  /** Explicit shape ID; defaults to `getNextShapeId(page)`. */
  shapeId?: number;
  /** Optional override text label for the placed shape. */
  text?: string;
}

export interface StencilLoadResult {
  stencil: VStencil;
  warnings: string[];
}

function stripExtension(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '');
}

function isIdentChar(ch: string): boolean {
  const code = ch.charCodeAt(0);
  return (
    (code >= 48 && code <= 57) ||
    (code >= 65 && code <= 90) ||
    (code >= 97 && code <= 122) ||
    code === 95
  );
}

/**
 * Rewrite `Sheet.<oldId>!` formula references using `idMap` (`oldId -> newId`).
 * Matches case-insensitively at identifier boundaries and skips text inside
 * double-quoted string literals (`"...""..."`).
 */
export function rewriteFormulaSheetRefs(
  formula: string,
  idMap: ReadonlyMap<number, number>,
): string {
  if (idMap.size === 0 || formula.length < 8) {
    return formula;
  }
  if (!/sheet\.\d+!/i.test(formula)) {
    return formula;
  }

  let out = '';
  let i = 0;
  let inString = false;
  const len = formula.length;

  while (i < len) {
    const ch = formula[i];
    if (ch === '"') {
      out += ch;
      if (inString && i + 1 < len && formula[i + 1] === '"') {
        out += '"';
        i += 2;
        continue;
      }
      inString = !inString;
      i += 1;
      continue;
    }

    if (!inString && (ch === 'S' || ch === 's') && i + 7 < len) {
      const prev = i > 0 ? formula[i - 1] : '';
      if (
        (prev === '' || !isIdentChar(prev)) &&
        formula.slice(i, i + 6).toLowerCase() === 'sheet.'
      ) {
        let j = i + 6;
        while (j < len && formula[j] >= '0' && formula[j] <= '9') {
          j += 1;
        }
        if (j > i + 6 && j < len && formula[j] === '!') {
          const oldId = Number(formula.slice(i + 6, j));
          const mappedId = idMap.get(oldId);
          if (mappedId !== undefined) {
            out += `${formula.slice(i, i + 6)}${mappedId}!`;
            i = j + 1;
            continue;
          }
        }
      }
    }

    out += ch;
    i += 1;
  }

  return out;
}

/**
 * Rewrite all `Sheet.<oldId>!` formula references in place across a sheet's
 * singleton cells, section singleton cells, and section row cells.
 */
export function rewriteSheetFormulaRefs(
  sheet: VShapeSheet,
  idMap: ReadonlyMap<number, number>,
): void {
  if (idMap.size === 0) return;

  for (const cell of Object.values(sheet.cells)) {
    if (cell.formula) {
      cell.formula = rewriteFormulaSheetRefs(cell.formula, idMap);
    }
  }

  for (const section of Object.values(sheet.sections)) {
    for (const cell of Object.values(section.cells)) {
      if (cell.formula) {
        cell.formula = rewriteFormulaSheetRefs(cell.formula, idMap);
      }
    }
    for (const row of section.rows) {
      for (const cell of Object.values(row.cells)) {
        if (cell.formula) {
          cell.formula = rewriteFormulaSheetRefs(cell.formula, idMap);
        }
      }
    }
  }
}

/**
 * Recursively rewrite all `Sheet.<oldId>!` formula references across `shape`
 * and all nested child shapes using a shared `idMap`.
 */
export function rewriteShapeTreeFormulaRefs(
  shape: VShape,
  idMap: ReadonlyMap<number, number>,
): void {
  if (idMap.size === 0) return;
  rewriteSheetFormulaRefs(shape.sheet, idMap);
  for (const child of shape.shapes) {
    rewriteShapeTreeFormulaRefs(child, idMap);
  }
}

function findExistingMaster(doc: VDocument, master: VMaster): VMaster | undefined {
  const hasMasterUnique = Boolean(master.uniqueId && master.uniqueId.trim() !== '');
  for (const existing of Object.values(doc.masters)) {
    const hasExistingUnique = Boolean(existing.uniqueId && existing.uniqueId.trim() !== '');
    if (hasMasterUnique && hasExistingUnique) {
      if (existing.uniqueId === master.uniqueId) {
        return existing;
      }
    } else if (existing.id === master.id && existing.nameU === master.nameU) {
      return existing;
    }
  }
  return undefined;
}

function allocateMasterId(doc: VDocument, preferredId: number): number {
  if (!Object.prototype.hasOwnProperty.call(doc.masters, preferredId)) {
    return preferredId;
  }
  let maxId = 0;
  for (const key of Object.keys(doc.masters)) {
    const num = Number(key);
    if (Number.isFinite(num) && num > maxId) {
      maxId = num;
    }
  }
  return maxId + 1;
}

function isSimpleNumericFormula(formula: string | undefined): boolean {
  if (!formula) return true;
  return /^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?(?:\s*(?:in|in\.|"))?\s*$/i.test(
    formula,
  );
}

function hasGuardedOrPageFormula(cell: VCell | undefined): boolean {
  if (!cell?.formula) return false;
  return /\bGUARD\s*\(/i.test(cell.formula) || /\bThePage!/i.test(cell.formula);
}

function shiftCoordinateCell(
  doc: VDocument,
  source: VShape,
  target: VShape,
  cellName: string,
  delta: number,
): void {
  const existing = target.sheet.cells[cellName];
  if (existing && existing.formula && !isSimpleNumericFormula(existing.formula)) {
    return;
  }
  const resolved = existing ?? resolveShapeCell(doc, source, cellName)?.cell;
  if (!existing && !resolved) {
    return;
  }
  const baseVal =
    resolved && typeof resolved.numericValue === 'number' && Number.isFinite(resolved.numericValue)
      ? resolved.numericValue
      : Number(resolved?.value ?? 0);
  const nextVal = (Number.isFinite(baseVal) ? baseVal : 0) + delta;
  const nextCell: VCell = {
    name: cellName,
    value: String(nextVal),
    numericValue: nextVal,
    unit: resolved?.unit ?? 'IN',
  };
  if (existing?.formula !== undefined) {
    nextCell.formula = `${nextVal} in`;
  }
  target.sheet.cells[cellName] = nextCell;
}

function cloneMasterShapePreservingIds(source: VShape, masterId: number): VShape {
  return {
    id: source.id,
    name: source.name,
    nameU: source.nameU,
    type: source.type,
    masterId,
    masterShapeId: source.masterShapeId,
    lineStyle: source.lineStyle,
    fillStyle: source.fillStyle,
    textStyle: source.textStyle,
    sheet: cloneSheet(source.sheet),
    text: source.text ? source.text.map((r) => ({ ...r })) : undefined,
    foreignData: source.foreignData ? { ...source.foreignData } : undefined,
    shapes: source.shapes.map((child) => cloneMasterShapePreservingIds(child, masterId)),
  };
}

function cloneShapeWithId(
  source: VShape,
  nextId: () => number,
  masterId: number,
  isRoot: boolean,
  idMap: Map<number, number>,
): VShape {
  const newId = nextId();
  idMap.set(source.id, newId);

  const cloned: VShape = {
    id: newId,
    name: source.name,
    nameU: source.nameU,
    type: source.type,
    masterId,
    masterShapeId: source.id,
    lineStyle: source.lineStyle,
    fillStyle: source.fillStyle,
    textStyle: source.textStyle,
    sheet: cloneSheet(source.sheet),
    text: source.text ? source.text.map((r) => ({ ...r })) : undefined,
    foreignData: source.foreignData ? { ...source.foreignData } : undefined,
    shapes: source.shapes.map((child) => cloneShapeWithId(child, nextId, masterId, false, idMap)),
  };

  if (isRoot) {
    cloned.name = `${source.name}.${cloned.id}`;
    cloned.nameU = `${source.nameU}.${cloned.id}`;
  }
  return cloned;
}

/** Create the default set of built-in Visio Pro stencils. */
export function getDefaultStencils(): VStencil[] {
  return createBuiltinStencils();
}

/** Return true when a stencil master represents a Visio section divider header. */
export function isSectionDividerMaster(master: VMaster): boolean {
  return master.shapes.length === 0;
}

/** Format a section header label using the Visio-compatible dashed style. */
export function formatVisioSectionHeaderName(title: string): string {
  const clean = title
    .replace(/^[-\s]+|[-\s]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  const label = (clean || 'SECTION').toUpperCase();
  return `--------- ${label} ---------`;
}

/** Create a Visio-compatible empty section header master (`MasterType=2`, `shapes: []`). */
export function createSectionHeaderMaster(id: number, title: string): VMaster {
  const formatted = formatVisioSectionHeaderName(title);
  return {
    id,
    name: formatted,
    nameU: formatted,
    masterType: 2,
    prompt: '',
    pageSheet: {
      cells: {
        PageWidth: createCell('PageWidth', 8.5, { unit: 'IN_F' }),
        PageHeight: createCell('PageHeight', 11, { unit: 'IN_F' }),
        PageScale: createCell('PageScale', 1, { unit: 'IN_F' }),
        DrawingScale: createCell('DrawingScale', 1, { unit: 'IN_F' }),
      },
      sections: {},
    },
    shapes: [],
  };
}

/** Search across loaded stencils for masters matching a query string. */
export function searchStencils(
  stencils: readonly VStencil[],
  query: string,
): Array<{ stencil: VStencil; master: VMaster }> {
  const normalized = query.trim().toLowerCase();
  const results: Array<{ stencil: VStencil; master: VMaster }> = [];

  for (const stencil of stencils) {
    for (const master of stencil.masters) {
      if (
        normalized === '' ||
        master.name.toLowerCase().includes(normalized) ||
        master.nameU.toLowerCase().includes(normalized) ||
        (master.prompt?.toLowerCase().includes(normalized) ?? false) ||
        stencil.title.toLowerCase().includes(normalized)
      ) {
        results.push({ stencil, master });
      }
    }
  }

  return results;
}

/**
 * Ensure a master definition exists inside `doc.masters` and instantiate a linked
 * `VShape` positioned at `(pinX, pinY)` in Visio page inches.
 */
export function instantiateMaster(
  doc: VDocument,
  page: VPage,
  master: VMaster,
  options: InstantiateMasterOptions,
): { shape: VShape; masterRegistered: boolean; registeredMaster: VMaster } {
  if (master.shapes.length === 0) {
    throw new Error(`Master "${master.name}" (ID ${master.id}) has no template shape.`);
  }

  let masterRegistered = false;
  let registeredMaster = findExistingMaster(doc, master);

  if (!registeredMaster) {
    const newMasterId = allocateMasterId(doc, master.id);
    registeredMaster = {
      ...master,
      id: newMasterId,
      pageSheet: cloneSheet(master.pageSheet),
      shapes: master.shapes.map((s) => cloneMasterShapePreservingIds(s, newMasterId)),
    };
    doc.masters[newMasterId] = registeredMaster;
    masterRegistered = true;
  }

  let cursor = options.shapeId ?? getNextShapeId(page);
  const allocateId = () => cursor++;
  const idMap = new Map<number, number>();

  const pageScale = page.sheet.cells.PageScale?.numericValue ?? 1;
  const drawingScale = page.sheet.cells.DrawingScale?.numericValue ?? 1;
  const dropScale =
    drawingScale > 0 && Number.isFinite(pageScale / drawingScale)
      ? pageScale / drawingScale
      : 1;

  let shape: VShape;

  if (master.shapes.length > 1) {
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;

    for (const src of registeredMaster.shapes) {
      const box = getShapeBoundingBoxInPage([src], doc);
      if (
        !Number.isFinite(box.x) ||
        !Number.isFinite(box.y) ||
        !Number.isFinite(box.width) ||
        !Number.isFinite(box.height)
      ) {
        continue;
      }
      if (box.x < minX) minX = box.x;
      if (box.y < minY) minY = box.y;
      if (box.x + box.width > maxX) maxX = box.x + box.width;
      if (box.y + box.height > maxY) maxY = box.y + box.height;
    }

    const hasBounds = Number.isFinite(minX) && Number.isFinite(minY) && Number.isFinite(maxX) && Number.isFinite(maxY);
    const bbox = hasBounds
      ? { x: minX, y: minY, width: Math.max(0, maxX - minX), height: Math.max(0, maxY - minY) }
      : { x: 0, y: 0, width: 1, height: 1 };

    const groupId = allocateId();
    const clonedChildren = registeredMaster.shapes.map((src) => {
      const child = cloneShapeWithId(src, allocateId, registeredMaster.id, false, idMap);
      if (hasBounds) {
        shiftCoordinateCell(doc, src, child, 'PinX', -bbox.x);
        shiftCoordinateCell(doc, src, child, 'PinY', -bbox.y);
        shiftCoordinateCell(doc, src, child, 'BeginX', -bbox.x);
        shiftCoordinateCell(doc, src, child, 'BeginY', -bbox.y);
        shiftCoordinateCell(doc, src, child, 'EndX', -bbox.x);
        shiftCoordinateCell(doc, src, child, 'EndY', -bbox.y);
      }
      return child;
    });

    const groupWidth = bbox.width > 0 ? bbox.width : 1;
    const groupHeight = bbox.height > 0 ? bbox.height : 1;

    shape = createShape({
      id: groupId,
      name: `${master.name}.${groupId}`,
      nameU: `${master.nameU || master.name}.${groupId}`,
      type: 'Group',
      pinX: options.pinX,
      pinY: options.pinY,
      width: groupWidth,
      height: groupHeight,
      shapes: clonedChildren,
      sections: {},
    });
    shape.sheet.cells.LocPinX = createCell('LocPinX', groupWidth * 0.5, {
      unit: 'IN',
      formula: 'Width*0.5',
    });
    shape.sheet.cells.LocPinY = createCell('LocPinY', groupHeight * 0.5, {
      unit: 'IN',
      formula: 'Height*0.5',
    });
    shape.sheet.cells.DropOnPageScale = createCell('DropOnPageScale', dropScale, {
      unit: 'NUM',
      formula: String(dropScale),
    });

    rewriteShapeTreeFormulaRefs(shape, idMap);
  } else {
    const baseShape = registeredMaster.shapes[0];
    shape = cloneShapeWithId(baseShape, allocateId, registeredMaster.id, true, idMap);
    shape.masterShapeId = baseShape.id;

    rewriteShapeTreeFormulaRefs(shape, idMap);

    const objTypeCell = shape.sheet.cells.ObjType ?? resolveShapeCell(doc, shape, 'ObjType')?.cell;
    const isConnector = objTypeCell?.numericValue === 2 || objTypeCell?.value === '2';

    if (isConnector || isDimensionShape(shape)) {
      const oldBeginX = shape.sheet.cells.BeginX?.numericValue ?? 0;
      const oldBeginY = shape.sheet.cells.BeginY?.numericValue ?? 0;
      const oldEndX = shape.sheet.cells.EndX?.numericValue ?? oldBeginX + 1.5;
      const oldEndY = shape.sheet.cells.EndY?.numericValue ?? oldBeginY;
      const dx = oldEndX - oldBeginX;
      const dy = oldEndY - oldBeginY;
      const nextBeginX = options.pinX - dx * 0.5;
      const nextBeginY = options.pinY - dy * 0.5;
      const nextEndX = options.pinX + dx * 0.5;
      const nextEndY = options.pinY + dy * 0.5;

      if (!hasGuardedOrPageFormula(shape.sheet.cells.BeginX)) {
        shape.sheet.cells.BeginX = {
          name: 'BeginX',
          value: String(nextBeginX),
          numericValue: nextBeginX,
          unit: 'IN',
          formula: `${nextBeginX} in`,
        };
      }
      if (!hasGuardedOrPageFormula(shape.sheet.cells.BeginY)) {
        shape.sheet.cells.BeginY = {
          name: 'BeginY',
          value: String(nextBeginY),
          numericValue: nextBeginY,
          unit: 'IN',
          formula: `${nextBeginY} in`,
        };
      }
      if (!hasGuardedOrPageFormula(shape.sheet.cells.EndX)) {
        shape.sheet.cells.EndX = {
          name: 'EndX',
          value: String(nextEndX),
          numericValue: nextEndX,
          unit: 'IN',
          formula: `${nextEndX} in`,
        };
      }
      if (!hasGuardedOrPageFormula(shape.sheet.cells.EndY)) {
        shape.sheet.cells.EndY = {
          name: 'EndY',
          value: String(nextEndY),
          numericValue: nextEndY,
          unit: 'IN',
          formula: `${nextEndY} in`,
        };
      }
    }

    shape.sheet.cells.DropOnPageScale = createCell('DropOnPageScale', dropScale, {
      unit: 'NUM',
      formula: String(dropScale),
    });

    if (!hasGuardedOrPageFormula(shape.sheet.cells.PinX)) {
      shape.sheet.cells.PinX = {
        name: 'PinX',
        value: String(options.pinX),
        numericValue: options.pinX,
        unit: 'IN',
        formula: `${options.pinX} in`,
      };
    }
    if (!hasGuardedOrPageFormula(shape.sheet.cells.PinY)) {
      shape.sheet.cells.PinY = {
        name: 'PinY',
        value: String(options.pinY),
        numericValue: options.pinY,
        unit: 'IN',
        formula: `${options.pinY} in`,
      };
    }
  }

  if (options.text !== undefined) {
    shape.text = [{ text: options.text }];
  }

  return { shape, masterRegistered, registeredMaster };
}

/** Load a `.vssx`, `.vssm`, `.vss`, `.vsdx`, or `.vsd` file into a `VStencil`. */
export async function loadStencilFromBytes(
  bytes: Uint8Array,
  fileName: string,
): Promise<StencilLoadResult> {
  const lower = fileName.toLowerCase();
  const isLegacy = lower.endsWith('.vss') || lower.endsWith('.vsd') || lower.endsWith('.vst');

  if (isLegacy) {
    const result = readVsd(bytes, fileName);
    const masters = Object.values(result.document.masters);
    return {
      stencil: {
        id: `custom-${stripExtension(fileName).toLowerCase().replace(/[^a-z0-9]+/g, '-')}`,
        title: result.document.metadata.title || stripExtension(fileName),
        fileName,
        readOnly: true,
        masters,
      },
      warnings: result.warnings,
    };
  }

  const result = await readVsdx(bytes, { fileName, sourceFormat: 'vssx' });
  const masters: VMaster[] = [];
  const seenIds = new Set<number>();
  if (result.document.masterOrder && result.document.masterOrder.length > 0) {
    for (const id of result.document.masterOrder) {
      const m = result.document.masters[id];
      if (m && !seenIds.has(id)) {
        seenIds.add(id);
        masters.push(m);
      }
    }
  }
  for (const m of Object.values(result.document.masters)) {
    if (!seenIds.has(m.id)) {
      seenIds.add(m.id);
      masters.push(m);
    }
  }
  return {
    stencil: {
      id: `custom-${stripExtension(fileName).toLowerCase().replace(/[^a-z0-9]+/g, '-')}`,
      title: result.document.metadata.title || stripExtension(fileName),
      fileName,
      readOnly: false,
      masters,
    },
    warnings: result.warnings,
  };
}

/** Export a `VStencil` as a valid OPC XML `.vssx` binary archive. */
export async function exportStencilToVssx(stencil: VStencil): Promise<Uint8Array> {
  const masters: Record<number, VMaster> = {};
  const masterOrder: number[] = [];
  for (const master of stencil.masters) {
    masters[master.id] = master;
    masterOrder.push(master.id);
  }

  const doc = createDocument({
    title: stencil.title,
    fileName: stencil.fileName.toLowerCase().endsWith('.vssx')
      ? stencil.fileName
      : `${stripExtension(stencil.fileName)}.vssx`,
    sourceFormat: 'vssx',
    masters,
    masterOrder,
    pages: [],
  });

  return writeVsdx(doc, { format: 'vssx', preserveRawArchive: false });
}

export interface ClearMasterLinkingResult {
  doc: VDocument;
  detachedShapes: number;
  clearedMasters: number;
}

function isInhCellFormula(cell: VCell | undefined): boolean {
  return cell?.formula?.trim().toLowerCase() === 'inh';
}

function hasCachedInhValue(cell: VCell | undefined, doc: VDocument): cell is VCell {
  if (!isInhCellFormula(cell) || !cell) {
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

function materializeShapeFromMaster(
  sourceDoc: VDocument,
  shape: VShape,
  idMap: Map<number, number>,
): number {
  let detached = 0;
  const hasMasterLink = shape.masterId !== undefined || shape.masterShapeId !== undefined;
  const masterShape = findMasterShape(sourceDoc, shape);

  if (masterShape) {
    if (masterShape.id !== shape.id && !idMap.has(masterShape.id)) {
      idMap.set(masterShape.id, shape.id);
    }

    if (shape.lineStyle === undefined && masterShape.lineStyle !== undefined) {
      shape.lineStyle = masterShape.lineStyle;
    }
    if (shape.fillStyle === undefined && masterShape.fillStyle !== undefined) {
      shape.fillStyle = masterShape.fillStyle;
    }
    if (shape.textStyle === undefined && masterShape.textStyle !== undefined) {
      shape.textStyle = masterShape.textStyle;
    }

    if ((!shape.text || shape.text.length === 0) && masterShape.text && masterShape.text.length > 0) {
      shape.text = structuredClone(masterShape.text);
    }
    if (!shape.foreignData && masterShape.foreignData) {
      shape.foreignData = structuredClone(masterShape.foreignData);
    }

    for (const [cellName, masterCell] of Object.entries(masterShape.sheet.cells)) {
      const localCell = shape.sheet.cells[cellName];
      if (!localCell) {
        shape.sheet.cells[cellName] = { ...masterCell };
      } else if (isInhCellFormula(localCell)) {
        if (hasCachedInhValue(localCell, sourceDoc)) {
          const merged: VCell = {
            ...masterCell,
            value: localCell.value,
            unit: localCell.unit ?? masterCell.unit,
          };
          if (localCell.numericValue !== undefined) {
            merged.numericValue = localCell.numericValue;
          }
          shape.sheet.cells[cellName] = merged;
        } else {
          shape.sheet.cells[cellName] = { ...masterCell };
        }
      }
    }

    const effectiveSections = resolveEffectiveSections(sourceDoc, shape);
    const nextSections: Record<string, VSection> = {};
    for (const [secKey, eff] of Object.entries(effectiveSections)) {
      nextSections[secKey] = {
        name: eff.section.name,
        ...(eff.section.index !== undefined ? { index: eff.section.index } : {}),
        cells: Object.fromEntries(
          Object.entries(eff.section.cells).map(([k, c]) => [k, { ...c }]),
        ),
        rows: eff.rows.map((entry) => ({
          ...(entry.row.index !== undefined ? { index: entry.row.index } : {}),
          ...(entry.row.name !== undefined ? { name: entry.row.name } : {}),
          ...(entry.row.type !== undefined ? { type: entry.row.type } : {}),
          cells: Object.fromEntries(
            Object.entries(entry.row.cells).map(([k, c]) => [k, { ...c }]),
          ),
        })),
      };
    }
    shape.sheet.sections = nextSections;
  }

  if (hasMasterLink) {
    detached += 1;
    delete shape.masterId;
    delete shape.masterShapeId;
  }

  for (const child of shape.shapes) {
    detached += materializeShapeFromMaster(sourceDoc, child, idMap);
  }

  return detached;
}

/**
 * Materialize all Master-inherited cells, sections, text, and styles onto local shapes
 * across every page, detach `masterId` / `masterShapeId`, and clear `doc.masters`
 * (`visio/masters/masters.xml`).
 */
export function clearDocumentMasterLinking(doc: VDocument): ClearMasterLinkingResult {
  const clearedMasters = Object.keys(doc.masters).length;
  const nextDoc = structuredClone(doc);
  let detachedShapes = 0;

  for (const page of nextDoc.pages) {
    for (const topShape of page.shapes) {
      const idMap = new Map<number, number>();
      detachedShapes += materializeShapeFromMaster(doc, topShape, idMap);
      if (idMap.size > 0) {
        rewriteShapeTreeFormulaRefs(topShape, idMap);
      }
    }
  }

  nextDoc.masters = {};
  delete nextDoc.masterOrder;

  return {
    doc: nextDoc,
    detachedShapes,
    clearedMasters,
  };
}
