/**
 * Reactive Zustand Store bridging the pure TypeScript Visio Core Engine
 * with the React 19 + Fluent UI workbench.
 *
 * Uses immutable CommandStack snapshots (no Immer proxy wrapper) so
 * Uint8Array OPC archives and undo/redo history remain proxy-free and lossless.
 */

import Papa from 'papaparse';
import { create } from 'zustand';
import {
  clearOpenedStencils,
  listOpenedStencils,
  removeOpenedStencil,
  removeOpenedStencilByFileName,
  reopenRememberedStencilHandle,
} from '@/utils/recentStencilsStorage';
import {
  applyBooleanOperation,
  type BooleanOp,
} from '@/core/boolean/shapeOps';
import { getDimensionKind, isDimensionShape } from '@/core/document/dimensions';
import {
  cloneSheet,
  createCell,
  createConnectorShape,
  createDocument,
  createMaster,
  createPage,
  createShape,
  getNextShapeId,
  SHAPE_STYLE_PRESETS,
  VISIO_STANDARD_COLORS,
} from '@/core/document/factory';
import { resolvePaperKindForSize } from '@/core/formats/print/tiling';
import { readVsd } from '@/core/formats/vsd/chunkParsers';
import { readVsdx } from '@/core/formats/vsdx/reader';
import { writeVsdx, type VsdxOutputFormat } from '@/core/formats/vsdx/writer';
import type { GlueTarget, GuideLine, SnapOptions } from '@/core/geometry/snapGlue';
import {
  applyMatrix,
  findShapeChain,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
  type Point2D,
  type Rect2D,
} from '@/core/geometry/transforms';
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
} from '@/core/history/commandStack';
import {
  parseStoredWaypoints,
  serializeStoredWaypoints,
  type RouteStyle,
} from '@/core/routing/connectorRouter';
import {
  evaluateSetAtRefWrite,
  executeShapeAction as runShapeActionCore,
  isGuarded,
  ShapeSheetEvaluator,
} from '@/core/shapesheet/evaluator';
import { findMasterShape, resolveEffectiveSections, resolveShapeCell } from '@/core/shapesheet/inheritance';
import { sanitizeColouring } from '@/core/shapesheet/sanitizeColouring';
import {
  applyCharFormatToShapeRange,
  type CharFormatPatch,
} from '@/core/shapesheet/richText';
import {
  createSheetInfoMaster,
  createSheetTitleMaster,
} from '@/core/stencils/sheetBasicsMasters';
import {
  clearDocumentMasterLinking,
  createSectionHeaderMaster,
  exportStencilToVssx,
  formatVisioSectionHeaderName,
  getDefaultStencils,
  instantiateMaster,
  isSectionDividerMaster,
  loadStencilFromBytes,
  rewriteShapeTreeFormulaRefs,
} from '@/core/stencils/stencilManager';
import {
  detectPageDefaultDimensionUnit,
  detectPageMeasurementSystem,
  type DimensionUnitKey,
} from '@/core/units/drawingScale';
import { SCREEN_DPI } from '@/core/units/units';
import type {
  ActiveTool,
  InspectorTabId,
  RibbonTabId,
  VCell,
  VConnect,
  VDocument,
  VDocumentMetadata,
  VMaster,
  VPage,
  VRow,
  VSection,
  VShape,
  VStencil,
  VTextRun,
  VisioUnit,
} from '@/types/visio';

// ---------------------------------------------------------------------------
// Exported Store Types
// ---------------------------------------------------------------------------

export interface FileLoadLogEntry {
  id: string;
  timestamp: string;
  fileName: string;
  format: string;
  kind: 'drawing' | 'stencil';
  pages: number;
  masters: number;
  shapes: number;
  warningCount: number;
  errorCount: number;
  status: 'ok' | 'warnings' | 'error';
  summary?: string;
}

export interface DiagnosticLogEntry {
  id: string;
  timestamp: string;
  source: 'file' | 'stencil' | 'formula' | 'validation' | 'render';
  severity: 'error' | 'warning' | 'info';
  fileName?: string;
  cellKey?: string;
  message: string;
}

export interface BatchShapeCellPatch {
  shapeId: number;
  cellName: string;
  rawValue: string;
  formula?: string;
  unit?: string;
  sectionKey?: string;
  rowKey?: string | number;
}

export interface TextSelectionRange {
  shapeId: number;
  start: number;
  end: number;
}

const AUTO_SAVE_ENABLED_KEY = 'openvisio.autoSaveEnabled';
const AUTO_SAVE_INTERVAL_KEY = 'openvisio.autoSaveIntervalMinutes';

function readStorage(key: string): string | null {
  if (typeof window === 'undefined' || typeof window.localStorage === 'undefined') {
    return null;
  }
  try {
    return window.localStorage.getItem(key);
  } catch {
    return null;
  }
}

function writeStorage(key: string, value: string): void {
  if (typeof window === 'undefined' || typeof window.localStorage === 'undefined') {
    return;
  }
  try {
    window.localStorage.setItem(key, value);
  } catch {
    // Ignore storage quota or access errors.
  }
}

function loadInitialAutoSaveEnabled(): boolean {
  const raw = readStorage(AUTO_SAVE_ENABLED_KEY);
  if (raw === null) return true;
  return raw !== 'false' && raw !== '0';
}

function loadInitialAutoSaveIntervalMinutes(): number {
  const raw = readStorage(AUTO_SAVE_INTERVAL_KEY);
  if (raw === null) return 5;
  const parsed = Number(raw);
  if (!Number.isFinite(parsed)) return 5;
  return Math.max(1, Math.min(60, Math.round(parsed)));
}

const MAX_ACTIVITY_LOG_ENTRIES = 1500;
let logEntrySequence = 0;

function nextLogId(prefix: string): string {
  logEntrySequence += 1;
  return `${prefix}-${Date.now()}-${logEntrySequence}`;
}

function getFileFormat(fileName: string): string {
  const match = /\.([^.]+)$/.exec(fileName.trim());
  return match ? match[1].toLowerCase() : 'unknown';
}

function appendActivityLog(
  existing: readonly DiagnosticLogEntry[],
  added: readonly DiagnosticLogEntry[],
): DiagnosticLogEntry[] {
  if (added.length === 0) return existing as DiagnosticLogEntry[];
  const combined = existing.length === 0 ? [...added] : [...existing, ...added];
  return combined.length > MAX_ACTIVITY_LOG_ENTRIES
    ? combined.slice(combined.length - MAX_ACTIVITY_LOG_ENTRIES)
    : combined;
}

function collectSheetCellErrors(
  sheet: VShape['sheet'],
  prefix: string,
  out: Array<{ cellKey: string; error: string }>,
): void {
  // Visio leaves REF() sentinels (with cached values) after deleting referenced cells;
  // these are benign and must not be reported as load errors.
  const isBenignRef = (c: { err?: string; formula?: string }): boolean =>
    c.err === '#REF!' && /\bREF\(\s*\)/i.test(c.formula ?? '');
  for (const cell of Object.values(sheet.cells)) {
    if (cell.err && !isBenignRef(cell)) {
      out.push({ cellKey: `${prefix}.${cell.name}`, error: cell.err });
    }
  }
  for (const [sectionKey, section] of Object.entries(sheet.sections)) {
    for (const cell of Object.values(section.cells)) {
      if (cell.err && !isBenignRef(cell)) {
        out.push({ cellKey: `${prefix}.${sectionKey}.${cell.name}`, error: cell.err });
      }
    }
    for (const row of section.rows) {
      const rowId = row.name ?? String(row.index ?? 0);
      for (const cell of Object.values(row.cells)) {
        if (cell.err && !isBenignRef(cell)) {
          out.push({ cellKey: `${prefix}.${sectionKey}[${rowId}].${cell.name}`, error: cell.err });
        }
      }
    }
  }
}

function cloneMetadata(meta: VDocumentMetadata): VDocumentMetadata {
  return {
    ...meta,
    ...(meta.customProperties !== undefined
      ? { customProperties: { ...meta.customProperties } }
      : {}),
  };
}

interface MetadataCommand extends Command<VDocument> {
  readonly kind: 'updateMetadata';
  readonly prevMetadata: VDocumentMetadata;
  readonly nextMetadata: VDocumentMetadata;
  readonly timestamp: number;
}

function createUpdateMetadataCommand(
  prevMetadata: VDocumentMetadata,
  nextMetadata: VDocumentMetadata,
): MetadataCommand {
  const prevSnap = cloneMetadata(prevMetadata);
  const nextSnap = cloneMetadata(nextMetadata);
  const timestamp = Date.now();
  return {
    kind: 'updateMetadata',
    label: 'Update Document Properties',
    prevMetadata: prevSnap,
    nextMetadata: nextSnap,
    timestamp,
    execute(doc: VDocument): VDocument {
      return {
        ...doc,
        metadata: cloneMetadata(nextSnap),
      };
    },
    undo(doc: VDocument): VDocument {
      return {
        ...doc,
        metadata: cloneMetadata(prevSnap),
      };
    },
    canMerge(other: Command<VDocument>): boolean {
      const candidate = other as Partial<MetadataCommand>;
      return (
        candidate.kind === 'updateMetadata' &&
        typeof candidate.timestamp === 'number' &&
        candidate.timestamp - timestamp < 1500
      );
    },
    merge(other: Command<VDocument>): Command<VDocument> {
      const next = other as MetadataCommand;
      return createUpdateMetadataCommand(prevSnap, next.nextMetadata);
    },
  };
}

export type DialogId = 'layers' | 'pageSetup' | 'protection' | 'visualAids';

export interface EditingMasterState {
  stencilId: string;
  masterId: number;
  returnPageId: number;
}

export type TemplateId = 'blank' | 'flowchart' | 'network' | 'floorplan';

export type AlignMode = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom';

export type DistributeMode = 'horizontal' | 'vertical';

export type ReorderMode = 'front' | 'back' | 'forward' | 'backward';

export type TextDirectionMode =
  | 'horizontal'
  | 'rot90'
  | 'rot270'
  | 'rot180'
  | 'stacked'
  | 'followLine'
  | 'custom';

export type ThemePresetId = 'visioBlue' | 'officeTeal' | 'slate' | 'warmAmber';

export interface FormatPainterPayload {
  cells: Record<string, VCell>;
  charCells?: Record<string, VCell>;
  paraCells?: Record<string, VCell>;
}

const FORMAT_PAINTER_CELLS: readonly string[] = [
  'FillForegnd',
  'FillBkgnd',
  'FillPattern',
  'FillForegndTrans',
  'LineColor',
  'LineWeight',
  'LinePattern',
  'Rounding',
  'BeginArrow',
  'EndArrow',
  'BeginArrowSize',
  'EndArrowSize',
  'ShdwPattern',
  'ShdwForegnd',
  'ShapeShdwOffsetX',
  'ShapeShdwOffsetY',
  'ShapeShdwBlur',
  'ShapeShdwType',
  'VerticalAlign',
];

const FORMAT_PAINTER_CHAR_CELLS: readonly string[] = ['Font', 'Color', 'Style', 'Size'];
const FORMAT_PAINTER_PARA_CELLS: readonly string[] = ['HorzAlign'];

export interface ThemePalette {
  id: ThemePresetId;
  label: string;
  primary: string;
  primaryDark: string;
  fillSoft: string;
  accentFill: string;
  accentStroke: string;
  connectorColor: string;
  textColor: string;
}

export const THEME_PRESETS: Record<ThemePresetId, ThemePalette> = {
  visioBlue: {
    id: 'visioBlue',
    label: 'Visio Blue',
    primary: '#2B579A',
    primaryDark: '#1E447E',
    fillSoft: '#E1ECFA',
    accentFill: '#FEF3C7',
    accentStroke: '#B45309',
    connectorColor: '#2B579A',
    textColor: '#1E293B',
  },
  officeTeal: {
    id: 'officeTeal',
    label: 'Office Teal',
    primary: '#0F766E',
    primaryDark: '#115E59',
    fillSoft: '#CCFBF1',
    accentFill: '#E0F2FE',
    accentStroke: '#0369A1',
    connectorColor: '#0F766E',
    textColor: '#0F172A',
  },
  slate: {
    id: 'slate',
    label: 'Architectural Slate',
    primary: '#475569',
    primaryDark: '#334155',
    fillSoft: '#F1F5F9',
    accentFill: '#E2E8F0',
    accentStroke: '#1E293B',
    connectorColor: '#475569',
    textColor: '#0F172A',
  },
  warmAmber: {
    id: 'warmAmber',
    label: 'Warm Amber',
    primary: '#B45309',
    primaryDark: '#92400E',
    fillSoft: '#FEF3C7',
    accentFill: '#FEE2E2',
    accentStroke: '#B91C1C',
    connectorColor: '#9A3412',
    textColor: '#1C1917',
  },
};

export interface CsvImportSummary {
  matched: number;
  updated: number;
  rowsParsed: number;
}

export interface ViewportMetrics {
  viewportWidthPx: number;
  viewportHeightPx: number;
  pageOriginLeftPx: number;
  pageOriginTopPx: number;
  scrollLeftPx: number;
  scrollTopPx: number;
  scrollWidthPx: number;
  scrollHeightPx: number;
}

export interface ScrollRequest {
  left: number;
  top: number;
  nonce: number;
}

type ViewOptionKey =
  | 'showRulers'
  | 'showGrid'
  | 'showGuides'
  | 'showPageBreaks'
  | 'showPageMargins'
  | 'showConnectionPoints'
  | 'showShapeSheet'
  | 'showStencilPane'
  | 'showInspectorPane'
  | 'showRibbon';

type LayerCellKey =
  | 'Name'
  | 'Color'
  | 'Visible'
  | 'Print'
  | 'Active'
  | 'Lock'
  | 'Snap'
  | 'Glue'
  | 'ColorTrans';

const DEFAULT_SNAP_OPTIONS: SnapOptions = {
  snapGrid: true,
  gridSpacing: 0.25,
  snapGuides: true,
  snapConnectionPoints: true,
  snapAlignmentBox: true,
  snapDynamicGuides: true,
  threshold: 0.12,
};

// ---------------------------------------------------------------------------
// Module-Scope Engine Instances
// ---------------------------------------------------------------------------

const INITIAL_DOC_ID = 'doc-1';
let nextDocSessionSeq = 2;
let restoredRememberedStencilsAttempted = false;
const commandStacks = new Map<string, CommandStack<VDocument>>();
let commandStack = new CommandStack<VDocument>({ maxDepth: 100 });
commandStacks.set(INITIAL_DOC_ID, commandStack);

export interface OpenDocumentSession {
  id: string;
  doc: VDocument;
  activePageId: number;
  selectedShapeIds: number[];
  zoom: number;
  panX: number;
  panY: number;
  guidesByPage: Record<number, GuideLine[]>;
  hasUnsavedChanges: boolean;
  legacyUpgradePrompt: boolean;
}
const evaluator = new ShapeSheetEvaluator();
const DEFAULT_STENCILS: VStencil[] = getDefaultStencils();

function syncHistory() {
  return {
    canUndo: commandStack.canUndo,
    canRedo: commandStack.canRedo,
    undoLabel: commandStack.undoLabel,
    redoLabel: commandStack.redoLabel,
  };
}

// ---------------------------------------------------------------------------
// Pure Helpers
// ---------------------------------------------------------------------------

function roundNum(val: number): number {
  const n = Object.is(val, -0) ? 0 : val;
  return Number(n.toFixed(6));
}

function fmtIn(val: number): string {
  return `${roundNum(val)} in`;
}

function fmtRad(val: number): string {
  return `${roundNum(val)} rad`;
}

function getPageById(doc: VDocument, pageId: number): VPage | undefined {
  return doc.pages.find((p) => p.id === pageId);
}

function findShapeRecursive(shapes: readonly VShape[], shapeId: number): VShape | undefined {
  for (const shape of shapes) {
    if (shape.id === shapeId) return shape;
    if (shape.shapes.length > 0) {
      const nested = findShapeRecursive(shape.shapes, shapeId);
      if (nested) return nested;
    }
  }
  return undefined;
}

function findAllShapesRecursive(shapes: readonly VShape[], out: VShape[] = []): VShape[] {
  for (const shape of shapes) {
    out.push(shape);
    if (shape.shapes.length > 0) {
      findAllShapesRecursive(shape.shapes, out);
    }
  }
  return out;
}

function readNumCell(shape: VShape, cellName: string, fallback = 0): number {
  const cell = shape.sheet.cells[cellName];
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const parsed = Number(cell.value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function readBoolCell(doc: VDocument, shape: VShape, cellName: string): boolean {
  const resolved = resolveShapeCell(doc, shape, cellName);
  if (!resolved) return false;
  const val = resolved.cell.numericValue ?? Number(resolved.cell.value);
  if (Number.isFinite(val)) return val !== 0;
  return resolved.cell.value.trim().toLowerCase() === 'true';
}

export interface SelectedConnectionPoint {
  shapeId: number;
  rowIndex: number;
  rowName?: string;
}

function isConnectorShape(shape: VShape): boolean {
  const objType = shape.sheet.cells.ObjType;
  return objType?.numericValue === 2 || objType?.value === '2';
}

function isOneDimensionalShape(shape: VShape): boolean {
  return isConnectorShape(shape) || isDimensionShape(shape);
}

function isParFormula(formula?: string): boolean {
  return Boolean(formula && /^\s*PAR\s*\(/i.test(formula));
}

function snapParametricAxis(
  val: number,
  size: number,
  axisCell: 'Width' | 'Height',
): { value: number; formula: string } {
  if (size > 0.01) {
    if (Math.abs(val) <= 0.005) return { value: 0, formula: `${axisCell}*0` };
    if (Math.abs(val - size * 0.5) <= 0.005) return { value: size * 0.5, formula: `${axisCell}*0.5` };
    if (Math.abs(val - size) <= 0.005) return { value: size, formula: `${axisCell}*1` };
  }
  return { value: val, formula: fmtIn(val) };
}

function getShapeTextString(shape: VShape): string {
  return shape.text?.map((run) => run.text).join('') ?? '';
}

function getLayerIndices(shape: VShape): number[] {
  const raw = shape.sheet.cells.LayerMember?.value?.trim() ?? '';
  if (!raw) return [];
  return raw
    .split(';')
    .map((part) => Number(part.trim()))
    .filter((n) => Number.isInteger(n) && n >= 0);
}

function getNextPageId(doc: VDocument): number {
  return doc.pages.reduce((max, page) => Math.max(max, page.id), -1) + 1;
}

function cloneShapeDeep(shape: VShape): VShape {
  return structuredClone(shape);
}

function remapShapeIdsInner(
  shape: VShape,
  allocateId: () => number,
  idMap: Map<number, number>,
): VShape {
  const nextId = allocateId();
  idMap.set(shape.id, nextId);
  const baseName = shape.name.replace(/\.\d+$/, '') || 'Sheet';
  const baseNameU = shape.nameU.replace(/\.\d+$/, '') || baseName;
  return {
    ...shape,
    id: nextId,
    name: `${baseName}.${nextId}`,
    nameU: `${baseNameU}.${nextId}`,
    sheet: cloneSheet(shape.sheet),
    text: shape.text ? shape.text.map((r) => ({ ...r })) : undefined,
    foreignData: shape.foreignData ? { ...shape.foreignData } : undefined,
    shapes: shape.shapes.map((child) => remapShapeIdsInner(child, allocateId, idMap)),
  };
}

function remapShapeIds(shape: VShape, allocateId: () => number): VShape {
  const idMap = new Map<number, number>();
  const copy = remapShapeIdsInner(shape, allocateId, idMap);
  rewriteShapeTreeFormulaRefs(copy, idMap);
  return copy;
}

function findLocalRowMatch(
  section: VSection | undefined,
  rowKey: string | number,
): VRow | undefined {
  if (!section) return undefined;
  if (typeof rowKey === 'number') {
    return section.rows.find((r) => r.index === rowKey);
  }
  const exact = section.rows.find((r) => r.name === rowKey);
  if (exact) return exact;
  const lower = rowKey.toLowerCase();
  return section.rows.find((r) => r.name !== undefined && r.name.toLowerCase() === lower);
}

function findEffectiveMasterRow(
  doc: VDocument,
  shape: VShape,
  sectionKey: string,
  rowKey: string | number,
): VRow | undefined {
  const effective = resolveEffectiveSections(doc, shape);
  const effSec = effective[sectionKey];
  if (!effSec) return undefined;
  const lower = typeof rowKey === 'string' ? rowKey.toLowerCase() : null;
  const found = effSec.rows.find(({ row }) =>
    typeof rowKey === 'number'
      ? row.index === rowKey
      : row.name === rowKey || (lower !== null && row.name?.toLowerCase() === lower),
  );
  return found?.row;
}

function createCloneMasterRowCommand(
  pageId: number,
  shapeId: number,
  sectionKey: string,
  masterRow: VRow,
  label: string,
): Command<VDocument> {
  let captured = false;
  let prevSection: VSection | undefined;
  const baseName = sectionKey.split(':')[0];
  const indexPart = sectionKey.includes(':') ? Number(sectionKey.split(':')[1]) : undefined;
  const rowSnapshot = structuredClone(masterRow);

  return {
    label,
    execute(d) {
      const pIdx = d.pages.findIndex((p) => p.id === pageId);
      if (pIdx === -1) return d;
      const nextPage = structuredClone(d.pages[pIdx]);
      const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
      if (!targetShape) return d;
      if (!captured) {
        captured = true;
        prevSection = targetShape.sheet.sections[sectionKey]
          ? structuredClone(targetShape.sheet.sections[sectionKey])
          : undefined;
      }
      const sec: VSection = targetShape.sheet.sections[sectionKey] ?? {
        name: baseName,
        ...(indexPart !== undefined && Number.isFinite(indexPart) ? { index: indexPart } : {}),
        cells: {},
        rows: [],
      };
      const matchKey = rowSnapshot.name ?? rowSnapshot.index;
      const alreadyExists =
        matchKey !== undefined ? Boolean(findLocalRowMatch(sec, matchKey)) : false;
      if (!alreadyExists) {
        sec.rows.push(structuredClone(rowSnapshot));
      }
      targetShape.sheet.sections[sectionKey] = sec;
      const pages = d.pages.slice();
      pages[pIdx] = nextPage;
      return { ...d, pages };
    },
    undo(d) {
      const pIdx = d.pages.findIndex((p) => p.id === pageId);
      if (pIdx === -1) return d;
      const nextPage = structuredClone(d.pages[pIdx]);
      const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
      if (!targetShape) return d;
      if (prevSection) {
        targetShape.sheet.sections[sectionKey] = structuredClone(prevSection);
      } else {
        delete targetShape.sheet.sections[sectionKey];
      }
      const pages = d.pages.slice();
      pages[pIdx] = nextPage;
      return { ...d, pages };
    },
  };
}

function parseBatchSectionKey(sectionKey: string): { name: string; index?: number } {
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

function findBatchRowIndex(rows: VRow[], rowKey: string | number): number {
  if (typeof rowKey === 'number') {
    return rows.findIndex((r) => r.index === rowKey);
  }
  const byName = rows.findIndex((r) => r.name === rowKey);
  if (byName !== -1) return byName;
  if (/^\d+$/.test(rowKey)) {
    const numKey = Number(rowKey);
    return rows.findIndex((r) => r.index === numKey);
  }
  return -1;
}

function buildShapeMapRecursive(
  shapes: readonly VShape[],
  out: Map<number, VShape> = new Map(),
): Map<number, VShape> {
  for (const shape of shapes) {
    out.set(shape.id, shape);
    if (shape.shapes.length > 0) {
      buildShapeMapRecursive(shape.shapes, out);
    }
  }
  return out;
}

function evaluatePageCopy(doc: VDocument, pageId: number): { doc: VDocument; errors: string[] } {
  const pageIdx = doc.pages.findIndex((p) => p.id === pageId);
  if (pageIdx === -1) return { doc, errors: [] };

  const clonedPage: VPage = structuredClone(doc.pages[pageIdx]);
  const nextPages = doc.pages.slice();
  nextPages[pageIdx] = clonedPage;
  const nextDoc: VDocument = { ...doc, pages: nextPages };

  const res = evaluator.evaluatePage(nextDoc, clonedPage);
  const errors = [
    ...res.errors.map((e) => `Formula error in ${e.cellKey}: ${e.error}`),
    ...res.cycles.map((c) => `Circular reference detected: ${c.join(' -> ')}`),
  ];
  return { doc: nextDoc, errors };
}

function evaluateAllPagesCopy(nextDoc: VDocument): { doc: VDocument; errors: string[] } {
  const clonedPages = nextDoc.pages.map((p) => structuredClone(p));
  const evaluatedDoc: VDocument = { ...nextDoc, pages: clonedPages };
  const res = evaluator.evaluateDocument(evaluatedDoc);
  const errors = [
    ...res.errors.map((e) => `Formula error in ${e.cellKey}: ${e.error}`),
    ...res.cycles.map((c) => `Circular reference detected: ${c.join(' -> ')}`),
  ];
  return { doc: evaluatedDoc, errors };
}

function createReplacePageShapesCommand(
  pageId: number,
  nextShapes: VShape[],
  nextConnects: VConnect[] | undefined,
  label: string,
): Command<VDocument> {
  let captured = false;
  let prevShapes: VShape[] = [];
  let prevConnects: VConnect[] = [];
  const shapesSnapshot = structuredClone(nextShapes);
  const connectsSnapshot = nextConnects ? structuredClone(nextConnects) : undefined;

  return {
    label,
    timestamp: Date.now(),
    execute(doc: VDocument): VDocument {
      const idx = doc.pages.findIndex((p) => p.id === pageId);
      if (idx === -1) return doc;
      if (!captured) {
        captured = true;
        prevShapes = structuredClone(doc.pages[idx].shapes);
        prevConnects = structuredClone(doc.pages[idx].connects);
      }
      const nextPages = doc.pages.slice();
      nextPages[idx] = {
        ...doc.pages[idx],
        shapes: structuredClone(shapesSnapshot),
        connects: connectsSnapshot ? structuredClone(connectsSnapshot) : doc.pages[idx].connects,
      };
      return { ...doc, pages: nextPages };
    },
    undo(doc: VDocument): VDocument {
      const idx = doc.pages.findIndex((p) => p.id === pageId);
      if (idx === -1) return doc;
      const nextPages = doc.pages.slice();
      nextPages[idx] = {
        ...doc.pages[idx],
        shapes: structuredClone(prevShapes),
        connects: structuredClone(prevConnects),
      };
      return { ...doc, pages: nextPages };
    },
  };
}

function createReplaceMasterCommand(
  doc: VDocument,
  master: VMaster,
): VDocument {
  return {
    ...doc,
    masters: {
      ...doc.masters,
      [master.id]: structuredClone(master),
    },
  };
}

function ensureConnectorTransformFormulas(shape: VShape): void {
  shape.sheet.cells.PinX = createCell('PinX', readNumCell(shape, 'PinX', 0), {
    unit: 'IN',
    formula: '(BeginX+EndX)*0.5',
  });
  shape.sheet.cells.PinY = createCell('PinY', readNumCell(shape, 'PinY', 0), {
    unit: 'IN',
    formula: '(BeginY+EndY)*0.5',
  });
  shape.sheet.cells.Width = createCell('Width', readNumCell(shape, 'Width', 0), {
    unit: 'IN',
    formula: 'SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)',
  });
  shape.sheet.cells.Height = createCell('Height', 0, {
    unit: 'IN',
    formula: '0 in',
  });
  shape.sheet.cells.LocPinX = createCell('LocPinX', readNumCell(shape, 'Width', 0) * 0.5, {
    unit: 'IN',
    formula: 'Width*0.5',
  });
  shape.sheet.cells.LocPinY = createCell('LocPinY', 0, {
    unit: 'IN',
    formula: 'Height*0.5',
  });
  shape.sheet.cells.Angle = createCell('Angle', readNumCell(shape, 'Angle', 0), {
    unit: 'RAD',
    formula: 'ATAN2(EndY-BeginY,EndX-BeginX)',
  });
}

function findMasterByName(nameU: string): VMaster | undefined {
  for (const stencil of DEFAULT_STENCILS) {
    const found = stencil.masters.find((m) => m.nameU === nameU || m.name === nameU);
    if (found) return found;
  }
  return undefined;
}

function buildGluedConnector(
  id: number,
  fromShape: VShape,
  fromConnIdx: number,
  toShape: VShape,
  toConnIdx: number,
  color: string,
  routeStyle = 16,
  text?: string,
): { connector: VShape; connects: VConnect[] } {
  const fromX = fromShape.sheet.cells.PinX?.numericValue ?? 0;
  const fromY = fromShape.sheet.cells.PinY?.numericValue ?? 0;
  const toX = toShape.sheet.cells.PinX?.numericValue ?? 0;
  const toY = toShape.sheet.cells.PinY?.numericValue ?? 0;

  const connector = createConnectorShape({
    id,
    name: `Dynamic connector.${id}`,
    beginX: fromX,
    beginY: fromY,
    endX: toX,
    endY: toY,
    lineColor: color,
    lineWeightPt: 1,
    endArrow: 4,
    routeStyle,
    text,
  });

  const beginFormula = `PAR(PNT(Sheet.${fromShape.id}!Connections.X${fromConnIdx},Sheet.${fromShape.id}!Connections.Y${fromConnIdx}))`;
  const endFormula = `PAR(PNT(Sheet.${toShape.id}!Connections.X${toConnIdx},Sheet.${toShape.id}!Connections.Y${toConnIdx}))`;

  connector.sheet.cells.BeginX = createCell('BeginX', fromX, { unit: 'IN', formula: beginFormula });
  connector.sheet.cells.BeginY = createCell('BeginY', fromY, { unit: 'IN', formula: beginFormula });
  connector.sheet.cells.EndX = createCell('EndX', toX, { unit: 'IN', formula: endFormula });
  connector.sheet.cells.EndY = createCell('EndY', toY, { unit: 'IN', formula: endFormula });
  ensureConnectorTransformFormulas(connector);

  return {
    connector,
    connects: [
      {
        fromSheet: id,
        fromCell: 'BeginX',
        fromPart: 9,
        toSheet: fromShape.id,
        toCell: `Connections.X${fromConnIdx}`,
        toPart: 100 + fromConnIdx,
      },
      {
        fromSheet: id,
        fromCell: 'EndX',
        fromPart: 12,
        toSheet: toShape.id,
        toCell: `Connections.X${toConnIdx}`,
        toPart: 100 + toConnIdx,
      },
    ],
  };
}

function setPropertyRowOnShape(
  shape: VShape,
  name: string,
  label: string,
  typeCode: number,
  value: string,
  format?: string,
  prompt?: string,
): void {
  const existing = shape.sheet.sections.Property ?? {
    name: 'Property',
    cells: {},
    rows: [],
  };
  const rowIdx = existing.rows.findIndex((r) => r.name === name);
  const cells: Record<string, VCell> = {
    Label: createCell('Label', label, { unit: 'STR' }),
    Type: createCell('Type', typeCode, { unit: 'NUM' }),
    Value: createCell('Value', value, {
      unit: typeCode === 2 ? 'NUM' : typeCode === 7 ? 'CY' : 'STR',
    }),
    ...(format !== undefined ? { Format: createCell('Format', format, { unit: 'STR' }) } : {}),
    ...(prompt !== undefined ? { Prompt: createCell('Prompt', prompt, { unit: 'STR' }) } : {}),
  };

  if (rowIdx >= 0) {
    existing.rows[rowIdx] = {
      ...existing.rows[rowIdx],
      cells: { ...existing.rows[rowIdx].cells, ...cells },
    };
  } else {
    existing.rows.push({
      index: existing.rows.length + 1,
      name,
      type: 'Row',
      cells,
    });
  }
  shape.sheet.sections.Property = existing;
}

function createTemplateConnectionPoints(w: number, h: number): VSection {
  const mkPt = (
    index: number,
    name: string,
    fx: number,
    fy: number,
    dirX: number,
    dirY: number,
  ): VRow => ({
    index,
    name,
    type: 'Row',
    cells: {
      X: createCell('X', roundNum(fx * w), { unit: 'IN', formula: `Width*${fx}` }),
      Y: createCell('Y', roundNum(fy * h), { unit: 'IN', formula: `Height*${fy}` }),
      DirX: createCell('DirX', dirX, { unit: 'NUM' }),
      DirY: createCell('DirY', dirY, { unit: 'NUM' }),
      Type: createCell('Type', 0, { unit: 'NUM' }),
      AutoGen: createCell('AutoGen', 0, { unit: 'BOOL' }),
    },
  });
  return {
    name: 'Connection',
    cells: {},
    rows: [
      mkPt(1, 'Top', 0.5, 1, 0, 1),
      mkPt(2, 'Bottom', 0.5, 0, 0, -1),
      mkPt(3, 'Left', 0, 0.5, -1, 0),
      mkPt(4, 'Right', 1, 0.5, 1, 0),
    ],
  };
}

function createTemplateFallbackSections(nameU: string, w: number, h: number): Record<string, VSection> {
  const sections: Record<string, VSection> = {
    Connection: createTemplateConnectionPoints(w, h),
  };
  if (nameU === 'Decision') {
    sections['Geometry:0'] = {
      name: 'Geometry',
      index: 0,
      cells: {
        NoFill: createCell('NoFill', 0, { unit: 'BOOL' }),
        NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
        NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
        NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
      },
      rows: [
        { index: 1, type: 'MoveTo', cells: { X: createCell('X', w * 0.5, { unit: 'IN', formula: 'Width*0.5' }), Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }) } },
        { index: 2, type: 'LineTo', cells: { X: createCell('X', w, { unit: 'IN', formula: 'Width*1' }), Y: createCell('Y', h * 0.5, { unit: 'IN', formula: 'Height*0.5' }) } },
        { index: 3, type: 'LineTo', cells: { X: createCell('X', w * 0.5, { unit: 'IN', formula: 'Width*0.5' }), Y: createCell('Y', h, { unit: 'IN', formula: 'Height*1' }) } },
        { index: 4, type: 'LineTo', cells: { X: createCell('X', 0, { unit: 'IN', formula: 'Width*0' }), Y: createCell('Y', h * 0.5, { unit: 'IN', formula: 'Height*0.5' }) } },
        { index: 5, type: 'LineTo', cells: { X: createCell('X', w * 0.5, { unit: 'IN', formula: 'Width*0.5' }), Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }) } },
      ],
    };
  }
  return sections;
}

function placeTemplateMaster(
  doc: VDocument,
  page: VPage,
  masterNameU: string,
  pinX: number,
  pinY: number,
  text: string,
  fallbackSize?: { width: number; height: number; fill: string; line: string },
): VShape {
  const master = findMasterByName(masterNameU);
  if (master) {
    const { shape } = instantiateMaster(doc, page, master, {
      pinX,
      pinY,
      text,
    });
    page.shapes.push(shape);
    return shape;
  }

  const id = getNextShapeId(page);
  const w = fallbackSize?.width ?? 1.5;
  const h = fallbackSize?.height ?? 0.75;
  const defaultFill =
    masterNameU === 'Start/End'
      ? '#DCFCE7'
      : masterNameU === 'Decision'
        ? '#FEF3C7'
        : masterNameU === 'Firewall'
          ? '#FEE2E2'
          : masterNameU === 'Cloud Node'
            ? '#E0F2FE'
            : masterNameU === 'Database Server'
              ? '#E6F5F3'
              : '#E8F1FA';
  const defaultLine =
    masterNameU === 'Start/End'
      ? '#15803D'
      : masterNameU === 'Decision'
        ? '#B45309'
        : masterNameU === 'Firewall'
          ? '#B91C1C'
          : masterNameU === 'Cloud Node'
            ? '#0369A1'
            : masterNameU === 'Database Server'
              ? '#0F766E'
              : '#2B579A';
  const geometry =
    masterNameU === 'Router'
      ? 'ellipse'
      : masterNameU === 'Decision'
        ? 'none'
        : 'rect';
  const shape = createShape({
    id,
    name: `${masterNameU}.${id}`,
    pinX,
    pinY,
    width: w,
    height: h,
    fillForegnd: fallbackSize?.fill ?? defaultFill,
    lineColor: fallbackSize?.line ?? defaultLine,
    geometry,
    cells:
      masterNameU === 'Start/End'
        ? { Rounding: createCell('Rounding', h * 0.45, { unit: 'IN', formula: 'Height*0.45' }) }
        : undefined,
    sections: createTemplateFallbackSections(masterNameU, w, h),
    text,
  });
  page.shapes.push(shape);
  return shape;
}

function createFlowchartDocument(): { doc: VDocument; selectedIds: number[] } {
  const page = createPage({ id: 0, name: 'Page-1', width: 8.5, height: 11 });
  const doc = createDocument({
    title: 'Drawing1',
    fileName: 'Drawing1.vsdx',
    pages: [page],
  });

  const startShape = placeTemplateMaster(doc, page, 'Start/End', 4.25, 8.75, 'Start');
  const processShape = placeTemplateMaster(doc, page, 'Process', 4.25, 6.75, 'Process Step 1');
  processShape.sheet.cells.Width = createCell('Width', 2.0, { unit: 'IN', formula: '2 in' });
  processShape.sheet.cells.Height = createCell('Height', 1.0, { unit: 'IN', formula: '1 in' });
  // Replace master's blank ProcessOwner row with starter Owner row to avoid duplicate labels.
  const procPropRows = processShape.sheet.sections.Property?.rows;
  if (procPropRows) {
    processShape.sheet.sections.Property.rows = procPropRows.filter(
      (r) => r.name !== 'ProcessOwner',
    );
  }
  setPropertyRowOnShape(processShape, 'Owner', 'Process Owner', 0, 'Engineering');
  setPropertyRowOnShape(
    processShape,
    'Status',
    'Status',
    1,
    'In Progress',
    'Not Started;In Progress;Complete;On Hold',
  );
  setPropertyRowOnShape(processShape, 'Duration', 'Duration', 6, '2 ed.');
  setPropertyRowOnShape(processShape, 'Department', 'Department', 0, 'Platform');
  setPropertyRowOnShape(processShape, 'Cost', 'Estimated Cost', 7, '12500');

  const decisionShape = placeTemplateMaster(doc, page, 'Decision', 4.25, 4.25, 'Approved?');
  setPropertyRowOnShape(decisionShape, 'Owner', 'Reviewer', 0, 'Architecture');

  const c1 = buildGluedConnector(
    getNextShapeId(page),
    startShape,
    2,
    processShape,
    1,
    THEME_PRESETS.visioBlue.connectorColor,
  );
  page.shapes.push(c1.connector);
  page.connects.push(...c1.connects);

  const c2 = buildGluedConnector(
    getNextShapeId(page),
    processShape,
    2,
    decisionShape,
    1,
    THEME_PRESETS.visioBlue.connectorColor,
  );
  page.shapes.push(c2.connector);
  page.connects.push(...c2.connects);

  evaluator.evaluateDocument(doc);
  return { doc, selectedIds: [processShape.id] };
}

function createNetworkDocument(): { doc: VDocument; selectedIds: number[] } {
  const page = createPage({ id: 0, name: 'Network Topology', width: 11, height: 8.5 });
  const doc = createDocument({
    title: 'NetworkDiagram1',
    fileName: 'NetworkDiagram1.vsdx',
    pages: [page],
  });

  const cloud = placeTemplateMaster(doc, page, 'Cloud Node', 5.5, 6.75, 'Internet / WAN');
  const firewall = placeTemplateMaster(doc, page, 'Firewall', 5.5, 5.0, 'Edge Firewall');
  const router = placeTemplateMaster(doc, page, 'Router', 5.5, 3.35, 'Core Router');
  const db = placeTemplateMaster(doc, page, 'Database Server', 2.75, 1.75, 'Primary DB');
  const rack = placeTemplateMaster(doc, page, 'Server Rack', 5.5, 1.75, 'App Cluster');
  const workstation = placeTemplateMaster(doc, page, 'Workstation', 8.25, 1.75, 'Admin Console');

  setPropertyRowOnShape(firewall, 'IPAddress', 'IP Address', 0, '10.0.0.1');
  setPropertyRowOnShape(router, 'IPAddress', 'IP Address', 0, '10.0.1.1');
  setPropertyRowOnShape(db, 'IPAddress', 'IP Address', 0, '10.0.2.10');

  const links: Array<[VShape, number, VShape, number]> = [
    [cloud, 2, firewall, 1],
    [firewall, 2, router, 1],
    [router, 3, db, 1],
    [router, 2, rack, 1],
    [router, 4, workstation, 1],
  ];

  for (const [from, fc, to, tc] of links) {
    const built = buildGluedConnector(
      getNextShapeId(page),
      from,
      fc,
      to,
      tc,
      THEME_PRESETS.visioBlue.connectorColor,
    );
    page.shapes.push(built.connector);
    page.connects.push(...built.connects);
  }

  evaluator.evaluateDocument(doc);
  return { doc, selectedIds: [firewall.id] };
}

function createFloorplanDocument(): { doc: VDocument; selectedIds: number[] } {
  const page = createPage({ id: 0, name: 'Floor Plan', width: 11, height: 8.5 });
  page.sheet.cells.DrawingScale = createCell('DrawingScale', 12, { unit: 'FT', formula: '1 ft' });
  page.sheet.cells.PageScale = createCell('PageScale', 0.25, { unit: 'IN', formula: '0.25 in' });

  const doc = createDocument({
    title: 'OfficeFloorPlan',
    fileName: 'OfficeFloorPlan.vsdx',
    pages: [page],
  });

  const outerShell = createShape({
    id: getNextShapeId(page),
    name: 'Exterior Shell',
    pinX: 5.5,
    pinY: 4.25,
    width: 8.5,
    height: 6.0,
    fillForegnd: '#F8FAFC',
    lineColor: '#334155',
    lineWeightPt: 2.25,
  });
  page.shapes.push(outerShell);

  const conference = createShape({
    id: getNextShapeId(page),
    name: 'Conference Room',
    pinX: 3.1,
    pinY: 5.5,
    width: 3.4,
    height: 3.1,
    fillForegnd: '#E1ECFA',
    lineColor: '#2B579A',
    lineWeightPt: 1.25,
    text: 'Conference Room\n16 x 14 ft',
  });
  setPropertyRowOnShape(conference, 'Capacity', 'Capacity', 2, '12');
  page.shapes.push(conference);

  const engineering = createShape({
    id: getNextShapeId(page),
    name: 'Engineering Bay',
    pinX: 7.25,
    pinY: 5.5,
    width: 4.6,
    height: 3.1,
    fillForegnd: '#F1F5F9',
    lineColor: '#475569',
    lineWeightPt: 1.25,
    text: 'Engineering Bay\n24 x 14 ft',
  });
  setPropertyRowOnShape(engineering, 'Capacity', 'Seats', 2, '18');
  page.shapes.push(engineering);

  const reception = createShape({
    id: getNextShapeId(page),
    name: 'Reception & Lobby',
    pinX: 5.5,
    pinY: 2.6,
    width: 8.1,
    height: 2.3,
    fillForegnd: '#FEF3C7',
    lineColor: '#B45309',
    lineWeightPt: 1.25,
    text: 'Reception & Lobby',
  });
  page.shapes.push(reception);

  evaluator.evaluateDocument(doc);
  return { doc, selectedIds: [conference.id] };
}

function createTemplateDocument(template: TemplateId): { doc: VDocument; selectedIds: number[] } {
  switch (template) {
    case 'blank': {
      const page = createPage({
        id: 0,
        name: 'Page-1',
        width: 17,
        height: 11,
      });
      page.sheet.cells.PaperKind = createCell(
        'PaperKind',
        resolvePaperKindForSize('tabloid', 'landscape'),
        { unit: 'NUM' },
      );
      page.sheet.cells.PrintPageOrientation = createCell('PrintPageOrientation', 2, {
        unit: 'NUM',
      });
      page.sheet.cells.DrawingSizeType = createCell('DrawingSizeType', 2, { unit: 'NUM' });
      page.sheet.cells.DrawingResizeType = createCell('DrawingResizeType', 2, { unit: 'NUM' });
      page.sheet.cells.PageLeftMargin = createCell('PageLeftMargin', 0.25, {
        unit: 'IN',
        formula: '0.25 in',
      });
      page.sheet.cells.PageRightMargin = createCell('PageRightMargin', 0.25, {
        unit: 'IN',
        formula: '0.25 in',
      });
      page.sheet.cells.PageTopMargin = createCell('PageTopMargin', 0.25, {
        unit: 'IN',
        formula: '0.25 in',
      });
      page.sheet.cells.PageBottomMargin = createCell('PageBottomMargin', 0.25, {
        unit: 'IN',
        formula: '0.25 in',
      });
      page.sheet.cells.PrintFitOnPages = createCell('PrintFitOnPages', 1, { unit: 'BOOL' });
      page.sheet.cells.PrintPagesAcross = createCell('PrintPagesAcross', 1, { unit: 'NUM' });
      page.sheet.cells.PrintPagesDown = createCell('PrintPagesDown', 1, { unit: 'NUM' });
      const doc = createDocument({
        category: 'SITE NAME',
        title: 'SHEET NAME',
        subject: 'FIG 0-00',
        fileName: 'Drawing1.vsdx',
        pages: [page],
      });
      const titleMaster = createSheetTitleMaster();
      const infoMaster = createSheetInfoMaster();
      const { shape: titleShape } = instantiateMaster(doc, page, titleMaster, {
        pinX: 8.5,
        pinY: 5.5,
      });
      page.shapes.push(titleShape);
      const { shape: infoShape } = instantiateMaster(doc, page, infoMaster, {
        pinX: 8.5,
        pinY: 5.5,
      });
      page.shapes.push(infoShape);
      evaluator.evaluateDocument(doc);
      return { doc, selectedIds: [] };
    }
    case 'network':
      return createNetworkDocument();
    case 'floorplan':
      return createFloorplanDocument();
    case 'flowchart':
    default:
      return createFlowchartDocument();
  }
}

export function createStarterDocument(): VDocument {
  return createTemplateDocument('blank').doc;
}

const initialStarter = createTemplateDocument('blank');

// ---------------------------------------------------------------------------
// Store State & Actions Interface
// ---------------------------------------------------------------------------

export interface PageDocumentSetupPatch {
  pageWidthIn?: number;
  pageHeightIn?: number;
  paperKind?: number;
  orientation?: 1 | 2;
  drawingSizeType?: number;
  drawingResizeType?: number;
  pageScaleIn?: number;
  pageScaleFormula?: string;
  pageScaleUnit?: VisioUnit;
  drawingScaleIn?: number;
  drawingScaleFormula?: string;
  drawingScaleUnit?: VisioUnit;
  drawingScaleType?: number;
  syncDimensionUnits?: DimensionUnitKey;
}

export interface EditorState {
  // Core Document & Selection
  hasOpenDocument: boolean;
  openDocuments: OpenDocumentSession[];
  activeDocumentId: string;
  pendingCloseDocumentId: string | null;
  doc: VDocument;
  activePageId: number;
  selectedShapeIds: number[];
  selectedConnectionPoint: SelectedConnectionPoint | null;
  editingTextShapeId: number | null;
  activeTextSelection: TextSelectionRange | null;
  editingMaster: EditingMasterState | null;

  // Auto-Save & Dirty State
  autoSaveEnabled: boolean;
  autoSaveIntervalMinutes: number;
  lastAutoSavedAt: string | null;
  hasUnsavedChanges: boolean;

  // History
  canUndo: boolean;
  canRedo: boolean;
  undoLabel: string | null;
  redoLabel: string | null;

  // Feedback & Diagnostics
  diagnostics: string[];
  fileLoadLog: FileLoadLogEntry[];
  activityLog: DiagnosticLogEntry[];
  statusMessage: string | null;
  legacyUpgradePrompt: boolean;

  // UI & Navigation
  activeTool: ActiveTool;
  activeRibbonTab: RibbonTabId;
  activeInspectorTab: InspectorTabId;
  showBackstage: boolean;
  showRulers: boolean;
  showGrid: boolean;
  scaleGridWithDrawing: boolean;
  showGuides: boolean;
  showPageBreaks: boolean;
  showPageMargins: boolean;
  showConnectionPoints: boolean;
  showShapeSheet: boolean;
  showStencilPane: boolean;
  showInspectorPane: boolean;
  showRibbon: boolean;
  showLayersDialog: boolean;
  showPageSetupDialog: boolean;
  showProtectionDialog: boolean;
  showVisualAidsDialog: boolean;

  // Viewport & Guides
  zoom: number;
  panX: number;
  panY: number;
  viewportMetrics: ViewportMetrics;
  scrollRequest: ScrollRequest | null;
  snapOptions: SnapOptions;
  connectorStyle: RouteStyle;
  guidesByPage: Record<number, GuideLine[]>;
  stencils: VStencil[];
  themeId: ThemePresetId;
  clipboard: VShape[];
  formatPainterStyle: FormatPainterPayload | null;

  // History Actions
  undo: () => void;
  redo: () => void;
  beginTransaction: (label: string) => void;
  commitTransaction: () => void;
  rollbackTransaction: () => void;

  // UI / Navigation Actions
  setActiveTool: (tool: ActiveTool) => void;
  setActiveRibbonTab: (tab: RibbonTabId) => void;
  setActiveInspectorTab: (tab: InspectorTabId) => void;
  setShowBackstage: (open: boolean) => void;
  setDialogOpen: (dialog: DialogId, open: boolean) => void;
  selectShapes: (ids: number[]) => void;
  selectAllShapes: () => void;
  clearSelection: () => void;
  setEditingTextShapeId: (id: number | null) => void;
  setActiveTextSelection: (sel: TextSelectionRange | null) => void;
  setAutoSaveEnabled: (enabled: boolean) => void;
  setAutoSaveIntervalMinutes: (minutes: number) => void;
  markDocumentSaved: (isAutoSave?: boolean) => void;
  toggleViewOption: (key: ViewOptionKey) => void;
  setScaleGridWithDrawing: (enabled: boolean) => void;
  setZoom: (zoom: number) => void;
  setPan: (x: number, y: number) => void;
  syncViewportScroll: (metrics: Partial<ViewportMetrics>) => void;
  requestViewportScroll: (left: number, top: number) => void;
  fitPageToViewport: (viewportW?: number, viewportH?: number) => void;
  updateSnapOptions: (patch: Partial<SnapOptions>) => void;
  setConnectorStyle: (style: RouteStyle) => void;
  clearDiagnostics: () => void;
  clearActivityLog: () => void;
  clearFileLoadLog: () => void;
  formatLogsReport: () => string;
  updateDocumentMetadata: (patch: Partial<VDocumentMetadata>) => void;
  setStatusMessage: (msg: string | null) => void;
  dismissLegacyUpgradePrompt: () => void;

  // Page Actions
  setActivePage: (pageId: number) => void;
  addPage: (options?: { name?: string; isBackground?: boolean }) => void;
  deletePage: (pageId: number) => void;
  renamePage: (pageId: number, name: string) => void;
  setPageBackground: (pageId: number, backPageId?: number) => void;
  updatePageCell: (pageId: number, cellName: string, rawValue: string, formula?: string) => void;
  updatePageDocumentSetup: (pageId: number, patch: PageDocumentSetupPatch) => void;

  // Shape Actions
  addShape: (shape: VShape, parentGroupId?: number) => void;
  dropMaster: (master: VMaster, pinX: number, pinY: number) => VShape | null;
  deleteSelectedShapes: () => void;
  duplicateSelectedShapes: (options?: { offsetX?: number; offsetY?: number }) => number[];
  copySelectedShapes: () => void;
  cutSelectedShapes: () => void;
  pasteShapes: (atPoint?: Point2D) => void;
  startFormatPainter: () => void;
  applyFormatPainterToShape: (targetShapeId: number) => void;
  cancelFormatPainter: () => void;
  reverseSelectedConnectors: () => void;
  insertImageShape: (dataUrl: string, widthIn: number, heightIn: number, name?: string) => void;
  moveSelectedShapes: (dx: number, dy: number, options?: { mergeKey?: string }) => void;
  resizeShape: (
    shapeId: number,
    patch: { pinX?: number; pinY?: number; width?: number; height?: number },
    options?: { mergeKey?: string },
  ) => void;
  rotateShape: (shapeId: number, angleRad: number, options?: { mergeKey?: string }) => void;
  updateConnectorEndpoint: (
    shapeId: number,
    endpoint: 'begin' | 'end',
    point: Point2D,
    glue?: GlueTarget | null,
    options?: { mergeKey?: string },
  ) => void;
  updateConnectorWaypoints: (
    shapeId: number,
    waypoints: readonly Point2D[],
    options?: { mergeKey?: string },
  ) => void;
  resetConnectorRoute: (shapeId: number) => void;
  resetConnectorTextPosition: (shapeId: number) => void;
  updateShapeCell: (
    shapeId: number,
    cellName: string,
    rawValue: string,
    options?: {
      formula?: string;
      unit?: string;
      sectionKey?: string;
      rowKey?: string | number;
      mergeKey?: string;
    },
  ) => void;
  batchUpdateShapeCells: (label: string, patches: readonly BatchShapeCellPatch[]) => void;
  updateSelectedCell: (cellName: string, rawValue: string, formula?: string) => void;
  executeShapeAction: (shapeId: number, actionRowKey: string | number) => void;
  updateUserCell: (shapeId: number, rowName: string, rawValue: string) => void;
  updateShapeText: (shapeId: number, text: string) => void;
  updateShapeRichText: (shapeId: number, runs: VTextRun[]) => void;
  formatShapeTextRange: (
    shapeId: number,
    start: number,
    end: number,
    patch: CharFormatPatch,
  ) => void;
  setSelectedTextDirection: (mode: TextDirectionMode, customDeg?: number) => void;
  setSelectedTextBackground: (color: string | null, transparencyPct?: number) => void;
  addConnectionPoint: (shapeId: number, localX: number, localY: number) => void;
  selectConnectionPoint: (cp: SelectedConnectionPoint | null) => void;
  deleteSelectedConnectionPoint: () => void;
  moveConnectionPoint: (
    shapeId: number,
    rowKey: string | number,
    localX: number,
    localY: number,
    options?: { mergeKey?: string },
  ) => void;

  // Shape Data & Sections
  addShapeDataRow: (
    shapeId: number,
    name: string,
    label: string,
    typeCode: number,
    value: string,
    format?: string,
    prompt?: string,
  ) => void;
  updateShapeDataValue: (shapeId: number, rowName: string, value: string) => void;
  deleteShapeDataRow: (shapeId: number, rowName: string) => void;
  importShapeDataCsv: (csvText: string, keyColumn?: string) => CsvImportSummary;
  addSectionRow: (shapeId: number, sectionKey: string, row: VRow) => void;
  deleteSectionRow: (shapeId: number, sectionKey: string, rowKey: string | number) => void;

  // Arrangement, Grouping & Operations
  groupSelectedShapes: () => void;
  ungroupSelectedShapes: () => void;
  alignSelectedShapes: (mode: AlignMode) => void;
  distributeSelectedShapes: (mode: DistributeMode) => void;
  reorderSelectedShapes: (mode: ReorderMode) => void;
  flipSelectedShapes: (axis: 'x' | 'y') => void;
  rotateSelectedShapes90: (direction: 'cw' | 'ccw') => void;
  applyBooleanOp: (op: BooleanOp) => void;
  applyQuickStyle: (fill: string, line: string, textColor?: string, label?: string) => void;
  recolorShapesByStyle: (fromStyleLabel: string, toStyleLabel: string) => void;
  removeShapesByStyle: (styleLabel: string) => void;
  applyTheme: (themeId: ThemePresetId) => void;
  reLayoutActivePage: () => void;
  validateDiagram: () => string[];

  // Layers & Guides
  addLayer: (name: string, color?: string) => void;
  updateLayer: (index: number, patch: Partial<Record<LayerCellKey, string>>) => void;
  deleteLayer: (index: number) => void;
  assignSelectedToLayers: (layerIndices: number[]) => void;
  addGuide: (orientation: 'horizontal' | 'vertical', position: number) => void;
  moveGuide: (id: number, position: number) => void;
  deleteGuide: (id: number) => void;
  clearGuidesOnPage: (pageId?: number) => void;

  // Stencils & Master Editing
  openStencilFile: (bytes: Uint8Array, fileName: string) => Promise<void>;
  restoreRememberedStencils: () => Promise<void>;
  clearRememberedStencils: () => Promise<number>;
  closeStencil: (stencilId: string) => void;
  createCustomStencil: (title: string) => VStencil;
  addSelectedShapeToStencil: (stencilId: string, name?: string) => void;
  addStencilSectionHeader: (stencilId: string, label: string, insertIndex?: number) => VMaster | null;
  /** Freeze flag-driven colours then strip Installing/Removing/Verification actions + IsFor* flags (selection, else whole page). */
  sanitizeStencilColouring: () => void;
  /** Same sanitizing applied to every user-opened (non built-in) stencil's masters. */
  sanitizeOpenStencilsColouring: () => void;
  /** Materialize inherited master data onto local shapes and clear all saved masters (`visio/masters/masters.xml`). */
  clearMasterLinking: () => void;
  renameStencilMaster: (stencilId: string, masterId: number, nextLabel: string) => void;
  deleteStencilMaster: (stencilId: string, masterId: number) => void;
  moveStencilMaster: (
    sourceStencilId: string,
    masterId: number,
    targetStencilId: string,
    targetIndex: number,
  ) => void;
  exportStencil: (stencilId: string) => Promise<Uint8Array>;
  startEditMaster: (stencilId: string, masterId: number) => void;
  finishEditMaster: (save: boolean) => void;

  // File I/O & Templates
  newDocument: (template?: TemplateId) => void;
  switchDocument: (docId: string) => void;
  requestCloseDocument: (docId: string) => void;
  cancelCloseDocument: () => void;
  closeDocument: (docId: string) => void;
  openFileBytes: (bytes: Uint8Array, fileName: string) => Promise<void>;
  saveDocumentBytes: (format?: VsdxOutputFormat) => Promise<Uint8Array>;
  saveDocumentBytesForId: (docId: string, format?: VsdxOutputFormat) => Promise<Uint8Array>;
}

// ---------------------------------------------------------------------------
// Store Implementation
// ---------------------------------------------------------------------------

export const useEditorStore = create<EditorState>()((set, get) => {
  const commitDoc = (
    nextDoc: VDocument,
    pageId?: number,
    extra?: Partial<EditorState>,
  ): void => {
    const targetPageId = pageId ?? get().activePageId;
    const { doc: evaluatedDoc, errors } = evaluatePageCopy(nextDoc, targetPageId);
    set({
      doc: evaluatedDoc,
      hasUnsavedChanges: true,
      ...syncHistory(),
      ...(errors.length > 0 ? { diagnostics: errors } : {}),
      ...extra,
    });
  };

  const commitDocAllPages = (
    nextDoc: VDocument,
    extra?: Partial<EditorState>,
  ): void => {
    const { doc: evaluatedDoc, errors } = evaluateAllPagesCopy(nextDoc);
    set({
      doc: evaluatedDoc,
      hasUnsavedChanges: true,
      ...syncHistory(),
      ...(errors.length > 0 ? { diagnostics: errors } : {}),
      ...extra,
    });
  };

  const runCmd = (
    cmd: Command<VDocument>,
    pageId?: number,
    extra?: Partial<EditorState>,
  ): void => {
    const nextDoc = commandStack.execute(cmd, get().doc);
    commitDoc(nextDoc, pageId, extra);
  };

  const initialDoc = initialStarter.doc;
  const initialPageId = initialDoc.pages[0]?.id ?? 0;

  return {
    // Initial State — start with no pre-loaded document until user clicks New or Open
    hasOpenDocument: false,
    openDocuments: [],
    activeDocumentId: '',
    pendingCloseDocumentId: null,
    doc: initialDoc,
    activePageId: initialPageId,
    selectedShapeIds: [],
    selectedConnectionPoint: null,
    editingTextShapeId: null,
    activeTextSelection: null,
    editingMaster: null,

    // Auto-Save & Dirty State
    autoSaveEnabled: loadInitialAutoSaveEnabled(),
    autoSaveIntervalMinutes: loadInitialAutoSaveIntervalMinutes(),
    lastAutoSavedAt: null,
    hasUnsavedChanges: false,

    canUndo: false,
    canRedo: false,
    undoLabel: null,
    redoLabel: null,

    diagnostics: [],
    fileLoadLog: [],
    activityLog: [],
    statusMessage: null,
    legacyUpgradePrompt: false,

    activeTool: 'pointer',
    activeRibbonTab: 'home',
    activeInspectorTab: 'details',
    showBackstage: false,
    showRulers: true,
    showGrid: true,
    scaleGridWithDrawing: false,
    showGuides: true,
    showPageBreaks: false,
    showPageMargins: true,
    showConnectionPoints: false,
    showShapeSheet: false,
    showStencilPane: true,
    showInspectorPane: true,
    showRibbon: true,
    showLayersDialog: false,
    showPageSetupDialog: false,
    showProtectionDialog: false,
    showVisualAidsDialog: false,

    zoom: 0.7,
    panX: 0,
    panY: 0,
    viewportMetrics: {
      viewportWidthPx: 820,
      viewportHeightPx: 600,
      pageOriginLeftPx: 40,
      pageOriginTopPx: 40,
      scrollLeftPx: 0,
      scrollTopPx: 0,
      scrollWidthPx: 900,
      scrollHeightPx: 1100,
    },
    scrollRequest: null,
    snapOptions: { ...DEFAULT_SNAP_OPTIONS },
    connectorStyle: 'orthogonal',
    guidesByPage: {},
    stencils: DEFAULT_STENCILS,
    themeId: 'visioBlue',
    clipboard: [],
    formatPainterStyle: null,

    // -----------------------------------------------------------------------
    // History
    // -----------------------------------------------------------------------
    undo: () => {
      if (!commandStack.canUndo) return;
      const prevDoc = get().doc;
      const res = commandStack.undo(prevDoc);
      const validPageId = getPageById(res.state, get().activePageId)
        ? get().activePageId
        : (res.state.pages[0]?.id ?? 0);
      const page = getPageById(res.state, validPageId);
      const survivingSelection = page
        ? get().selectedShapeIds.filter((id) => Boolean(findShapeRecursive(page.shapes, id)))
        : [];
      const extra: Partial<EditorState> = {
        activePageId: validPageId,
        selectedShapeIds: survivingSelection,
        statusMessage: res.command ? `Undid: ${res.command.label}` : null,
      };
      if (res.state.pages.length !== prevDoc.pages.length) {
        commitDocAllPages(res.state, extra);
      } else {
        commitDoc(res.state, validPageId, extra);
      }
    },

    redo: () => {
      if (!commandStack.canRedo) return;
      const prevDoc = get().doc;
      const res = commandStack.redo(prevDoc);
      const validPageId = getPageById(res.state, get().activePageId)
        ? get().activePageId
        : (res.state.pages[0]?.id ?? 0);
      const extra: Partial<EditorState> = {
        activePageId: validPageId,
        statusMessage: res.command ? `Redid: ${res.command.label}` : null,
      };
      if (res.state.pages.length !== prevDoc.pages.length) {
        commitDocAllPages(res.state, extra);
      } else {
        commitDoc(res.state, validPageId, extra);
      }
    },

    beginTransaction: (label) => {
      commandStack.beginTransaction(label);
    },

    commitTransaction: () => {
      if (!commandStack.isInTransaction()) return;
      commandStack.commit();
      set(syncHistory());
    },

    rollbackTransaction: () => {
      if (!commandStack.isInTransaction()) return;
      const nextDoc = commandStack.rollback(get().doc);
      commitDoc(nextDoc, get().activePageId);
    },

    // -----------------------------------------------------------------------
    // UI / Navigation
    // -----------------------------------------------------------------------
    setActiveTool: (tool) => set({ activeTool: tool }),
    setActiveRibbonTab: (tab) => set({ activeRibbonTab: tab }),
    setActiveInspectorTab: (tab) => {
      if (tab === 'shapeDetails' && get().selectedShapeIds.length === 0) {
        return;
      }
      set({ activeInspectorTab: tab });
    },
    setShowBackstage: (open) => set({ showBackstage: open }),

    setDialogOpen: (dialog, open) => {
      switch (dialog) {
        case 'layers':
          set({ showLayersDialog: open });
          break;
        case 'pageSetup':
          set({ showPageSetupDialog: open });
          break;
        case 'protection':
          set({ showProtectionDialog: open });
          break;
        case 'visualAids':
          set({ showVisualAidsDialog: open });
          break;
      }
    },

    selectShapes: (ids) =>
      set({ selectedShapeIds: Array.from(new Set(ids)), selectedConnectionPoint: null }),

    selectAllShapes: () => {
      const page = getPageById(get().doc, get().activePageId);
      if (!page) return;
      set({ selectedShapeIds: page.shapes.map((s) => s.id), selectedConnectionPoint: null });
    },

    clearSelection: () =>
      set({
        selectedShapeIds: [],
        selectedConnectionPoint: null,
        editingTextShapeId: null,
        activeTextSelection: null,
      }),

    setEditingTextShapeId: (id) =>
      set(
        id === null
          ? { editingTextShapeId: null, activeTextSelection: null }
          : { editingTextShapeId: id },
      ),

    setActiveTextSelection: (sel) => set({ activeTextSelection: sel }),

    setAutoSaveEnabled: (enabled) => {
      writeStorage(AUTO_SAVE_ENABLED_KEY, String(enabled));
      set({ autoSaveEnabled: enabled });
    },

    setAutoSaveIntervalMinutes: (minutes) => {
      const safe = Number.isFinite(minutes) ? minutes : 5;
      const clamped = Math.max(1, Math.min(60, Math.round(safe)));
      writeStorage(AUTO_SAVE_INTERVAL_KEY, String(clamped));
      set({ autoSaveIntervalMinutes: clamped });
    },

    markDocumentSaved: (isAutoSave) =>
      set(
        isAutoSave
          ? { hasUnsavedChanges: false, lastAutoSavedAt: new Date().toISOString() }
          : { hasUnsavedChanges: false },
      ),

    toggleViewOption: (key) => set((state) => ({ [key]: !state[key] })),

    setScaleGridWithDrawing: (enabled) => set({ scaleGridWithDrawing: enabled }),

    setZoom: (zoom) => set({ zoom: Math.min(4, Math.max(0.1, zoom)) }),

    setPan: (x, y) => set({ panX: x, panY: y }),

    syncViewportScroll: (metrics) => {
      const prev = get().viewportMetrics;
      const keys = Object.keys(metrics) as Array<keyof ViewportMetrics>;
      let changed = false;
      for (const key of keys) {
        const val = metrics[key];
        if (typeof val === 'number' && Number.isFinite(val) && prev[key] !== val) {
          changed = true;
          break;
        }
      }
      if (!changed) return;
      const next: ViewportMetrics = { ...prev };
      for (const key of keys) {
        const val = metrics[key];
        if (typeof val === 'number' && Number.isFinite(val)) {
          next[key] = val;
        }
      }
      set({ viewportMetrics: next });
    },

    requestViewportScroll: (left, top) => {
      set({
        scrollRequest: {
          left: Math.max(0, left),
          top: Math.max(0, top),
          nonce: Date.now() + Math.random(),
        },
      });
    },

    fitPageToViewport: (viewportW, viewportH) => {
      const { doc, activePageId, viewportMetrics } = get();
      const page = getPageById(doc, activePageId);
      const w = viewportW ?? viewportMetrics.viewportWidthPx;
      const h = viewportH ?? viewportMetrics.viewportHeightPx;
      if (!page || w <= 0 || h <= 0) return;
      const pageW = page.sheet.cells.PageWidth?.numericValue ?? 8.5;
      const pageH = page.sheet.cells.PageHeight?.numericValue ?? 11;
      const pad = 84;
      const zoomX = Math.max(10, w - pad) / (pageW * SCREEN_DPI);
      const zoomY = Math.max(10, h - pad) / (pageH * SCREEN_DPI);
      const nextZoom = Math.min(4, Math.max(0.1, Math.floor(Math.min(zoomX, zoomY) * 1000) / 1000));
      set({
        zoom: nextZoom,
        panX: 0,
        panY: 0,
        scrollRequest: {
          left: 0,
          top: 0,
          nonce: Date.now() + Math.random(),
        },
      });
    },

    updateSnapOptions: (patch) =>
      set((state) => ({ snapOptions: { ...state.snapOptions, ...patch } })),

    setConnectorStyle: (style) => set({ connectorStyle: style }),

    clearDiagnostics: () => set({ diagnostics: [] }),

    clearActivityLog: () => set({ activityLog: [], diagnostics: [] }),

    clearFileLoadLog: () => set({ fileLoadLog: [] }),

    formatLogsReport: () => {
      const { doc, fileLoadLog, activityLog } = get();
      const lines: string[] = [
        '=== OpenVisio Pro — Loaded Files & Error Log ===',
        `Generated: ${new Date().toISOString()}`,
        `Active Document: ${doc.metadata.fileName}`,
        '',
        `--- Loaded Files (${fileLoadLog.length}) ---`,
      ];

      if (fileLoadLog.length === 0) {
        lines.push('(none)');
      } else {
        for (const entry of fileLoadLog) {
          const summaryPart = entry.summary ? ` — ${entry.summary}` : '';
          lines.push(
            `[${entry.timestamp}] ${entry.status.toUpperCase()} | ${entry.kind.toUpperCase()} | ${entry.fileName} (${entry.format}) | pages=${entry.pages} masters=${entry.masters} shapes=${entry.shapes} warnings=${entry.warningCount} errors=${entry.errorCount}${summaryPart}`,
          );
        }
      }

      lines.push('', `--- Activity / Error Log (${activityLog.length}) ---`);
      if (activityLog.length === 0) {
        lines.push('(none)');
      } else {
        for (const entry of activityLog) {
          const metaParts: string[] = [entry.source];
          if (entry.fileName) metaParts.push(entry.fileName);
          if (entry.cellKey) metaParts.push(entry.cellKey);
          lines.push(
            `[${entry.timestamp}] [${entry.severity.toUpperCase()}] [${metaParts.join(' | ')}] ${entry.message}`,
          );
        }
      }

      return lines.join('\n');
    },

    updateDocumentMetadata: (patch) => {
      const currentDoc = get().doc;
      const prevMetadata = cloneMetadata(currentDoc.metadata);
      const nextMetadata: VDocumentMetadata = {
        ...prevMetadata,
        ...patch,
        modifiedAt: new Date().toISOString(),
        ...(patch.customProperties !== undefined
          ? { customProperties: { ...patch.customProperties } }
          : prevMetadata.customProperties !== undefined
            ? { customProperties: { ...prevMetadata.customProperties } }
            : {}),
      };

      const cmd = createUpdateMetadataCommand(prevMetadata, nextMetadata);
      const updatedDoc = commandStack.execute(cmd, currentDoc);
      commitDocAllPages(updatedDoc);
    },

    setStatusMessage: (msg) => set({ statusMessage: msg }),

    dismissLegacyUpgradePrompt: () => set({ legacyUpgradePrompt: false }),

    // -----------------------------------------------------------------------
    // Pages
    // -----------------------------------------------------------------------
    setActivePage: (pageId) => {
      if (!getPageById(get().doc, pageId)) return;
      set({
        activePageId: pageId,
        selectedShapeIds: [],
        selectedConnectionPoint: null,
        editingTextShapeId: null,
      });
    },

    addPage: (options) => {
      const { doc } = get();
      const nextId = getNextPageId(doc);
      const pageNum = doc.pages.length + 1;
      const name = options?.name ?? (options?.isBackground ? `VBackground-${pageNum}` : `Page-${pageNum}`);
      const activePage = getPageById(doc, get().activePageId);
      const width = activePage?.sheet.cells.PageWidth?.numericValue ?? 17;
      const height = activePage?.sheet.cells.PageHeight?.numericValue ?? 11;

      const newPage = createPage({
        id: nextId,
        name,
        isBackground: options?.isBackground ?? false,
        width,
        height,
      });

      if (activePage) {
        for (const [cellName, srcCell] of Object.entries(activePage.sheet.cells)) {
          if (srcCell) {
            newPage.sheet.cells[cellName] = structuredClone(srcCell);
          }
        }
      } else {
        newPage.sheet.cells.PrintFitOnPages = createCell('PrintFitOnPages', 1, { unit: 'BOOL' });
        newPage.sheet.cells.PrintPagesAcross = createCell('PrintPagesAcross', 1, { unit: 'NUM' });
        newPage.sheet.cells.PrintPagesDown = createCell('PrintPagesDown', 1, { unit: 'NUM' });
      }

      const addedMasters: Record<number, VMaster> = {};
      if (!options?.isBackground) {
        const scratchDoc: VDocument = {
          ...doc,
          masters: { ...doc.masters },
        };
        const titleMaster = createSheetTitleMaster();
        const infoMaster = createSheetInfoMaster();
        const titleInst = instantiateMaster(scratchDoc, newPage, titleMaster, {
          pinX: width * 0.5,
          pinY: height * 0.5,
        });
        newPage.shapes.push(titleInst.shape);
        if (titleInst.masterRegistered) {
          addedMasters[titleInst.registeredMaster.id] = titleInst.registeredMaster;
        }
        const infoInst = instantiateMaster(scratchDoc, newPage, infoMaster, {
          pinX: width * 0.5,
          pinY: height * 0.5,
        });
        newPage.shapes.push(infoInst.shape);
        if (infoInst.masterRegistered) {
          addedMasters[infoInst.registeredMaster.id] = infoInst.registeredMaster;
        }
      }

      const addedMasterIds = Object.keys(addedMasters).map(Number);
      const baseCmd = createAddPageCommand(newPage, { label: `Add ${name}` });
      const cmd: Command<VDocument> =
        addedMasterIds.length === 0
          ? baseCmd
          : {
              label: baseCmd.label,
              execute(d) {
                const withPage = baseCmd.execute(d);
                return {
                  ...withPage,
                  masters: {
                    ...withPage.masters,
                    ...structuredClone(addedMasters),
                  },
                };
              },
              undo(d) {
                const withoutPage = baseCmd.undo(d);
                const nextMasters = { ...withoutPage.masters };
                for (const id of addedMasterIds) {
                  delete nextMasters[id];
                }
                return {
                  ...withoutPage,
                  masters: nextMasters,
                };
              },
            };

      const nextDoc = commandStack.execute(cmd, doc);
      commitDocAllPages(nextDoc, {
        activePageId: nextId,
        selectedShapeIds: [],
        editingTextShapeId: null,
        activeTextSelection: null,
      });
    },

    deletePage: (pageId) => {
      const { doc, activePageId } = get();
      if (doc.pages.length <= 1) {
        set({ statusMessage: 'Cannot delete the only page in the document.' });
        return;
      }
      const idx = doc.pages.findIndex((p) => p.id === pageId);
      if (idx === -1) return;
      const remaining = doc.pages.filter((p) => p.id !== pageId);
      const nextActiveId =
        activePageId === pageId
          ? (remaining[Math.min(idx, remaining.length - 1)]?.id ?? remaining[0].id)
          : activePageId;

      const nextDoc = commandStack.execute(createDeletePageCommand(pageId), doc);
      commitDocAllPages(nextDoc, {
        activePageId: nextActiveId,
        selectedShapeIds: [],
        editingTextShapeId: null,
        activeTextSelection: null,
      });
    },

    renamePage: (pageId, name) => {
      const trimmed = name.trim();
      if (!trimmed) return;
      const doc = get().doc;
      const idx = doc.pages.findIndex((p) => p.id === pageId);
      if (idx === -1) return;
      const prevName = doc.pages[idx].name;
      const prevNameU = doc.pages[idx].nameU;
      if (prevName === trimmed) return;

      const cmd: Command<VDocument> = {
        label: `Rename Page to ${trimmed}`,
        execute(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          pages[i] = { ...pages[i], name: trimmed, nameU: trimmed };
          return { ...d, pages };
        },
        undo(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          pages[i] = { ...pages[i], name: prevName, nameU: prevNameU };
          return { ...d, pages };
        },
      };
      const nextDoc = commandStack.execute(cmd, doc);
      commitDocAllPages(nextDoc);
    },

    setPageBackground: (pageId, backPageId) => {
      const doc = get().doc;
      const idx = doc.pages.findIndex((p) => p.id === pageId);
      if (idx === -1) return;
      const prevBack = doc.pages[idx].backPageId;

      const cmd: Command<VDocument> = {
        label: 'Set Background Page',
        execute(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          const nextPage: VPage = { ...pages[i] };
          if (backPageId === undefined) {
            delete nextPage.backPageId;
          } else {
            nextPage.backPageId = backPageId;
          }
          pages[i] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          const nextPage: VPage = { ...pages[i] };
          if (prevBack === undefined) {
            delete nextPage.backPageId;
          } else {
            nextPage.backPageId = prevBack;
          }
          pages[i] = nextPage;
          return { ...d, pages };
        },
      };
      runCmd(cmd, pageId);
    },

    updatePageCell: (pageId, cellName, rawValue, formula) => {
      const num = Number(rawValue);
      const cell = createCell(cellName, Number.isFinite(num) && rawValue.trim() !== '' ? num : rawValue, {
        formula: formula ?? rawValue,
        numericValue: Number.isFinite(num) && rawValue.trim() !== '' ? num : undefined,
      });
      runCmd(createSetCellCommand({ kind: 'page', pageId }, cellName, cell), pageId);
    },

    updatePageDocumentSetup: (pageId, patch) => {
      const doc = get().doc;
      const pIdx = doc.pages.findIndex((p) => p.id === pageId);
      if (pIdx === -1) return;

      const sourcePage = doc.pages[pIdx];
      const prevCells = structuredClone(sourcePage.sheet.cells);
      const nextPage = structuredClone(sourcePage);

      if (patch.pageWidthIn !== undefined) {
        nextPage.sheet.cells.PageWidth = createCell('PageWidth', patch.pageWidthIn, {
          unit: 'IN',
          formula: `${patch.pageWidthIn} in`,
        });
      }
      if (patch.pageHeightIn !== undefined) {
        nextPage.sheet.cells.PageHeight = createCell('PageHeight', patch.pageHeightIn, {
          unit: 'IN',
          formula: `${patch.pageHeightIn} in`,
        });
      }
      if (patch.paperKind !== undefined) {
        nextPage.sheet.cells.PaperKind = createCell('PaperKind', patch.paperKind, {
          unit: 'NUM',
        });
      }
      if (patch.orientation !== undefined) {
        nextPage.sheet.cells.PrintPageOrientation = createCell(
          'PrintPageOrientation',
          patch.orientation,
          { unit: 'NUM' },
        );
      }
      if (patch.drawingSizeType !== undefined) {
        nextPage.sheet.cells.DrawingSizeType = createCell(
          'DrawingSizeType',
          patch.drawingSizeType,
          { unit: 'NUM' },
        );
      }
      if (patch.drawingResizeType !== undefined) {
        nextPage.sheet.cells.DrawingResizeType = createCell(
          'DrawingResizeType',
          patch.drawingResizeType,
          { unit: 'NUM' },
        );
      }
      if (patch.pageScaleIn !== undefined) {
        const unit = patch.pageScaleUnit ?? 'IN';
        const formula = patch.pageScaleFormula ?? `${patch.pageScaleIn} in`;
        nextPage.sheet.cells.PageScale = createCell('PageScale', patch.pageScaleIn, {
          unit,
          formula,
          numericValue: patch.pageScaleIn,
        });
      }
      if (patch.drawingScaleIn !== undefined) {
        const unit = patch.drawingScaleUnit ?? 'IN';
        const formula = patch.drawingScaleFormula ?? `${patch.drawingScaleIn} in`;
        nextPage.sheet.cells.DrawingScale = createCell('DrawingScale', patch.drawingScaleIn, {
          unit,
          formula,
          numericValue: patch.drawingScaleIn,
        });
      }
      if (patch.drawingScaleType !== undefined) {
        nextPage.sheet.cells.DrawingScaleType = createCell(
          'DrawingScaleType',
          patch.drawingScaleType,
          { unit: 'NUM' },
        );
      }

      const prevDimensionUnits: Array<{
        shapeId: number;
        hadPropertySection: boolean;
        prevRow: VRow | undefined;
      }> = [];

      if (patch.syncDimensionUnits !== undefined) {
        const unitValue = patch.syncDimensionUnits;
        const unitFormula = `"${unitValue}"`;
        const syncTree = (shapes: VShape[]): void => {
          for (const s of shapes) {
            if (isDimensionShape(s) && getDimensionKind(s) !== 'angle') {
              const hadPropertySection = s.sheet.sections.Property !== undefined;
              const existingSection = s.sheet.sections.Property ?? {
                name: 'Property',
                cells: {},
                rows: [],
              };
              const rowIdx = existingSection.rows.findIndex(
                (r) => r.del !== true && r.name === 'Units',
              );
              const prevRow =
                rowIdx >= 0 ? structuredClone(existingSection.rows[rowIdx]) : undefined;
              prevDimensionUnits.push({
                shapeId: s.id,
                hadPropertySection,
                prevRow,
              });

              const valueCell = createCell('Value', unitValue, {
                unit: 'STR',
                formula: unitFormula,
              });

              if (rowIdx >= 0) {
                existingSection.rows[rowIdx] = {
                  ...existingSection.rows[rowIdx],
                  cells: {
                    ...existingSection.rows[rowIdx].cells,
                    Value: valueCell,
                  },
                };
              } else {
                existingSection.rows.push({
                  index: existingSection.rows.length + 1,
                  name: 'Units',
                  type: 'Row',
                  cells: {
                    Label: createCell('Label', 'Units', { unit: 'STR' }),
                    Type: createCell('Type', 1, { unit: 'NUM' }),
                    Format: createCell('Format', 'in;ft;ft-in;mm;cm;m', { unit: 'STR' }),
                    Value: valueCell,
                  },
                });
              }
              s.sheet.sections.Property = existingSection;
            }
            if (s.shapes.length > 0) {
              syncTree(s.shapes);
            }
          }
        };
        syncTree(nextPage.shapes);
      }

      // Scale-aware stencils (DropOnPageScale) follow the page scale; Sheet Info/Title stay fixed.
      const prevDropScale = new Map<number, VCell | undefined>();
      const nextDropScale = new Map<number, VCell>();
      if (patch.pageScaleIn !== undefined || patch.drawingScaleIn !== undefined) {
        const ps = nextPage.sheet.cells.PageScale?.numericValue ?? 1;
        const ds = nextPage.sheet.cells.DrawingScale?.numericValue ?? 1;
        const ratio = ds > 0 && Number.isFinite(ps / ds) ? ps / ds : 1;
        const isFixedChrome = (sh: VShape): boolean => {
          const mName = sh.masterId !== undefined ? (doc.masters[sh.masterId]?.name ?? '') : '';
          if (/sheet\s*(info|title)|^title$/i.test(mName)) return true;
          const pf = `${sh.sheet.cells.PinX?.formula ?? ''}${sh.sheet.cells.PinY?.formula ?? ''}`;
          return /ThePage!/i.test(pf);
        };
        for (const sh of nextPage.shapes) {
          const cur = sh.sheet.cells.DropOnPageScale;
          if (!cur || isFixedChrome(sh)) continue;
          if (Math.abs((cur.numericValue ?? 1) - ratio) < 1e-9) continue;
          prevDropScale.set(sh.id, structuredClone(cur));
          nextDropScale.set(
            sh.id,
            createCell('DropOnPageScale', ratio, { unit: 'NUM', formula: String(ratio) }),
          );
        }
      }

      const appliedCells = structuredClone(nextPage.sheet.cells);
      const nextDimensionUnits = patch.syncDimensionUnits;

      const cmd: Command<VDocument> = {
        label: 'Update Document Setup',
        execute(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          const updatedPage = structuredClone(d.pages[i]);
          updatedPage.sheet.cells = structuredClone(appliedCells);
          for (const sh of updatedPage.shapes) {
            const c = nextDropScale.get(sh.id);
            if (c) sh.sheet.cells.DropOnPageScale = structuredClone(c);
          }

          if (nextDimensionUnits !== undefined) {
            const unitFormula = `"${nextDimensionUnits}"`;
            const applyTree = (shapes: VShape[]): void => {
              for (const s of shapes) {
                if (isDimensionShape(s) && getDimensionKind(s) !== 'angle') {
                  const section = s.sheet.sections.Property ?? {
                    name: 'Property',
                    cells: {},
                    rows: [],
                  };
                  const rowIdx = section.rows.findIndex(
                    (r) => r.del !== true && r.name === 'Units',
                  );
                  const valueCell = createCell('Value', nextDimensionUnits, {
                    unit: 'STR',
                    formula: unitFormula,
                  });
                  if (rowIdx >= 0) {
                    section.rows[rowIdx] = {
                      ...section.rows[rowIdx],
                      cells: {
                        ...section.rows[rowIdx].cells,
                        Value: valueCell,
                      },
                    };
                  } else {
                    section.rows.push({
                      index: section.rows.length + 1,
                      name: 'Units',
                      type: 'Row',
                      cells: {
                        Label: createCell('Label', 'Units', { unit: 'STR' }),
                        Type: createCell('Type', 1, { unit: 'NUM' }),
                        Format: createCell('Format', 'in;ft;ft-in;mm;cm;m', { unit: 'STR' }),
                        Value: valueCell,
                      },
                    });
                  }
                  s.sheet.sections.Property = section;
                }
                if (s.shapes.length > 0) {
                  applyTree(s.shapes);
                }
              }
            };
            applyTree(updatedPage.shapes);
          }

          pages[i] = updatedPage;
          return { ...d, pages };
        },
        undo(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          const revertedPage = structuredClone(d.pages[i]);
          revertedPage.sheet.cells = structuredClone(prevCells);
          for (const sh of revertedPage.shapes) {
            const c = prevDropScale.get(sh.id);
            if (c) sh.sheet.cells.DropOnPageScale = structuredClone(c);
          }

          for (const snap of prevDimensionUnits) {
            const target = findShapeRecursive(revertedPage.shapes, snap.shapeId);
            if (!target) continue;
            if (!snap.hadPropertySection) {
              delete target.sheet.sections.Property;
              continue;
            }
            const section = target.sheet.sections.Property;
            if (!section) continue;
            const rowIdx = section.rows.findIndex((r) => r.del !== true && r.name === 'Units');
            if (snap.prevRow) {
              if (rowIdx >= 0) {
                section.rows[rowIdx] = structuredClone(snap.prevRow);
              } else {
                section.rows.push(structuredClone(snap.prevRow));
              }
            } else if (rowIdx >= 0) {
              section.rows.splice(rowIdx, 1);
            }
          }

          pages[i] = revertedPage;
          return { ...d, pages };
        },
      };

      const nextDoc = commandStack.execute(cmd, doc);
      commitDoc(nextDoc, pageId);
    },

    // -----------------------------------------------------------------------
    // Shapes
    // -----------------------------------------------------------------------
    addShape: (shape, parentGroupId) => {
      const pageId = get().activePageId;
      runCmd(createAddShapeCommand(pageId, shape, { parentGroupId }), pageId, {
        selectedShapeIds: [shape.id],
      });
    },

    dropMaster: (master, pinX, pinY) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return null;

      if (master.shapes.length === 0) {
        const timestamp = new Date().toISOString();
        const message = `Master "${master.name}" (ID ${master.id}) has no template shape.`;
        set((state) => ({
          activityLog: appendActivityLog(state.activityLog, [
            {
              id: nextLogId('diag'),
              timestamp,
              source: 'stencil',
              severity: 'warning',
              fileName: doc.metadata.fileName,
              message,
            },
          ]),
          statusMessage: message,
        }));
        return null;
      }

      const tempDoc: VDocument = {
        ...doc,
        masters: { ...doc.masters },
      };
      const { shape, masterRegistered, registeredMaster } = instantiateMaster(tempDoc, page, master, {
        pinX,
        pinY,
      });

      // Ensure masterId is propagated recursively to dropped group children that carry masterShapeId
      const propagateMasterId = (node: VShape, masterId: number): void => {
        if (node.masterShapeId !== undefined && node.masterId === undefined) {
          node.masterId = masterId;
        }
        for (const child of node.shapes) {
          propagateMasterId(child, masterId);
        }
      };
      propagateMasterId(shape, registeredMaster.id);

      if (isDimensionShape(shape) && getDimensionKind(shape) !== 'angle') {
        const pageScale = page.sheet.cells.PageScale?.numericValue ?? 1;
        const drawingScale = page.sheet.cells.DrawingScale?.numericValue ?? 1;
        const ratio =
          Number.isFinite(pageScale) && Math.abs(pageScale) > 1e-6 && Number.isFinite(drawingScale)
            ? drawingScale / pageScale
            : 1;
        const isMetric = detectPageMeasurementSystem(page) === 'metric';
        const isScaled = Math.abs(ratio - 1) > 1e-4;
        if (isMetric || isScaled) {
          const pageUnit = detectPageDefaultDimensionUnit(page);
          const propSection = shape.sheet.sections.Property ?? {
            name: 'Property',
            cells: {},
            rows: [],
          };
          const unitsIdx = propSection.rows.findIndex(
            (r) => r.del !== true && r.name === 'Units',
          );
          const valueCell = createCell('Value', pageUnit, {
            unit: 'STR',
            formula: `"${pageUnit}"`,
          });
          if (unitsIdx >= 0) {
            propSection.rows[unitsIdx] = {
              ...propSection.rows[unitsIdx],
              cells: {
                ...propSection.rows[unitsIdx].cells,
                Value: valueCell,
              },
            };
          } else {
            propSection.rows.push({
              index: propSection.rows.length + 1,
              name: 'Units',
              type: 'Row',
              cells: {
                Label: createCell('Label', 'Units', { unit: 'STR' }),
                Type: createCell('Type', 1, { unit: 'NUM' }),
                Format: createCell('Format', 'in;ft;ft-in;mm;cm;m', { unit: 'STR' }),
                Value: valueCell,
              },
            });
          }
          shape.sheet.sections.Property = propSection;
        }
      }

      const cmd: Command<VDocument> = {
        label: `Drop ${master.name}`,
        execute(d) {
          const withMaster = masterRegistered ? createReplaceMasterCommand(d, registeredMaster) : d;
          return createAddShapeCommand(activePageId, shape, { label: `Drop ${master.name}` }).execute(
            withMaster,
          );
        },
        undo(d) {
          return createDeleteShapeCommand(activePageId, shape.id, { label: `Drop ${master.name}` }).execute(d);
        },
      };

      runCmd(cmd, activePageId, {
        selectedShapeIds: [shape.id],
      });
      return shape;
    },

    deleteSelectedShapes: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const deletable = selectedShapeIds.filter((id) => {
        const shape = findShapeRecursive(page.shapes, id);
        return shape && !readBoolCell(doc, shape, 'LockDelete');
      });

      if (deletable.length === 0) {
        set({ statusMessage: 'Selected shape(s) are locked from deletion.' });
        return;
      }

      let current = doc;
      const label = deletable.length === 1 ? 'Delete Shape' : `Delete ${deletable.length} Shapes`;
      commandStack.beginTransaction(label);
      for (const id of deletable) {
        current = commandStack.execute(createDeleteShapeCommand(activePageId, id), current);
      }
      commandStack.commit();
      commitDoc(current, activePageId, {
        selectedShapeIds: [],
        selectedConnectionPoint: null,
        editingTextShapeId: null,
      });
    },

    duplicateSelectedShapes: (options) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return [];

      const offsetX = options?.offsetX ?? 0.25;
      const offsetY = options?.offsetY ?? -0.25;
      let cursor = getNextShapeId(page);
      const alloc = () => cursor++;
      const newShapes: VShape[] = [];
      const newIds: number[] = [];

      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (!shape) continue;
        const chain = findShapeChain(page.shapes, id);
        const parentMat =
          chain && chain.length > 1
            ? getShapeLocalToPageMatrix(chain.slice(0, -1), doc)
            : null;
        const copy = remapShapeIds(shape, alloc);
        if (isOneDimensionalShape(copy)) {
          const rawBx = readNumCell(copy, 'BeginX', 0);
          const rawBy = readNumCell(copy, 'BeginY', 0);
          const rawEx = readNumCell(copy, 'EndX', 0);
          const rawEy = readNumCell(copy, 'EndY', 0);
          const bPt = parentMat ? applyMatrix(parentMat, { x: rawBx, y: rawBy }) : { x: rawBx, y: rawBy };
          const ePt = parentMat ? applyMatrix(parentMat, { x: rawEx, y: rawEy }) : { x: rawEx, y: rawEy };
          const bx = bPt.x + offsetX;
          const by = bPt.y + offsetY;
          const ex = ePt.x + offsetX;
          const ey = ePt.y + offsetY;
          copy.sheet.cells.BeginX = createCell('BeginX', bx, { unit: 'IN', formula: fmtIn(bx) });
          copy.sheet.cells.BeginY = createCell('BeginY', by, { unit: 'IN', formula: fmtIn(by) });
          copy.sheet.cells.EndX = createCell('EndX', ex, { unit: 'IN', formula: fmtIn(ex) });
          copy.sheet.cells.EndY = createCell('EndY', ey, { unit: 'IN', formula: fmtIn(ey) });
          const wpRow = copy.sheet.sections.User?.rows.find((r) => !r.del && r.name === 'RouteWaypoints');
          const parsedWp = parseStoredWaypoints(wpRow?.cells.Value?.value);
          if (wpRow && parsedWp) {
            const shifted = parsedWp.map((p) => {
              const pt = parentMat ? applyMatrix(parentMat, p) : p;
              return { x: pt.x + offsetX, y: pt.y + offsetY };
            });
            wpRow.cells.Value = createCell('Value', serializeStoredWaypoints(shifted), { unit: 'STR' });
          }
          ensureConnectorTransformFormulas(copy);
        } else if (parentMat || offsetX !== 0 || offsetY !== 0) {
          const rawPx = readNumCell(copy, 'PinX', 0);
          const rawPy = readNumCell(copy, 'PinY', 0);
          const pPt = parentMat ? applyMatrix(parentMat, { x: rawPx, y: rawPy }) : { x: rawPx, y: rawPy };
          const px = pPt.x + offsetX;
          const py = pPt.y + offsetY;
          copy.sheet.cells.PinX = createCell('PinX', px, { unit: 'IN', formula: fmtIn(px) });
          copy.sheet.cells.PinY = createCell('PinY', py, { unit: 'IN', formula: fmtIn(py) });
        }
        newShapes.push(copy);
        newIds.push(copy.id);
      }

      if (newShapes.length === 0) return [];

      const label = newShapes.length === 1 ? 'Duplicate Shape' : `Duplicate ${newShapes.length} Shapes`;
      let current = doc;
      commandStack.beginTransaction(label);
      for (const shape of newShapes) {
        current = commandStack.execute(createAddShapeCommand(activePageId, shape), current);
      }
      commandStack.commit();
      commitDoc(current, activePageId, { selectedShapeIds: newIds });
      return newIds;
    },

    copySelectedShapes: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const copied: VShape[] = [];
      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (shape) copied.push(cloneShapeDeep(shape));
      }
      if (copied.length === 0) return;
      set({
        clipboard: copied,
        statusMessage:
          copied.length === 1 ? `Copied "${copied[0].name}".` : `Copied ${copied.length} shapes.`,
      });
    },

    cutSelectedShapes: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const copied: VShape[] = [];
      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (shape) copied.push(cloneShapeDeep(shape));
      }
      if (copied.length === 0) return;
      set({ clipboard: copied });
      get().deleteSelectedShapes();
      set({
        statusMessage:
          copied.length === 1 ? `Cut "${copied[0].name}".` : `Cut ${copied.length} shapes.`,
      });
    },

    pasteShapes: (atPoint) => {
      const { doc, activePageId, clipboard } = get();
      const page = getPageById(doc, activePageId);
      if (!page || clipboard.length === 0) return;

      let cursor = getNextShapeId(page);
      const alloc = () => cursor++;
      let dx = 0.25;
      let dy = -0.25;

      if (atPoint) {
        let minX = Number.POSITIVE_INFINITY;
        let minY = Number.POSITIVE_INFINITY;
        let maxX = Number.NEGATIVE_INFINITY;
        let maxY = Number.NEGATIVE_INFINITY;
        for (const s of clipboard) {
          const bbox = getShapeBoundingBoxInPage([s]);
          minX = Math.min(minX, bbox.x);
          minY = Math.min(minY, bbox.y);
          maxX = Math.max(maxX, bbox.x + bbox.width);
          maxY = Math.max(maxY, bbox.y + bbox.height);
        }
        if (Number.isFinite(minX) && Number.isFinite(minY)) {
          dx = atPoint.x - (minX + maxX) * 0.5;
          dy = atPoint.y - (minY + maxY) * 0.5;
        }
      }

      const newShapes: VShape[] = [];
      const newIds: number[] = [];

      for (const src of clipboard) {
        const copy = remapShapeIds(src, alloc);
        if (isOneDimensionalShape(copy)) {
          const bx = readNumCell(copy, 'BeginX', 0) + dx;
          const by = readNumCell(copy, 'BeginY', 0) + dy;
          const ex = readNumCell(copy, 'EndX', 0) + dx;
          const ey = readNumCell(copy, 'EndY', 0) + dy;
          copy.sheet.cells.BeginX = createCell('BeginX', bx, { unit: 'IN', formula: fmtIn(bx) });
          copy.sheet.cells.BeginY = createCell('BeginY', by, { unit: 'IN', formula: fmtIn(by) });
          copy.sheet.cells.EndX = createCell('EndX', ex, { unit: 'IN', formula: fmtIn(ex) });
          copy.sheet.cells.EndY = createCell('EndY', ey, { unit: 'IN', formula: fmtIn(ey) });
          const wpRow = copy.sheet.sections.User?.rows.find((r) => !r.del && r.name === 'RouteWaypoints');
          const parsedWp = parseStoredWaypoints(wpRow?.cells.Value?.value);
          if (wpRow && parsedWp) {
            const shifted = parsedWp.map((p) => ({ x: p.x + dx, y: p.y + dy }));
            wpRow.cells.Value = createCell('Value', serializeStoredWaypoints(shifted), { unit: 'STR' });
          }
          ensureConnectorTransformFormulas(copy);
        } else {
          const px = readNumCell(copy, 'PinX', 0) + dx;
          const py = readNumCell(copy, 'PinY', 0) + dy;
          copy.sheet.cells.PinX = createCell('PinX', px, { unit: 'IN', formula: fmtIn(px) });
          copy.sheet.cells.PinY = createCell('PinY', py, { unit: 'IN', formula: fmtIn(py) });
        }
        newShapes.push(copy);
        newIds.push(copy.id);
      }

      let current = doc;
      const label = newShapes.length === 1 ? 'Paste Shape' : `Paste ${newShapes.length} Shapes`;
      commandStack.beginTransaction(label);
      for (const shape of newShapes) {
        current = commandStack.execute(createAddShapeCommand(activePageId, shape), current);
      }
      commandStack.commit();
      commitDoc(current, activePageId, {
        selectedShapeIds: newIds,
        statusMessage:
          newShapes.length === 1 ? `Pasted "${newShapes[0].name}".` : `Pasted ${newShapes.length} shapes.`,
      });
    },

    startFormatPainter: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) {
        set({ statusMessage: 'Select a shape first to copy its formatting.' });
        return;
      }
      const shape = findShapeRecursive(page.shapes, selectedShapeIds[0]);
      if (!shape) return;

      const cells: Record<string, VCell> = {};
      for (const cellName of FORMAT_PAINTER_CELLS) {
        const resolved = resolveShapeCell(doc, shape, cellName);
        if (resolved) {
          cells[cellName] = { ...resolved.cell };
        }
      }

      const charCells: Record<string, VCell> = {};
      for (const cellName of FORMAT_PAINTER_CHAR_CELLS) {
        const resolved = resolveShapeCell(doc, shape, cellName, 'Character', 0);
        if (resolved) {
          charCells[cellName] = { ...resolved.cell };
        }
      }

      const paraCells: Record<string, VCell> = {};
      for (const cellName of FORMAT_PAINTER_PARA_CELLS) {
        const resolved = resolveShapeCell(doc, shape, cellName, 'Paragraph', 0);
        if (resolved) {
          paraCells[cellName] = { ...resolved.cell };
        }
      }

      set({
        formatPainterStyle: { cells, charCells, paraCells },
        statusMessage: `Format Painter active (from "${shape.name}") — click a target shape or press Esc to cancel.`,
      });
    },

    applyFormatPainterToShape: (targetShapeId) => {
      const { doc, activePageId, formatPainterStyle } = get();
      if (!formatPainterStyle) return;
      const page = getPageById(doc, activePageId);
      if (!page) {
        set({ formatPainterStyle: null });
        return;
      }
      const targetShape = findShapeRecursive(page.shapes, targetShapeId);
      if (!targetShape) {
        set({ formatPainterStyle: null });
        return;
      }

      const baseTarget = { kind: 'shape' as const, pageId: activePageId, shapeId: targetShapeId };
      let current = doc;
      commandStack.beginTransaction('Format Painter');
      for (const [cellName, cell] of Object.entries(formatPainterStyle.cells)) {
        current = commandStack.execute(
          createSetCellCommand(baseTarget, cellName, { ...cell }),
          current,
        );
      }
      if (formatPainterStyle.charCells) {
        for (const [cellName, cell] of Object.entries(formatPainterStyle.charCells)) {
          current = commandStack.execute(
            createSetCellCommand(
              { ...baseTarget, sectionKey: 'Character', rowKey: 0 },
              cellName,
              { ...cell },
            ),
            current,
          );
        }
      }
      if (formatPainterStyle.paraCells) {
        for (const [cellName, cell] of Object.entries(formatPainterStyle.paraCells)) {
          current = commandStack.execute(
            createSetCellCommand(
              { ...baseTarget, sectionKey: 'Paragraph', rowKey: 0 },
              cellName,
              { ...cell },
            ),
            current,
          );
        }
      }
      commandStack.commit();
      commitDoc(current, activePageId, {
        selectedShapeIds: [targetShapeId],
        formatPainterStyle: null,
        statusMessage: `Applied formatting to "${targetShape.name}".`,
      });
    },

    cancelFormatPainter: () => {
      if (get().formatPainterStyle !== null) {
        set({ formatPainterStyle: null, statusMessage: 'Format Painter cancelled.' });
      }
    },

    reverseSelectedConnectors: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const selectedConnectors = selectedShapeIds
        .map((id) => findShapeRecursive(page.shapes, id))
        .filter((s): s is VShape => Boolean(s) && isConnectorShape(s!));

      if (selectedConnectors.length === 0) return;

      const connectorIdSet = new Set(selectedConnectors.map((c) => c.id));
      let current = doc;
      commandStack.beginTransaction(
        selectedConnectors.length === 1
          ? 'Reverse Connector Direction'
          : `Reverse ${selectedConnectors.length} Connectors`,
      );

      for (const conn of selectedConnectors) {
        const target = { kind: 'shape' as const, pageId: activePageId, shapeId: conn.id };
        const beginX = conn.sheet.cells.BeginX ?? createCell('BeginX', readNumCell(conn, 'BeginX', 0), { unit: 'IN' });
        const beginY = conn.sheet.cells.BeginY ?? createCell('BeginY', readNumCell(conn, 'BeginY', 0), { unit: 'IN' });
        const endX = conn.sheet.cells.EndX ?? createCell('EndX', readNumCell(conn, 'EndX', 0), { unit: 'IN' });
        const endY = conn.sheet.cells.EndY ?? createCell('EndY', readNumCell(conn, 'EndY', 0), { unit: 'IN' });

        current = commandStack.execute(
          createSetCellCommand(target, 'BeginX', { ...endX, name: 'BeginX' }),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(target, 'BeginY', { ...endY, name: 'BeginY' }),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(target, 'EndX', { ...beginX, name: 'EndX' }),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(target, 'EndY', { ...beginY, name: 'EndY' }),
          current,
        );

        const beginArrow = conn.sheet.cells.BeginArrow ?? createCell('BeginArrow', 0, { unit: 'NUM', formula: '0' });
        const endArrow = conn.sheet.cells.EndArrow ?? createCell('EndArrow', 0, { unit: 'NUM', formula: '0' });
        const beginArrowSize = conn.sheet.cells.BeginArrowSize;
        const endArrowSize = conn.sheet.cells.EndArrowSize;

        current = commandStack.execute(
          createSetCellCommand(target, 'BeginArrow', { ...endArrow, name: 'BeginArrow' }),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(target, 'EndArrow', { ...beginArrow, name: 'EndArrow' }),
          current,
        );
        if (beginArrowSize || endArrowSize) {
          current = commandStack.execute(
            createSetCellCommand(
              target,
              'BeginArrowSize',
              endArrowSize ? { ...endArrowSize, name: 'BeginArrowSize' } : undefined,
            ),
            current,
          );
          current = commandStack.execute(
            createSetCellCommand(
              target,
              'EndArrowSize',
              beginArrowSize ? { ...beginArrowSize, name: 'EndArrowSize' } : undefined,
            ),
            current,
          );
        }
      }

      const nextConnects: VConnect[] = page.connects.map((c) => {
        if (!connectorIdSet.has(c.fromSheet)) return c;
        if (c.fromCell === 'BeginX' || c.fromPart === 9) {
          return { ...c, fromCell: 'EndX', fromPart: 12 };
        }
        if (c.fromCell === 'EndX' || c.fromPart === 12) {
          return { ...c, fromCell: 'BeginX', fromPart: 9 };
        }
        return c;
      });

      current = commandStack.execute(createSetConnectsCommand(activePageId, nextConnects), current);
      commandStack.commit();
      commitDoc(current, activePageId, { statusMessage: 'Reversed connector direction.' });
    },

    insertImageShape: (dataUrl, widthIn, heightIn, name) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const pageW = readNumCell({ sheet: page.sheet } as VShape, 'PageWidth', 8.5);
      const pageH = readNumCell({ sheet: page.sheet } as VShape, 'PageHeight', 11);
      const id = getNextShapeId(page);
      const w = Math.max(0.25, widthIn);
      const h = Math.max(0.25, heightIn);
      const shape = createShape({
        id,
        name: name ?? `Picture.${id}`,
        type: 'Foreign',
        pinX: pageW * 0.5,
        pinY: pageH * 0.5,
        width: w,
        height: h,
        fillForegnd: 'none',
        lineColor: 'none',
        lineWeightPt: 0,
      });
      shape.sheet.cells.FillPattern = createCell('FillPattern', 0, { unit: 'NUM', formula: '0' });
      shape.sheet.cells.LinePattern = createCell('LinePattern', 0, { unit: 'NUM', formula: '0' });
      shape.foreignData = {
        foreignType: 'Bitmap',
        dataUrl,
      };
      get().addShape(shape);
      set({ statusMessage: `Inserted picture "${shape.name}".` });
    },

    moveSelectedShapes: (dx, dy, options) => {
      if (dx === 0 && dy === 0) return;
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const mergeKey = options?.mergeKey;
      const commands: Command<VDocument>[] = [];
      const selectedSet = new Set(selectedShapeIds);

      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (!shape) continue;

        const lockX = readBoolCell(doc, shape, 'LockMoveX');
        const lockY = readBoolCell(doc, shape, 'LockMoveY');
        const pageDx = lockX ? 0 : dx;
        const pageDy = lockY ? 0 : dy;
        if (pageDx === 0 && pageDy === 0) continue;

        // Convert page delta into parent-group local delta when moving a sub-shape inside a Group
        const chain = findShapeChain(page.shapes, id);
        let stepX = pageDx;
        let stepY = pageDy;
        if (chain && chain.length > 1) {
          const parentMat = getShapeLocalToPageMatrix(chain.slice(0, -1));
          const det = parentMat.a * parentMat.d - parentMat.b * parentMat.c;
          if (Math.abs(det) > 1e-8) {
            stepX = (parentMat.d * pageDx - parentMat.c * pageDy) / det;
            stepY = (-parentMat.b * pageDx + parentMat.a * pageDy) / det;
          }
        }

        if (isOneDimensionalShape(shape)) {
          const beginConnect = page.connects.find((c) => c.fromSheet === id && c.fromCell === 'BeginX');
          const endConnect = page.connects.find((c) => c.fromSheet === id && c.fromCell === 'EndX');

          if (!beginConnect || !selectedSet.has(beginConnect.toSheet)) {
            if (!beginConnect) {
              if (stepX !== 0 && !isGuarded(shape.sheet.cells.BeginX?.formula)) {
                const bx = readNumCell(shape, 'BeginX', 0) + stepX;
                commands.push(
                  createSetCellCommand(
                    { kind: 'shape', pageId: activePageId, shapeId: id },
                    'BeginX',
                    createCell('BeginX', bx, { unit: 'IN', formula: fmtIn(bx) }),
                    { mergeKey },
                  ),
                );
              }
              if (stepY !== 0 && !isGuarded(shape.sheet.cells.BeginY?.formula)) {
                const by = readNumCell(shape, 'BeginY', 0) + stepY;
                commands.push(
                  createSetCellCommand(
                    { kind: 'shape', pageId: activePageId, shapeId: id },
                    'BeginY',
                    createCell('BeginY', by, { unit: 'IN', formula: fmtIn(by) }),
                    { mergeKey },
                  ),
                );
              }
            }
          }

          if (!endConnect || !selectedSet.has(endConnect.toSheet)) {
            if (!endConnect) {
              if (stepX !== 0 && !isGuarded(shape.sheet.cells.EndX?.formula)) {
                const ex = readNumCell(shape, 'EndX', 0) + stepX;
                commands.push(
                  createSetCellCommand(
                    { kind: 'shape', pageId: activePageId, shapeId: id },
                    'EndX',
                    createCell('EndX', ex, { unit: 'IN', formula: fmtIn(ex) }),
                    { mergeKey },
                  ),
                );
              }
              if (stepY !== 0 && !isGuarded(shape.sheet.cells.EndY?.formula)) {
                const ey = readNumCell(shape, 'EndY', 0) + stepY;
                commands.push(
                  createSetCellCommand(
                    { kind: 'shape', pageId: activePageId, shapeId: id },
                    'EndY',
                    createCell('EndY', ey, { unit: 'IN', formula: fmtIn(ey) }),
                    { mergeKey },
                  ),
                );
              }
            }
          }
          continue;
        }

        if (stepX !== 0 && !isGuarded(shape.sheet.cells.PinX?.formula)) {
          const nextX = readNumCell(shape, 'PinX', 0) + stepX;
          commands.push(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: id },
              'PinX',
              createCell('PinX', nextX, { unit: 'IN', formula: fmtIn(nextX) }),
              { mergeKey },
            ),
          );
        }
        if (stepY !== 0 && !isGuarded(shape.sheet.cells.PinY?.formula)) {
          const nextY = readNumCell(shape, 'PinY', 0) + stepY;
          commands.push(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: id },
              'PinY',
              createCell('PinY', nextY, { unit: 'IN', formula: fmtIn(nextY) }),
              { mergeKey },
            ),
          );
        }
      }

      if (commands.length === 0) return;

      if (commands.length === 1) {
        runCmd(commands[0], activePageId);
        return;
      }

      let current = doc;
      commandStack.beginTransaction('Move Shapes');
      for (const cmd of commands) {
        current = commandStack.execute(cmd, current);
      }
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    resizeShape: (shapeId, patch, options) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const lockW = readBoolCell(doc, shape, 'LockWidth');
      const lockH = readBoolCell(doc, shape, 'LockHeight');
      const lockAspect = readBoolCell(doc, shape, 'LockAspect');
      const curW = readNumCell(shape, 'Width', 1);
      const curH = readNumCell(shape, 'Height', 1);

      let nextW = patch.width !== undefined && !lockW ? Math.max(0.05, patch.width) : undefined;
      let nextH = patch.height !== undefined && !lockH ? Math.max(0.05, patch.height) : undefined;

      if (lockAspect && curW > 0 && curH > 0) {
        const ratio = curW / curH;
        if (nextW !== undefined && nextH === undefined) {
          nextH = lockH ? undefined : Math.max(0.05, nextW / ratio);
        } else if (nextH !== undefined && nextW === undefined) {
          nextW = lockW ? undefined : Math.max(0.05, nextH * ratio);
        } else if (nextW !== undefined && nextH !== undefined) {
          nextH = Math.max(0.05, nextW / ratio);
        }
      }

      // Drop the pin shift on locked axes (e.g. LockWidth racks dragged by a corner handle)
      let adjPinX = patch.pinX;
      let adjPinY = patch.pinY;
      {
        const ang = readNumCell(shape, 'Angle', 0);
        const c0 = Math.cos(ang);
        const s0 = Math.sin(ang);
        const dxp = (patch.pinX ?? readNumCell(shape, 'PinX', 0)) - readNumCell(shape, 'PinX', 0);
        const dyp = (patch.pinY ?? readNumCell(shape, 'PinY', 0)) - readNumCell(shape, 'PinY', 0);
        let lx = dxp * c0 + dyp * s0;
        let ly = -dxp * s0 + dyp * c0;
        if (nextW === undefined) lx = 0;
        if (nextH === undefined) ly = 0;
        if (patch.pinX !== undefined) adjPinX = readNumCell(shape, 'PinX', 0) + lx * c0 - ly * s0;
        if (patch.pinY !== undefined) adjPinY = readNumCell(shape, 'PinY', 0) + lx * s0 + ly * c0;
      }

      const mergeKey = options?.mergeKey;
      const cmds: Command<VDocument>[] = [];
      const target = { kind: 'shape' as const, pageId: activePageId, shapeId };
      const clonedRowKeys = new Set<string>();
      let usedSetAtRef = false;
      const curPinX = readNumCell(shape, 'PinX', 0);
      const curPinY = readNumCell(shape, 'PinY', 0);

      const pushSetAtRefCommand = (axis: 'Width' | 'Height', nextVal: number): boolean => {
        const setTarget = evaluateSetAtRefWrite(doc, page, shape, axis, nextVal);
        if (!setTarget) return false;
        const targetShape = findShapeRecursive(page.shapes, setTarget.shapeId);
        if (!targetShape) return false;

        let effectiveRowKey = setTarget.rowKey;
        let existingCell = resolveShapeCell(
          doc,
          targetShape,
          setTarget.cellName,
          setTarget.sectionKey,
          setTarget.rowKey,
        )?.cell;

        if (setTarget.sectionKey !== undefined && setTarget.rowKey !== undefined) {
          const localSec = targetShape.sheet.sections[setTarget.sectionKey];
          const localRow = findLocalRowMatch(localSec, setTarget.rowKey);
          if (localRow) {
            effectiveRowKey =
              typeof setTarget.rowKey === 'number'
                ? (localRow.index ?? setTarget.rowKey)
                : (localRow.name ?? setTarget.rowKey);
            existingCell = localRow.cells[setTarget.cellName] ?? existingCell;
          } else {
            const masterRow = findEffectiveMasterRow(
              doc,
              targetShape,
              setTarget.sectionKey,
              setTarget.rowKey,
            );
            if (masterRow) {
              effectiveRowKey =
                typeof setTarget.rowKey === 'number'
                  ? (masterRow.index ?? setTarget.rowKey)
                  : (masterRow.name ?? setTarget.rowKey);
              existingCell = masterRow.cells[setTarget.cellName] ?? existingCell;
              const rowCacheKey = `${setTarget.shapeId}!${setTarget.sectionKey}.${String(effectiveRowKey)}`;
              if (!clonedRowKeys.has(rowCacheKey)) {
                clonedRowKeys.add(rowCacheKey);
                cmds.push(
                  createCloneMasterRowCommand(
                    activePageId,
                    setTarget.shapeId,
                    setTarget.sectionKey,
                    masterRow,
                    `Clone ${setTarget.sectionKey} Row`,
                  ),
                );
              }
            }
          }
        }

        const unit = existingCell?.unit ?? (setTarget.sectionKey === undefined ? 'IN' : 'NUM');
        let clampedVal = setTarget.computedValue;
        if (
          setTarget.sectionKey === 'User' &&
          typeof setTarget.rowKey === 'string'
        ) {
          const minV = resolveShapeCell(doc, targetShape, 'Value', 'User', `Min${setTarget.rowKey}`)?.cell
            .numericValue;
          const maxV = resolveShapeCell(doc, targetShape, 'Value', 'User', `Max${setTarget.rowKey}`)?.cell
            .numericValue;
          if (typeof minV === 'number' && Number.isFinite(minV)) clampedVal = Math.max(minV, clampedVal);
          if (typeof maxV === 'number' && Number.isFinite(maxV)) clampedVal = Math.min(maxV, clampedVal);
          clampedVal = Math.round(clampedVal);
          usedSetAtRef = true;
        }
        const roundedVal = roundNum(clampedVal);
        const formulaStr =
          unit.toUpperCase() === 'IN' ? fmtIn(roundedVal) : String(roundedVal);
        cmds.push(
          createSetCellCommand(
            {
              kind: 'shape',
              pageId: activePageId,
              shapeId: setTarget.shapeId,
              ...(setTarget.sectionKey !== undefined ? { sectionKey: setTarget.sectionKey } : {}),
              ...(effectiveRowKey !== undefined ? { rowKey: effectiveRowKey } : {}),
            },
            setTarget.cellName,
            createCell(setTarget.cellName, roundedVal, {
              unit,
              numericValue: roundedVal,
              formula: formulaStr,
            }),
            { mergeKey },
          ),
        );
        return true;
      };

      if (adjPinX !== undefined && !isGuarded(shape.sheet.cells.PinX?.formula)) {
        cmds.push(
          createSetCellCommand(target, 'PinX', createCell('PinX', adjPinX, { unit: 'IN', formula: fmtIn(adjPinX) }), {
            mergeKey,
          }),
        );
      }
      if (adjPinY !== undefined && !isGuarded(shape.sheet.cells.PinY?.formula)) {
        cmds.push(
          createSetCellCommand(target, 'PinY', createCell('PinY', adjPinY, { unit: 'IN', formula: fmtIn(adjPinY) }), {
            mergeKey,
          }),
        );
      }
      if (nextW !== undefined) {
        if (!pushSetAtRefCommand('Width', nextW) && !isGuarded(shape.sheet.cells.Width?.formula)) {
          cmds.push(
            createSetCellCommand(target, 'Width', createCell('Width', nextW, { unit: 'IN', formula: fmtIn(nextW) }), {
              mergeKey,
            }),
          );
        }
      }
      if (nextH !== undefined) {
        if (!pushSetAtRefCommand('Height', nextH) && !isGuarded(shape.sheet.cells.Height?.formula)) {
          cmds.push(
            createSetCellCommand(target, 'Height', createCell('Height', nextH, { unit: 'IN', formula: fmtIn(nextH) }), {
              mergeKey,
            }),
          );
        }
      }

      if (cmds.length === 0) return;

      let current = doc;
      if (cmds.length === 1) {
        current = commandStack.execute(cmds[0], current);
      } else {
        commandStack.beginTransaction('Resize Shape');
        for (const cmd of cmds) {
          current = commandStack.execute(cmd, current);
        }
        commandStack.commit();
      }
      commitDoc(current, activePageId);

      // Clamped SETATREF resize: re-anchor the opposite edge using the actual size.
      if (usedSetAtRef && (adjPinX !== undefined || adjPinY !== undefined)) {
        const s2doc = get().doc;
        const p2 = getPageById(s2doc, activePageId);
        const s2 = p2 ? findShapeRecursive(p2.shapes, shapeId) : undefined;
        if (s2) {
          const aw = readNumCell(s2, 'Width', curW);
          const ah = readNumCell(s2, 'Height', curH);
          const fx = nextW !== undefined && Math.abs(nextW - curW) > 1e-9 ? (aw - curW) / (nextW - curW) : 1;
          const fy = nextH !== undefined && Math.abs(nextH - curH) > 1e-9 ? (ah - curH) / (nextH - curH) : 1;
          const f = Math.abs(fx - 1) > 1e-6 ? fx : fy;
          if (Math.abs(f - 1) > 1e-6 && Number.isFinite(f)) {
            const fixX = adjPinX !== undefined ? curPinX + (adjPinX - curPinX) * f : undefined;
            const fixY = adjPinY !== undefined ? curPinY + (adjPinY - curPinY) * f : undefined;
            const fixCmds: Command<VDocument>[] = [];
            if (fixX !== undefined && !isGuarded(shape.sheet.cells.PinX?.formula)) {
              fixCmds.push(createSetCellCommand(target, 'PinX', createCell('PinX', fixX, { unit: 'IN', formula: fmtIn(fixX) }), { mergeKey }));
            }
            if (fixY !== undefined && !isGuarded(shape.sheet.cells.PinY?.formula)) {
              fixCmds.push(createSetCellCommand(target, 'PinY', createCell('PinY', fixY, { unit: 'IN', formula: fmtIn(fixY) }), { mergeKey }));
            }
            let cur2 = s2doc;
            for (const c of fixCmds) cur2 = commandStack.execute(c, cur2);
            if (fixCmds.length > 0) commitDoc(cur2, activePageId);
          }
        }
      }
    },

    rotateShape: (shapeId, angleRad, options) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;
      if (readBoolCell(doc, shape, 'LockRotate') || isGuarded(shape.sheet.cells.Angle?.formula)) {
        return;
      }

      runCmd(
        createSetCellCommand(
          { kind: 'shape', pageId: activePageId, shapeId },
          'Angle',
          createCell('Angle', angleRad, { unit: 'RAD', formula: fmtRad(angleRad) }),
          { label: 'Rotate Shape', mergeKey: options?.mergeKey },
        ),
        activePageId,
      );
    },

    updateConnectorEndpoint: (shapeId, endpoint, point, glue, options) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const xCellName = endpoint === 'begin' ? 'BeginX' : 'EndX';
      const yCellName = endpoint === 'begin' ? 'BeginY' : 'EndY';
      const fromPart = endpoint === 'begin' ? 9 : 12;
      const mergeKey = options?.mergeKey;

      let xFormula = fmtIn(point.x);
      let yFormula = fmtIn(point.y);
      let nextConnects = page.connects.filter(
        (c) => !(c.fromSheet === shapeId && c.fromCell === xCellName),
      );

      if (glue) {
        if (glue.kind === 'connectionPoint') {
          const match = /(\d+)$/.exec(glue.toCell);
          const idx = match ? Number(match[1]) : Math.max(1, glue.toPart - 100);
          const parFormula = `PAR(PNT(Sheet.${glue.shapeId}!Connections.X${idx},Sheet.${glue.shapeId}!Connections.Y${idx}))`;
          xFormula = parFormula;
          yFormula = parFormula;
        } else if (glue.kind === 'vertex') {
          const fx = Number((glue.localRatio?.x ?? 0).toFixed(4));
          const fy = Number((glue.localRatio?.y ?? 0).toFixed(4));
          const xRef = fx === 0 ? '0 in' : `Sheet.${glue.shapeId}!Width*${fx}`;
          const yRef = fy === 0 ? '0 in' : `Sheet.${glue.shapeId}!Height*${fy}`;
          const parFormula = `PAR(PNT(${xRef},${yRef}))`;
          xFormula = parFormula;
          yFormula = parFormula;
        } else {
          const parFormula = `PAR(PNT(Sheet.${glue.shapeId}!LocPinX,Sheet.${glue.shapeId}!LocPinY))`;
          xFormula = parFormula;
          yFormula = parFormula;
        }

        nextConnects = [
          ...nextConnects,
          {
            fromSheet: shapeId,
            fromCell: xCellName,
            fromPart,
            toSheet: glue.shapeId,
            toCell: glue.toCell,
            toPart: glue.toPart,
          },
        ];
      }

      const target = { kind: 'shape' as const, pageId: activePageId, shapeId };
      let current = doc;
      commandStack.beginTransaction(`Update Connector ${endpoint === 'begin' ? 'Begin' : 'End'}`);
      current = commandStack.execute(
        createSetCellCommand(
          target,
          xCellName,
          createCell(xCellName, point.x, { unit: 'IN', formula: xFormula }),
          { mergeKey },
        ),
        current,
      );
      current = commandStack.execute(
        createSetCellCommand(
          target,
          yCellName,
          createCell(yCellName, point.y, { unit: 'IN', formula: yFormula }),
          { mergeKey },
        ),
        current,
      );
      current = commandStack.execute(
        createSetConnectsCommand(activePageId, nextConnects),
        current,
      );
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    updateConnectorWaypoints: (shapeId, waypoints, options) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const serialized = waypoints
        .map((p) => `${Number(p.x.toFixed(4))},${Number(p.y.toFixed(4))}`)
        .join(';');

      runCmd(
        createSetCellCommand(
          {
            kind: 'shape',
            pageId: activePageId,
            shapeId,
            sectionKey: 'User',
            rowKey: 'RouteWaypoints',
          },
          'Value',
          createCell('Value', serialized, { unit: 'STR' }),
          {
            label: 'Update Connector Route',
            mergeKey: options?.mergeKey,
          },
        ),
        activePageId,
      );
    },

    resetConnectorRoute: (shapeId) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      const userSection = shape?.sheet.sections.User;
      if (!shape || !userSection) return;
      if (!userSection.rows.some((r) => r.name === 'RouteWaypoints')) return;

      const prevSection = structuredClone(userSection);
      const cmd: Command<VDocument> = {
        label: 'Reset Connector Route',
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          const sec = targetShape?.sheet.sections.User;
          if (!sec) return d;
          sec.rows = sec.rows.filter((r) => r.name !== 'RouteWaypoints');
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          targetShape.sheet.sections.User = structuredClone(prevSection);
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    resetConnectorTextPosition: (shapeId) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const hasPrevTxtPinX = Object.prototype.hasOwnProperty.call(shape.sheet.cells, 'TxtPinX');
      const hasPrevTxtPinY = Object.prototype.hasOwnProperty.call(shape.sheet.cells, 'TxtPinY');
      const normFormula = (cell: VCell | undefined): string =>
        (cell?.formula ?? '').replace(/\s+/g, '').toLowerCase();
      const isDefaultX = !hasPrevTxtPinX || normFormula(shape.sheet.cells.TxtPinX) === 'width*0.5';
      const isDefaultY = !hasPrevTxtPinY || normFormula(shape.sheet.cells.TxtPinY) === 'height*0.5';
      if (isDefaultX && isDefaultY) return;

      const prevTxtPinX = hasPrevTxtPinX ? structuredClone(shape.sheet.cells.TxtPinX) : undefined;
      const prevTxtPinY = hasPrevTxtPinY ? structuredClone(shape.sheet.cells.TxtPinY) : undefined;

      const cmd: Command<VDocument> = {
        label: 'Reset Connector Text Position',
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          delete targetShape.sheet.cells.TxtPinX;
          delete targetShape.sheet.cells.TxtPinY;
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          if (prevTxtPinX !== undefined) {
            targetShape.sheet.cells.TxtPinX = structuredClone(prevTxtPinX);
          } else {
            delete targetShape.sheet.cells.TxtPinX;
          }
          if (prevTxtPinY !== undefined) {
            targetShape.sheet.cells.TxtPinY = structuredClone(prevTxtPinY);
          } else {
            delete targetShape.sheet.cells.TxtPinY;
          }
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    updateShapeCell: (shapeId, cellName, rawValue, options) => {
      const { activePageId } = get();
      const trimmed = rawValue.trim();
      const num = Number(trimmed);
      const isNumeric = trimmed !== '' && Number.isFinite(num);
      const cell = createCell(cellName, isNumeric ? num : rawValue, {
        numericValue: isNumeric ? num : undefined,
        unit: options?.unit,
        formula: options?.formula ?? rawValue,
      });

      runCmd(
        createSetCellCommand(
          {
            kind: 'shape',
            pageId: activePageId,
            shapeId,
            sectionKey: options?.sectionKey,
            rowKey: options?.rowKey,
          },
          cellName,
          cell,
          { mergeKey: options?.mergeKey },
        ),
        activePageId,
      );
    },

    batchUpdateShapeCells: (label, patches) => {
      if (patches.length === 0) return;
      const { activePageId } = get();

      const grouped = new Map<number, BatchShapeCellPatch[]>();
      for (const patch of patches) {
        const list = grouped.get(patch.shapeId);
        if (list) {
          list.push(patch);
        } else {
          grouped.set(patch.shapeId, [patch]);
        }
      }

      interface BatchUndoEntry {
        shapeId: number;
        sectionKey?: string;
        rowKey?: string | number;
        cellName: string;
        prevCell: VCell | undefined;
        existed: boolean;
        createdSection: boolean;
        createdRow: boolean;
      }

      let captured = false;
      const undoEntries: BatchUndoEntry[] = [];

      const cmd: Command<VDocument> = {
        label,
        timestamp: Date.now(),
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const shapeMap = buildShapeMapRecursive(nextPage.shapes);

          for (const [shapeId, shapePatches] of grouped) {
            const shape = shapeMap.get(shapeId);
            if (!shape) continue;

            for (const patch of shapePatches) {
              const trimmed = patch.rawValue.trim();
              const num = Number(trimmed);
              const isNumeric = trimmed !== '' && Number.isFinite(num);
              const nextCell = createCell(patch.cellName, isNumeric ? num : patch.rawValue, {
                numericValue: isNumeric ? num : undefined,
                unit: patch.unit,
                formula: patch.formula ?? patch.rawValue,
              });

              if (patch.sectionKey === undefined) {
                if (!captured) {
                  const existed = Object.prototype.hasOwnProperty.call(
                    shape.sheet.cells,
                    patch.cellName,
                  );
                  undoEntries.push({
                    shapeId,
                    cellName: patch.cellName,
                    existed,
                    prevCell: existed ? structuredClone(shape.sheet.cells[patch.cellName]) : undefined,
                    createdSection: false,
                    createdRow: false,
                  });
                }
                shape.sheet.cells[patch.cellName] = nextCell;
                continue;
              }

              let sec = shape.sheet.sections[patch.sectionKey];
              const createdSection = !sec;
              if (!sec) {
                sec = {
                  ...parseBatchSectionKey(patch.sectionKey),
                  cells: {},
                  rows: [],
                };
                shape.sheet.sections[patch.sectionKey] = sec;
              }

              if (patch.rowKey === undefined) {
                if (!captured) {
                  const existed = Object.prototype.hasOwnProperty.call(sec.cells, patch.cellName);
                  undoEntries.push({
                    shapeId,
                    sectionKey: patch.sectionKey,
                    cellName: patch.cellName,
                    existed,
                    prevCell: existed ? structuredClone(sec.cells[patch.cellName]) : undefined,
                    createdSection,
                    createdRow: false,
                  });
                }
                sec.cells[patch.cellName] = nextCell;
                continue;
              }

              let rowIdx = findBatchRowIndex(sec.rows, patch.rowKey);
              const createdRow = rowIdx === -1;
              if (createdRow) {
                const newRow: VRow = {
                  ...(typeof patch.rowKey === 'number'
                    ? { index: patch.rowKey }
                    : { name: patch.rowKey }),
                  cells: {},
                };
                sec.rows.push(newRow);
                rowIdx = sec.rows.length - 1;
              }

              const row = sec.rows[rowIdx];
              if (!captured) {
                const existed = Object.prototype.hasOwnProperty.call(row.cells, patch.cellName);
                undoEntries.push({
                  shapeId,
                  sectionKey: patch.sectionKey,
                  rowKey: patch.rowKey,
                  cellName: patch.cellName,
                  existed,
                  prevCell: existed ? structuredClone(row.cells[patch.cellName]) : undefined,
                  createdSection,
                  createdRow,
                });
              }
              row.cells[patch.cellName] = nextCell;
            }
          }

          captured = true;
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const shapeMap = buildShapeMapRecursive(nextPage.shapes);

          for (let i = undoEntries.length - 1; i >= 0; i -= 1) {
            const entry = undoEntries[i];
            const shape = shapeMap.get(entry.shapeId);
            if (!shape) continue;

            if (entry.sectionKey === undefined) {
              if (entry.existed && entry.prevCell) {
                shape.sheet.cells[entry.cellName] = structuredClone(entry.prevCell);
              } else {
                delete shape.sheet.cells[entry.cellName];
              }
              continue;
            }

            if (entry.createdSection) {
              delete shape.sheet.sections[entry.sectionKey];
              continue;
            }

            const sec = shape.sheet.sections[entry.sectionKey];
            if (!sec) continue;

            if (entry.rowKey === undefined) {
              if (entry.existed && entry.prevCell) {
                sec.cells[entry.cellName] = structuredClone(entry.prevCell);
              } else {
                delete sec.cells[entry.cellName];
              }
              continue;
            }

            const rowIdx = findBatchRowIndex(sec.rows, entry.rowKey);
            if (rowIdx === -1) continue;

            if (entry.createdRow) {
              sec.rows.splice(rowIdx, 1);
            } else if (entry.existed && entry.prevCell) {
              sec.rows[rowIdx].cells[entry.cellName] = structuredClone(entry.prevCell);
            } else {
              delete sec.rows[rowIdx].cells[entry.cellName];
            }
          }

          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    updateSelectedCell: (cellName, rawValue, formula) => {
      const { selectedShapeIds } = get();
      if (selectedShapeIds.length === 0) return;
      get().updateShapeCell(selectedShapeIds[0], cellName, rawValue, { formula });
    },

    executeShapeAction: (shapeId, actionRowKey) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const res = runShapeActionCore(doc, page, shape, actionRowKey);
      if (!res) return;

      const label = res.menuLabel || String(actionRowKey);
      if (res.patches.length === 0) {
        set({ statusMessage: `Executed "${label}" on "${shape.name}".` });
        return;
      }

      let current = doc;
      const clonedRowKeys = new Set<string>();
      commandStack.beginTransaction(`Run Action: ${label}`);

      for (const patch of res.patches) {
        const currentPage = getPageById(current, activePageId);
        const targetShape = currentPage
          ? findShapeRecursive(currentPage.shapes, patch.shapeId)
          : undefined;
        let effectiveRowKey = patch.rowKey;

        if (patch.sectionKey !== undefined && patch.rowKey !== undefined && targetShape) {
          const localSec = targetShape.sheet.sections[patch.sectionKey];
          const localRow = findLocalRowMatch(localSec, patch.rowKey);
          if (localRow) {
            effectiveRowKey =
              typeof patch.rowKey === 'number'
                ? (localRow.index ?? patch.rowKey)
                : (localRow.name ?? patch.rowKey);
          } else if (patch.clonedFromMasterRow) {
            effectiveRowKey =
              typeof patch.rowKey === 'number'
                ? (patch.clonedFromMasterRow.index ?? patch.rowKey)
                : (patch.clonedFromMasterRow.name ?? patch.rowKey);
            const rowCacheKey = `${patch.shapeId}!${patch.sectionKey}.${String(effectiveRowKey)}`;
            if (!clonedRowKeys.has(rowCacheKey)) {
              clonedRowKeys.add(rowCacheKey);
              current = commandStack.execute(
                createCloneMasterRowCommand(
                  activePageId,
                  patch.shapeId,
                  patch.sectionKey,
                  patch.clonedFromMasterRow,
                  `Clone ${patch.sectionKey} Row`,
                ),
                current,
              );
            }
          }
        }

        current = commandStack.execute(
          createSetCellCommand(
            {
              kind: 'shape',
              pageId: activePageId,
              shapeId: patch.shapeId,
              ...(patch.sectionKey !== undefined ? { sectionKey: patch.sectionKey } : {}),
              ...(effectiveRowKey !== undefined ? { rowKey: effectiveRowKey } : {}),
            },
            patch.cellName,
            patch.cell,
          ),
          current,
        );
      }

      commandStack.commit();
      commitDoc(current, activePageId, {
        statusMessage: `Executed "${label}" on "${shape.name}".`,
      });
    },

    updateUserCell: (shapeId, rowName, rawValue) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const localRow = findLocalRowMatch(shape.sheet.sections.User, rowName);
      const masterRow = localRow
        ? undefined
        : findEffectiveMasterRow(doc, shape, 'User', rowName);
      const existingRow = localRow ?? masterRow;
      const effectiveRowName = existingRow?.name ?? rowName;
      const existingUnit = existingRow?.cells.Value?.unit;

      const trimmed = rawValue.trim();
      const upper = trimmed.toUpperCase();
      let nextCell: VCell;
      if (upper === 'TRUE' || upper === 'FALSE') {
        const boolNum = upper === 'TRUE' ? 1 : 0;
        nextCell = createCell('Value', boolNum, {
          unit: 'BOOL',
          numericValue: boolNum,
          formula: upper,
        });
      } else if (trimmed !== '' && Number.isFinite(Number(trimmed))) {
        const numVal = Number(trimmed);
        const unitUpper = (existingUnit ?? '').toUpperCase();
        const isBoolUnit = unitUpper === 'BOOL';
        const isInUnit = unitUpper === 'IN';
        nextCell = createCell('Value', numVal, {
          unit: isBoolUnit ? 'BOOL' : (existingUnit ?? 'NUM'),
          numericValue: numVal,
          formula: isBoolUnit ? (numVal !== 0 ? 'TRUE' : 'FALSE') : isInUnit ? fmtIn(numVal) : String(numVal),
        });
      } else {
        nextCell = createCell('Value', rawValue, {
          unit: 'STR',
        });
      }

      const target = {
        kind: 'shape' as const,
        pageId: activePageId,
        shapeId,
        sectionKey: 'User',
        rowKey: effectiveRowName,
      };

      if (!localRow && masterRow) {
        let current = doc;
        commandStack.beginTransaction(`Update User.${effectiveRowName}`);
        current = commandStack.execute(
          createCloneMasterRowCommand(
            activePageId,
            shapeId,
            'User',
            masterRow,
            `Clone User.${effectiveRowName}`,
          ),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(target, 'Value', nextCell),
          current,
        );
        commandStack.commit();
        commitDoc(current, activePageId);
        return;
      }

      runCmd(
        createSetCellCommand(target, 'Value', nextCell, {
          label: `Update User.${effectiveRowName}`,
        }),
        activePageId,
      );
    },

    updateShapeText: (shapeId, text) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;
      if (readBoolCell(doc, shape, 'LockTextEdit')) return;

      runCmd(
        createUpdateTextCommand(activePageId, shapeId, text === '' ? undefined : [{ text, cp: 0, pp: 0 }]),
        activePageId,
      );
    },

    updateShapeRichText: (shapeId, runs) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;
      if (readBoolCell(doc, shape, 'LockTextEdit')) return;

      const nextRunsSnapshot = runs.length === 0 ? undefined : structuredClone(runs);
      let captured = false;
      let prevText: VTextRun[] | undefined;

      const cmd: Command<VDocument> = {
        label: 'Edit Rich Text',
        timestamp: Date.now(),
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          if (!captured) {
            captured = true;
            prevText = targetShape.text ? structuredClone(targetShape.text) : undefined;
          }
          if (nextRunsSnapshot === undefined) {
            delete targetShape.text;
          } else {
            targetShape.text = structuredClone(nextRunsSnapshot);
          }
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          if (prevText === undefined) {
            delete targetShape.text;
          } else {
            targetShape.text = structuredClone(prevText);
          }
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    formatShapeTextRange: (shapeId, start, end, patch) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;
      if (readBoolCell(doc, shape, 'LockTextEdit')) return;

      const { runs, charRows } = applyCharFormatToShapeRange(doc, shape, start, end, patch);
      const nextCharRowsSnapshot = structuredClone(charRows);
      const nextRunsSnapshot = runs.length === 0 ? undefined : structuredClone(runs);

      let captured = false;
      let prevCharSection: VSection | undefined;
      let prevText: VTextRun[] | undefined;

      const cmd: Command<VDocument> = {
        label: 'Format Text',
        timestamp: Date.now(),
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          if (!captured) {
            captured = true;
            prevCharSection = targetShape.sheet.sections.Character
              ? structuredClone(targetShape.sheet.sections.Character)
              : undefined;
            prevText = targetShape.text ? structuredClone(targetShape.text) : undefined;
          }
          const existingChar = targetShape.sheet.sections.Character;
          targetShape.sheet.sections.Character = {
            name: 'Character',
            ...(existingChar?.index !== undefined ? { index: existingChar.index } : {}),
            cells: existingChar ? structuredClone(existingChar.cells) : {},
            rows: structuredClone(nextCharRowsSnapshot),
          };
          if (nextRunsSnapshot !== undefined) {
            targetShape.text = structuredClone(nextRunsSnapshot);
          } else if (prevText !== undefined) {
            delete targetShape.text;
          }
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          if (prevCharSection !== undefined) {
            targetShape.sheet.sections.Character = structuredClone(prevCharSection);
          } else {
            delete targetShape.sheet.sections.Character;
          }
          if (prevText !== undefined) {
            targetShape.text = structuredClone(prevText);
          } else {
            delete targetShape.text;
          }
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    setSelectedTextDirection: (mode, customDeg) => {
      const { doc, activePageId, selectedShapeIds } = get();
      if (selectedShapeIds.length === 0) return;
      const page = getPageById(doc, activePageId);
      if (!page) return;

      let current = doc;
      commandStack.beginTransaction('Change Text Direction');

      for (const shapeId of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, shapeId);
        if (!shape) continue;

        let targetDeg = 0;
        if (mode === 'horizontal') {
          if (isOneDimensionalShape(shape)) {
            const shapeAngleRad = resolveShapeCell(doc, shape, 'Angle')?.cell.numericValue ??
              readNumCell(shape, 'Angle', 0);
            targetDeg = -(shapeAngleRad * 180) / Math.PI;
          } else {
            targetDeg = 0;
          }
        } else if (mode === 'followLine') {
          targetDeg = 0;
        } else if (mode === 'rot90') {
          targetDeg = 90;
        } else if (mode === 'rot270') {
          targetDeg = 270;
        } else if (mode === 'rot180') {
          targetDeg = 180;
        } else if (mode === 'stacked') {
          targetDeg = 0;
        } else {
          targetDeg = Number.isFinite(customDeg) ? (customDeg as number) : 0;
        }

        const degRounded = roundNum(targetDeg);
        const radRounded = roundNum((degRounded * Math.PI) / 180);

        current = commandStack.execute(
          createSetCellCommand(
            { kind: 'shape', pageId: activePageId, shapeId },
            'TxtAngle',
            createCell('TxtAngle', radRounded, {
              unit: 'DEG',
              formula: `${degRounded} deg`,
            }),
          ),
          current,
        );

        const existingUserRow = findLocalRowMatch(shape.sheet.sections.User, 'TextDirection');
        if (mode === 'stacked') {
          if (existingUserRow) {
            current = commandStack.execute(
              createSetCellCommand(
                {
                  kind: 'shape',
                  pageId: activePageId,
                  shapeId,
                  sectionKey: 'User',
                  rowKey: existingUserRow.name ?? existingUserRow.index,
                },
                'Value',
                createCell('Value', 'stacked', { unit: 'STR', formula: '"stacked"' }),
              ),
              current,
            );
          } else {
            const existingUserSec = shape.sheet.sections.User;
            const nextIdx = existingUserSec
              ? existingUserSec.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0) + 1
              : 1;
            const userRow: VRow = {
              index: nextIdx,
              name: 'TextDirection',
              type: 'User',
              cells: {
                Value: createCell('Value', 'stacked', { unit: 'STR', formula: '"stacked"' }),
                Prompt: createCell('Prompt', '', { unit: 'STR' }),
              },
            };
            current = commandStack.execute(
              createCloneMasterRowCommand(
                activePageId,
                shapeId,
                'User',
                userRow,
                'Set Stacked Text Direction',
              ),
              current,
            );
          }
        } else if (existingUserRow) {
          current = commandStack.execute(
            createSetCellCommand(
              {
                kind: 'shape',
                pageId: activePageId,
                shapeId,
                sectionKey: 'User',
                rowKey: existingUserRow.name ?? existingUserRow.index,
              },
              'Value',
              createCell('Value', '', { unit: 'STR', formula: '""' }),
            ),
            current,
          );
        }
      }

      commandStack.commit();
      commitDoc(current, activePageId);
    },

    setSelectedTextBackground: (color, transparencyPct) => {
      const { doc, activePageId, selectedShapeIds } = get();
      if (selectedShapeIds.length === 0) return;
      const page = getPageById(doc, activePageId);
      if (!page) return;

      let current = doc;
      commandStack.beginTransaction('Change Text Background');

      for (const shapeId of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, shapeId);
        if (!shape) continue;

        if (color === null) {
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId },
              'TextBkgnd',
              createCell('TextBkgnd', 0, {
                numericValue: 0,
                unit: 'NUM',
                formula: '0',
              }),
            ),
            current,
          );
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId },
              'TextBkgndTrans',
              createCell('TextBkgndTrans', 0, {
                numericValue: 0,
                unit: 'PER',
                formula: '0%',
              }),
            ),
            current,
          );
        } else {
          const trimmed = color.trim();
          if (!trimmed) continue;
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId },
              'TextBkgnd',
              createCell('TextBkgnd', trimmed, {
                unit: 'COLOR',
                formula: trimmed,
              }),
            ),
            current,
          );
          if (transparencyPct !== undefined && Number.isFinite(transparencyPct)) {
            const pct = Math.min(100, Math.max(0, Math.round(transparencyPct)));
            const frac = pct / 100;
            current = commandStack.execute(
              createSetCellCommand(
                { kind: 'shape', pageId: activePageId, shapeId },
                'TextBkgndTrans',
                createCell('TextBkgndTrans', frac, {
                  numericValue: frac,
                  unit: 'PER',
                  formula: `${pct}%`,
                }),
              ),
              current,
            );
          }
        }
      }

      commandStack.commit();
      commitDoc(current, activePageId);
    },

    addConnectionPoint: (shapeId, localX, localY) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const existing = shape.sheet.sections.Connection;
      const maxIndex = existing
        ? existing.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0)
        : 0;
      const nextIndex = maxIndex + 1;
      const row: VRow = {
        index: nextIndex,
        name: `Row_${nextIndex}`,
        type: 'Connection',
        cells: {
          X: createCell('X', localX, { unit: 'IN', formula: fmtIn(localX) }),
          Y: createCell('Y', localY, { unit: 'IN', formula: fmtIn(localY) }),
          DirX: createCell('DirX', 0, { unit: 'NUM' }),
          DirY: createCell('DirY', 0, { unit: 'NUM' }),
          Type: createCell('Type', 0, { unit: 'NUM' }),
          AutoGen: createCell('AutoGen', 0, { unit: 'BOOL' }),
          Prompt: createCell('Prompt', '', { unit: 'STR' }),
        },
      };
      get().addSectionRow(shapeId, 'Connection', row);
    },

    selectConnectionPoint: (cp) => {
      if (cp) {
        set({ selectedConnectionPoint: cp, selectedShapeIds: [cp.shapeId] });
      } else {
        set({ selectedConnectionPoint: null });
      }
    },

    deleteSelectedConnectionPoint: () => {
      const cp = get().selectedConnectionPoint;
      if (!cp) return;
      const rowKey = cp.rowName ?? cp.rowIndex;
      get().deleteSectionRow(cp.shapeId, 'Connection', rowKey);
      set({
        selectedConnectionPoint: null,
        statusMessage: 'Deleted connection point.',
      });
    },

    moveConnectionPoint: (shapeId, rowKey, localX, localY, options) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const width = readNumCell(shape, 'Width', 0);
      const height = readNumCell(shape, 'Height', 0);
      const snappedX = snapParametricAxis(localX, width, 'Width');
      const snappedY = snapParametricAxis(localY, height, 'Height');
      const mergeKey = options?.mergeKey;
      const target = {
        kind: 'shape' as const,
        pageId: activePageId,
        shapeId,
        sectionKey: 'Connection',
        rowKey,
      };

      let current = doc;
      commandStack.beginTransaction('Move Connection Point');
      current = commandStack.execute(
        createSetCellCommand(
          target,
          'X',
          createCell('X', snappedX.value, { unit: 'IN', formula: snappedX.formula }),
          { mergeKey: mergeKey ? `${mergeKey}-x` : undefined },
        ),
        current,
      );
      current = commandStack.execute(
        createSetCellCommand(
          target,
          'Y',
          createCell('Y', snappedY.value, { unit: 'IN', formula: snappedY.formula }),
          { mergeKey: mergeKey ? `${mergeKey}-y` : undefined },
        ),
        current,
      );
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    // -----------------------------------------------------------------------
    // Shape Data & Sections
    // -----------------------------------------------------------------------
    addShapeDataRow: (shapeId, name, label, typeCode, value, format, prompt) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const existing = shape.sheet.sections.Property;
      const nextIndex = existing
        ? existing.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0) + 1
        : 1;

      const row: VRow = {
        index: nextIndex,
        name,
        type: 'Row',
        cells: {
          Label: createCell('Label', label, { unit: 'STR' }),
          Type: createCell('Type', typeCode, { unit: 'NUM' }),
          Value: createCell('Value', value, {
            unit: typeCode === 2 ? 'NUM' : typeCode === 7 ? 'CY' : 'STR',
          }),
          Format: createCell('Format', format ?? '', { unit: 'STR' }),
          Prompt: createCell('Prompt', prompt ?? '', { unit: 'STR' }),
        },
      };
      get().addSectionRow(shapeId, 'Property', row);
    },

    updateShapeDataValue: (shapeId, rowName, value) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const localRow = findLocalRowMatch(shape.sheet.sections.Property, rowName);
      const masterRow = localRow
        ? undefined
        : findEffectiveMasterRow(doc, shape, 'Property', rowName);
      const existingRow = localRow ?? masterRow;
      const effectiveRowName = existingRow?.name ?? rowName;
      const existingUnit = existingRow?.cells.Value?.unit;
      const typeCell = existingRow?.cells.Type;
      const typeCode =
        typeof typeCell?.numericValue === 'number'
          ? typeCell.numericValue
          : Number(typeCell?.value ?? 0);

      const trimmed = value.trim();
      const num = Number(trimmed);
      const isNumeric = trimmed !== '' && Number.isFinite(num);
      const isStringType =
        typeCode === 0 ||
        typeCode === 1 ||
        typeCode === 4 ||
        typeCode === 5 ||
        typeCode === 6 ||
        existingUnit?.toUpperCase() === 'STR';

      const nextCell = isStringType
        ? createCell('Value', value, { unit: 'STR' })
        : createCell('Value', isNumeric ? num : value, {
            numericValue: isNumeric ? num : undefined,
            unit: existingUnit ?? (typeCode === 2 ? 'NUM' : typeCode === 7 ? 'CY' : undefined),
            ...(isNumeric || /^(true|false)$/i.test(trimmed) ? { formula: value } : {}),
          });

      const target = {
        kind: 'shape' as const,
        pageId: activePageId,
        shapeId,
        sectionKey: 'Property',
        rowKey: effectiveRowName,
      };

      if (!localRow && masterRow) {
        let current = doc;
        commandStack.beginTransaction(`Update Property.${effectiveRowName}`);
        current = commandStack.execute(
          createCloneMasterRowCommand(
            activePageId,
            shapeId,
            'Property',
            masterRow,
            `Clone Property.${effectiveRowName}`,
          ),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(target, 'Value', nextCell),
          current,
        );
        commandStack.commit();
        commitDoc(current, activePageId);
        return;
      }

      runCmd(
        createSetCellCommand(target, 'Value', nextCell, {
          label: `Update Property.${effectiveRowName}`,
        }),
        activePageId,
      );
    },

    deleteShapeDataRow: (shapeId, rowName) => {
      get().deleteSectionRow(shapeId, 'Property', rowName);
    },

    importShapeDataCsv: (csvText, keyColumn) => {
      const parsed = Papa.parse<Record<string, string>>(csvText, {
        header: true,
        skipEmptyLines: true,
      });

      const rows = parsed.data;
      const fields = parsed.meta.fields ?? [];
      if (rows.length === 0 || fields.length === 0) {
        return { matched: 0, updated: 0, rowsParsed: rows.length };
      }

      const effectiveKeyCol = keyColumn ?? fields[0];
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) {
        return { matched: 0, updated: 0, rowsParsed: rows.length };
      }

      const allShapes = findAllShapesRecursive(page.shapes);
      let matched = 0;
      let updated = 0;
      let current = doc;

      commandStack.beginTransaction('Import Shape Data CSV');
      for (const row of rows) {
        const keyVal = (row[effectiveKeyCol] ?? '').trim();
        if (!keyVal) continue;
        const lowerKey = keyVal.toLowerCase();

        const targetShapes = allShapes.filter((shape) => {
          if (String(shape.id) === keyVal) return true;
          if (shape.name.toLowerCase() === lowerKey || shape.nameU.toLowerCase() === lowerKey) return true;
          if (getShapeTextString(shape).trim().toLowerCase() === lowerKey) return true;
          const propSection = shape.sheet.sections.Property;
          if (!propSection) return false;
          return propSection.rows.some(
            (r) => (r.cells.Value?.value ?? '').trim().toLowerCase() === lowerKey,
          );
        });

        if (targetShapes.length === 0) continue;
        matched += targetShapes.length;

        for (const shape of targetShapes) {
          for (const col of fields) {
            if (col === effectiveKeyCol) continue;
            const rawVal = row[col] ?? '';
            const safeName = col.replace(/[^A-Za-z0-9_]/g, '_') || col;
            const num = Number(rawVal);
            const isNum = rawVal.trim() !== '' && Number.isFinite(num);
            current = commandStack.execute(
              createSetCellCommand(
                { kind: 'shape', pageId: activePageId, shapeId: shape.id, sectionKey: 'Property', rowKey: safeName },
                'Label',
                createCell('Label', col, { unit: 'STR' }),
              ),
              current,
            );
            current = commandStack.execute(
              createSetCellCommand(
                { kind: 'shape', pageId: activePageId, shapeId: shape.id, sectionKey: 'Property', rowKey: safeName },
                'Value',
                createCell('Value', isNum ? num : rawVal, { unit: isNum ? 'NUM' : 'STR' }),
              ),
              current,
            );
            updated += 1;
          }
        }
      }
      commandStack.commit();
      commitDoc(current, activePageId, {
        statusMessage: `Imported CSV: matched ${matched} shape(s), updated ${updated} field(s).`,
      });
      return { matched, updated, rowsParsed: rows.length };
    },

    addSectionRow: (shapeId, sectionKey, row) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      if (!shape) return;

      const prevSection = shape.sheet.sections[sectionKey]
        ? structuredClone(shape.sheet.sections[sectionKey])
        : undefined;
      const baseName = sectionKey.split(':')[0];
      const nextIndexPart = sectionKey.includes(':') ? Number(sectionKey.split(':')[1]) : undefined;
      const nextRow = structuredClone(row);

      const cmd: Command<VDocument> = {
        label: `Add ${baseName} Row`,
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          const sec: VSection = targetShape.sheet.sections[sectionKey] ?? {
            name: baseName,
            ...(nextIndexPart !== undefined ? { index: nextIndexPart } : {}),
            cells: {},
            rows: [],
          };
          sec.rows.push(structuredClone(nextRow));
          targetShape.sheet.sections[sectionKey] = sec;
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          if (prevSection) {
            targetShape.sheet.sections[sectionKey] = structuredClone(prevSection);
          } else {
            delete targetShape.sheet.sections[sectionKey];
          }
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    deleteSectionRow: (shapeId, sectionKey, rowKey) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;
      const shape = findShapeRecursive(page.shapes, shapeId);
      const section = shape?.sheet.sections[sectionKey];
      if (!shape || !section) return;

      const prevSection = structuredClone(section);
      const cmd: Command<VDocument> = {
        label: `Delete ${section.name} Row`,
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          const sec = targetShape?.sheet.sections[sectionKey];
          if (!sec) return d;
          sec.rows = sec.rows.filter((r) =>
            typeof rowKey === 'number' ? r.index !== rowKey : r.name !== rowKey,
          );
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const targetShape = findShapeRecursive(nextPage.shapes, shapeId);
          if (!targetShape) return d;
          targetShape.sheet.sections[sectionKey] = structuredClone(prevSection);
          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    // -----------------------------------------------------------------------
    // Grouping, Alignment, Distribution, Reorder, Transform, Boolean Ops
    // -----------------------------------------------------------------------
    groupSelectedShapes: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length < 2) return;

      const selectedSet = new Set(selectedShapeIds);
      const topShapes = page.shapes.filter(
        (s) => selectedSet.has(s.id) && !readBoolCell(doc, s, 'LockGroup'),
      );
      if (topShapes.length < 2) return;

      let minX = Infinity;
      let minY = Infinity;
      let maxX = -Infinity;
      let maxY = -Infinity;

      for (const s of topShapes) {
        if (isOneDimensionalShape(s)) {
          const bx = readNumCell(s, 'BeginX', 0);
          const by = readNumCell(s, 'BeginY', 0);
          const ex = readNumCell(s, 'EndX', 0);
          const ey = readNumCell(s, 'EndY', 0);
          minX = Math.min(minX, bx, ex);
          minY = Math.min(minY, by, ey);
          maxX = Math.max(maxX, bx, ex);
          maxY = Math.max(maxY, by, ey);
          const wpRow = s.sheet.sections.User?.rows.find((r) => !r.del && r.name === 'RouteWaypoints');
          const parsedWp = parseStoredWaypoints(wpRow?.cells.Value?.value);
          if (parsedWp) {
            for (const wp of parsedWp) {
              minX = Math.min(minX, wp.x);
              minY = Math.min(minY, wp.y);
              maxX = Math.max(maxX, wp.x);
              maxY = Math.max(maxY, wp.y);
            }
          }
        } else {
          const bb = getShapeBoundingBoxInPage([s]);
          minX = Math.min(minX, bb.x);
          minY = Math.min(minY, bb.y);
          maxX = Math.max(maxX, bb.x + bb.width);
          maxY = Math.max(maxY, bb.y + bb.height);
        }
      }

      const groupW = Math.max(0.05, maxX - minX);
      const groupH = Math.max(0.05, maxY - minY);
      const groupPinX = minX + groupW * 0.5;
      const groupPinY = minY + groupH * 0.5;
      const groupId = getNextShapeId(page);

      const children = topShapes.map((orig) => {
        const copy = cloneShapeDeep(orig);
        if (isOneDimensionalShape(copy)) {
          // Preserve PAR(PNT(...)) glue formulas so glued connectors move rigidly with the group;
          // ShapeSheetEvaluator automatically transforms source points into the connector's parent group space.
          if (!isParFormula(copy.sheet.cells.BeginX?.formula)) {
            const bx = readNumCell(copy, 'BeginX', 0) - minX;
            copy.sheet.cells.BeginX = createCell('BeginX', bx, { unit: 'IN', formula: fmtIn(bx) });
          }
          if (!isParFormula(copy.sheet.cells.BeginY?.formula)) {
            const by = readNumCell(copy, 'BeginY', 0) - minY;
            copy.sheet.cells.BeginY = createCell('BeginY', by, { unit: 'IN', formula: fmtIn(by) });
          }
          if (!isParFormula(copy.sheet.cells.EndX?.formula)) {
            const ex = readNumCell(copy, 'EndX', 0) - minX;
            copy.sheet.cells.EndX = createCell('EndX', ex, { unit: 'IN', formula: fmtIn(ex) });
          }
          if (!isParFormula(copy.sheet.cells.EndY?.formula)) {
            const ey = readNumCell(copy, 'EndY', 0) - minY;
            copy.sheet.cells.EndY = createCell('EndY', ey, { unit: 'IN', formula: fmtIn(ey) });
          }
          const wpRow = copy.sheet.sections.User?.rows.find((r) => !r.del && r.name === 'RouteWaypoints');
          const parsedWp = parseStoredWaypoints(wpRow?.cells.Value?.value);
          if (wpRow && parsedWp) {
            const localWp = parsedWp.map((p) => ({ x: p.x - minX, y: p.y - minY }));
            wpRow.cells.Value = createCell('Value', serializeStoredWaypoints(localWp), { unit: 'STR' });
          }
          ensureConnectorTransformFormulas(copy);
        } else {
          const px = readNumCell(copy, 'PinX', 0) - minX;
          const py = readNumCell(copy, 'PinY', 0) - minY;
          copy.sheet.cells.PinX = createCell('PinX', px, { unit: 'IN', formula: fmtIn(px) });
          copy.sheet.cells.PinY = createCell('PinY', py, { unit: 'IN', formula: fmtIn(py) });
        }
        return copy;
      });

      const groupShape = createShape({
        id: groupId,
        name: `Group.${groupId}`,
        type: 'Group',
        pinX: groupPinX,
        pinY: groupPinY,
        width: groupW,
        height: groupH,
        geometry: 'none',
        shapes: children,
      });

      const groupedIds = new Set(topShapes.map((s) => s.id));
      const nextShapes = [...page.shapes.filter((s) => !groupedIds.has(s.id)), groupShape];

      runCmd(
        createReplacePageShapesCommand(activePageId, nextShapes, undefined, 'Group Shapes'),
        activePageId,
        { selectedShapeIds: [groupId] },
      );
    },

    ungroupSelectedShapes: () => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const selectedSet = new Set(selectedShapeIds);
      const nextShapes: VShape[] = [];
      const releasedIds: number[] = [];
      let changed = false;

      for (const shape of page.shapes) {
        if (selectedSet.has(shape.id) && shape.type === 'Group' && shape.shapes.length > 0) {
          changed = true;
          const groupMatrix = getShapeLocalToPageMatrix([shape]);
          const groupParams = getShapeTransformParams(shape);

          for (const child of shape.shapes) {
            const released = cloneShapeDeep(child);

            if (isOneDimensionalShape(released)) {
              const beginPt = applyMatrix(groupMatrix, {
                x: readNumCell(child, 'BeginX', 0),
                y: readNumCell(child, 'BeginY', 0),
              });
              const endPt = applyMatrix(groupMatrix, {
                x: readNumCell(child, 'EndX', 0),
                y: readNumCell(child, 'EndY', 0),
              });
              if (!isParFormula(released.sheet.cells.BeginX?.formula)) {
                released.sheet.cells.BeginX = createCell('BeginX', beginPt.x, { unit: 'IN', formula: fmtIn(beginPt.x) });
              }
              if (!isParFormula(released.sheet.cells.BeginY?.formula)) {
                released.sheet.cells.BeginY = createCell('BeginY', beginPt.y, { unit: 'IN', formula: fmtIn(beginPt.y) });
              }
              if (!isParFormula(released.sheet.cells.EndX?.formula)) {
                released.sheet.cells.EndX = createCell('EndX', endPt.x, { unit: 'IN', formula: fmtIn(endPt.x) });
              }
              if (!isParFormula(released.sheet.cells.EndY?.formula)) {
                released.sheet.cells.EndY = createCell('EndY', endPt.y, { unit: 'IN', formula: fmtIn(endPt.y) });
              }
              const wpRow = released.sheet.sections.User?.rows.find((r) => !r.del && r.name === 'RouteWaypoints');
              const parsedWp = parseStoredWaypoints(wpRow?.cells.Value?.value);
              if (wpRow && parsedWp) {
                const pageWp = parsedWp.map((p) => applyMatrix(groupMatrix, p));
                wpRow.cells.Value = createCell('Value', serializeStoredWaypoints(pageWp), { unit: 'STR' });
              }
              ensureConnectorTransformFormulas(released);
            } else {
              const childPin = applyMatrix(groupMatrix, {
                x: readNumCell(child, 'PinX', 0),
                y: readNumCell(child, 'PinY', 0),
              });
              const childAngle = readNumCell(child, 'Angle', 0) + groupParams.angle;
              released.sheet.cells.PinX = createCell('PinX', childPin.x, { unit: 'IN', formula: fmtIn(childPin.x) });
              released.sheet.cells.PinY = createCell('PinY', childPin.y, { unit: 'IN', formula: fmtIn(childPin.y) });
              released.sheet.cells.Angle = createCell('Angle', childAngle, { unit: 'RAD', formula: fmtRad(childAngle) });
            }

            nextShapes.push(released);
            releasedIds.push(released.id);
          }
        } else {
          nextShapes.push(shape);
        }
      }

      if (!changed) return;

      runCmd(
        createReplacePageShapesCommand(activePageId, nextShapes, undefined, 'Ungroup Shapes'),
        activePageId,
        { selectedShapeIds: releasedIds },
      );
    },

    alignSelectedShapes: (mode) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length < 2) return;

      const entries: Array<{ shape: VShape; bbox: Rect2D }> = [];
      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (!shape) continue;
        const chain = findShapeChain(page.shapes, id) ?? [shape];
        entries.push({ shape, bbox: getShapeBoundingBoxInPage(chain) });
      }
      if (entries.length < 2) return;

      const ref = entries[0].bbox;
      let current = doc;
      commandStack.beginTransaction(`Align ${mode}`);

      for (let i = 1; i < entries.length; i += 1) {
        const { shape, bbox } = entries[i];
        let dx = 0;
        let dy = 0;
        switch (mode) {
          case 'left':
            dx = ref.x - bbox.x;
            break;
          case 'center':
            dx = ref.x + ref.width * 0.5 - (bbox.x + bbox.width * 0.5);
            break;
          case 'right':
            dx = ref.x + ref.width - (bbox.x + bbox.width);
            break;
          case 'bottom':
            dy = ref.y - bbox.y;
            break;
          case 'middle':
            dy = ref.y + ref.height * 0.5 - (bbox.y + bbox.height * 0.5);
            break;
          case 'top':
            dy = ref.y + ref.height - (bbox.y + bbox.height);
            break;
        }
        if (dx !== 0 && !readBoolCell(doc, shape, 'LockMoveX')) {
          const nextX = readNumCell(shape, 'PinX', 0) + dx;
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              'PinX',
              createCell('PinX', nextX, { unit: 'IN', formula: fmtIn(nextX) }),
            ),
            current,
          );
        }
        if (dy !== 0 && !readBoolCell(doc, shape, 'LockMoveY')) {
          const nextY = readNumCell(shape, 'PinY', 0) + dy;
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              'PinY',
              createCell('PinY', nextY, { unit: 'IN', formula: fmtIn(nextY) }),
            ),
            current,
          );
        }
      }

      commandStack.commit();
      commitDoc(current, activePageId);
    },

    distributeSelectedShapes: (mode) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length < 3) return;

      const entries: Array<{ shape: VShape; bbox: Rect2D; center: number }> = [];
      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (!shape) continue;
        const chain = findShapeChain(page.shapes, id) ?? [shape];
        const bbox = getShapeBoundingBoxInPage(chain);
        const center = mode === 'horizontal' ? bbox.x + bbox.width * 0.5 : bbox.y + bbox.height * 0.5;
        entries.push({ shape, bbox, center });
      }
      if (entries.length < 3) return;

      entries.sort((a, b) => a.center - b.center);
      const first = entries[0].center;
      const last = entries[entries.length - 1].center;
      const step = (last - first) / (entries.length - 1);

      let current = doc;
      commandStack.beginTransaction(`Distribute ${mode}`);
      for (let i = 1; i < entries.length - 1; i += 1) {
        const { shape, center } = entries[i];
        const target = first + step * i;
        const delta = target - center;
        const cellName = mode === 'horizontal' ? 'PinX' : 'PinY';
        const lockCell = mode === 'horizontal' ? 'LockMoveX' : 'LockMoveY';
        if (delta !== 0 && !readBoolCell(doc, shape, lockCell)) {
          const next = readNumCell(shape, cellName, 0) + delta;
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              cellName,
              createCell(cellName, next, { unit: 'IN', formula: fmtIn(next) }),
            ),
            current,
          );
        }
      }
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    reorderSelectedShapes: (mode) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const selectedSet = new Set(selectedShapeIds);
      const nextShapes = page.shapes.slice();

      switch (mode) {
        case 'front': {
          const rest = nextShapes.filter((s) => !selectedSet.has(s.id));
          const sel = nextShapes.filter((s) => selectedSet.has(s.id));
          nextShapes.splice(0, nextShapes.length, ...rest, ...sel);
          break;
        }
        case 'back': {
          const rest = nextShapes.filter((s) => !selectedSet.has(s.id));
          const sel = nextShapes.filter((s) => selectedSet.has(s.id));
          nextShapes.splice(0, nextShapes.length, ...sel, ...rest);
          break;
        }
        case 'forward': {
          for (let i = nextShapes.length - 2; i >= 0; i -= 1) {
            if (selectedSet.has(nextShapes[i].id) && !selectedSet.has(nextShapes[i + 1].id)) {
              const tmp = nextShapes[i];
              nextShapes[i] = nextShapes[i + 1];
              nextShapes[i + 1] = tmp;
            }
          }
          break;
        }
        case 'backward': {
          for (let i = 1; i < nextShapes.length; i += 1) {
            if (selectedSet.has(nextShapes[i].id) && !selectedSet.has(nextShapes[i - 1].id)) {
              const tmp = nextShapes[i];
              nextShapes[i] = nextShapes[i - 1];
              nextShapes[i - 1] = tmp;
            }
          }
          break;
        }
      }

      runCmd(
        createReplacePageShapesCommand(activePageId, nextShapes, undefined, `Reorder ${mode}`),
        activePageId,
      );
    },

    flipSelectedShapes: (axis) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const cellName = axis === 'x' ? 'FlipX' : 'FlipY';
      let current = doc;
      commandStack.beginTransaction(`Flip ${axis.toUpperCase()}`);
      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (!shape) continue;
        const nextVal = readBoolCell(doc, shape, cellName) ? 0 : 1;
        current = commandStack.execute(
          createSetCellCommand(
            { kind: 'shape', pageId: activePageId, shapeId: id },
            cellName,
            createCell(cellName, nextVal, { unit: 'BOOL' }),
          ),
          current,
        );
      }
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    rotateSelectedShapes90: (direction) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      // CCW radians: +PI/2 for CCW, -PI/2 for CW
      const delta = direction === 'ccw' ? Math.PI / 2 : -Math.PI / 2;
      let current = doc;
      commandStack.beginTransaction(`Rotate 90 ${direction.toUpperCase()}`);
      for (const id of selectedShapeIds) {
        const shape = findShapeRecursive(page.shapes, id);
        if (!shape || readBoolCell(doc, shape, 'LockRotate')) continue;
        const nextAngle = readNumCell(shape, 'Angle', 0) + delta;
        current = commandStack.execute(
          createSetCellCommand(
            { kind: 'shape', pageId: activePageId, shapeId: id },
            'Angle',
            createCell('Angle', nextAngle, { unit: 'RAD', formula: fmtRad(nextAngle) }),
          ),
          current,
        );
      }
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    applyBooleanOp: (op) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length < 2) {
        set({ statusMessage: `Boolean ${op} requires at least 2 selected shapes.` });
        return;
      }

      const sourceShapes: VShape[] = [];
      for (const id of selectedShapeIds) {
        const shape = page.shapes.find((s) => s.id === id);
        if (shape && !isConnectorShape(shape)) {
          sourceShapes.push(shape);
        }
      }
      if (sourceShapes.length < 2) {
        set({ statusMessage: `Select at least 2 top-level 2D shapes for ${op}.` });
        return;
      }

      try {
        const startId = getNextShapeId(page);
        const resultShapes = applyBooleanOperation(sourceShapes, op, { startId });
        const sourceIdSet = new Set(sourceShapes.map((s) => s.id));
        const nextShapes = [
          ...page.shapes.filter((s) => !sourceIdSet.has(s.id)),
          ...resultShapes,
        ];
        const nextConnects = page.connects.filter(
          (c) => !sourceIdSet.has(c.fromSheet) && !sourceIdSet.has(c.toSheet),
        );
        runCmd(
          createReplacePageShapesCommand(activePageId, nextShapes, nextConnects, `Boolean ${op}`),
          activePageId,
          { selectedShapeIds: resultShapes.map((s) => s.id) },
        );
      } catch (err) {
        set({
          statusMessage: `Boolean ${op} failed: ${err instanceof Error ? err.message : String(err)}`,
        });
      }
    },

    applyQuickStyle: (fill, line, textColor, label) => {
      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page || selectedShapeIds.length === 0) return;

      const hexToRgbFormulaLocal = (hex: string): string => {
        const cleaned = hex.trim();
        const m6 = /^#([0-9a-fA-F]{6})$/.exec(cleaned);
        if (m6) {
          const v = m6[1];
          return `RGB(${parseInt(v.slice(0, 2), 16)},${parseInt(v.slice(2, 4), 16)},${parseInt(v.slice(4, 6), 16)})`;
        }
        const m3 = /^#([0-9a-fA-F]{3})$/.exec(cleaned);
        if (m3) {
          const v = m3[1];
          return `RGB(${parseInt(v[0] + v[0], 16)},${parseInt(v[1] + v[1], 16)},${parseInt(v[2] + v[2], 16)})`;
        }
        return cleaned;
      };

      const readResolvedNum = (
        d: VDocument,
        shape: VShape,
        cellName: string,
        fallback: number,
      ): number => {
        const resolved = resolveShapeCell(d, shape, cellName);
        if (!resolved) return fallback;
        if (
          typeof resolved.cell.numericValue === 'number' &&
          Number.isFinite(resolved.cell.numericValue)
        ) {
          return resolved.cell.numericValue;
        }
        const n = Number(resolved.cell.value);
        return Number.isFinite(n) ? n : fallback;
      };

      const cellIsTruthy = (cell: VCell | undefined): boolean => {
        if (!cell) return false;
        const val = cell.numericValue ?? Number(cell.value);
        if (Number.isFinite(val)) return val !== 0;
        return cell.value.trim().toLowerCase() === 'true';
      };

      const getGeometrySections = (d: VDocument, shape: VShape): VSection[] => {
        const effectiveSections = resolveEffectiveSections(d, shape);
        return Object.entries(effectiveSections)
          .filter(
            ([key, entry]) =>
              key === 'Geometry' ||
              key.startsWith('Geometry:') ||
              entry.section.name === 'Geometry',
          )
          .map(([, entry]) => entry.section);
      };

      const shapeHasVisibleLine = (d: VDocument, shape: VShape): boolean => {
        const linePattern = readResolvedNum(d, shape, 'LinePattern', 1);
        if (Math.round(linePattern) === 0) return false;
        const lineWeight = readResolvedNum(d, shape, 'LineWeight', 0.75 / 72);
        if (lineWeight <= 0) return false;
        const geomSections = getGeometrySections(d, shape);
        if (geomSections.length > 0 && geomSections.every((sec) => cellIsTruthy(sec.cells.NoLine))) {
          return false;
        }
        return true;
      };

      const shapeHasVisibleFill = (d: VDocument, shape: VShape): boolean => {
        if (isConnectorShape(shape)) return false;
        const fillPattern = readResolvedNum(d, shape, 'FillPattern', 1);
        if (Math.round(fillPattern) === 0) return false;
        const geomSections = getGeometrySections(d, shape);
        return geomSections.some((sec) => !cellIsTruthy(sec.cells.NoFill));
      };

      const collectTargetShapeIds = (
        rootPage: VPage,
        roots: readonly number[],
        d: VDocument,
      ): number[] => {
        const visited = new Set<number>();
        const ordered: number[] = [];
        const visit = (s: VShape): void => {
          if (visited.has(s.id)) return;
          visited.add(s.id);
          ordered.push(s.id);
          if (s.shapes.length > 0) {
            for (const child of s.shapes) {
              visit(child);
            }
          }
        };
        for (const id of roots) {
          const shape = findShapeRecursive(rootPage.shapes, id);
          if (!shape || readBoolCell(d, shape, 'LockFormat')) continue;
          visit(shape);
        }
        return ordered;
      };

      interface QuickStyleCellUndoEntry {
        kind: 'cell';
        shapeId: number;
        cellName: string;
        existed: boolean;
        prevCell: VCell | undefined;
        nextCell: VCell;
      }

      interface QuickStyleSectionUndoEntry {
        kind: 'section';
        shapeId: number;
        sectionKey: string;
        prevSection: VSection | undefined;
        nextSection: VSection;
      }

      type QuickStyleUndoEntry = QuickStyleCellUndoEntry | QuickStyleSectionUndoEntry;

      const lineFormula = hexToRgbFormulaLocal(line);
      const fillFormula = hexToRgbFormulaLocal(fill);
      const textFormula = textColor ? hexToRgbFormulaLocal(textColor) : undefined;
      const commandLabel = label ? `Apply Style: ${label}` : 'Apply Quick Style';

      let captured = false;
      const undoEntries: QuickStyleUndoEntry[] = [];

      const cmd: Command<VDocument> = {
        label: commandLabel,
        timestamp: Date.now(),
        execute(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const shapeMap = buildShapeMapRecursive(nextPage.shapes);

          if (!captured) {
            const targetIds = collectTargetShapeIds(nextPage, selectedShapeIds, d);
            for (const shapeId of targetIds) {
              const shape = shapeMap.get(shapeId);
              if (!shape) continue;

              if (shapeHasVisibleLine(d, shape)) {
                const existed = Object.prototype.hasOwnProperty.call(shape.sheet.cells, 'LineColor');
                const nextCell = createCell('LineColor', line, {
                  unit: 'COLOR',
                  formula: lineFormula,
                });
                undoEntries.push({
                  kind: 'cell',
                  shapeId,
                  cellName: 'LineColor',
                  existed,
                  prevCell: existed ? structuredClone(shape.sheet.cells.LineColor) : undefined,
                  nextCell: structuredClone(nextCell),
                });
                shape.sheet.cells.LineColor = nextCell;
              }

              if (shapeHasVisibleFill(d, shape)) {
                const existed = Object.prototype.hasOwnProperty.call(
                  shape.sheet.cells,
                  'FillForegnd',
                );
                const nextCell = createCell('FillForegnd', fill, {
                  unit: 'COLOR',
                  formula: fillFormula,
                });
                undoEntries.push({
                  kind: 'cell',
                  shapeId,
                  cellName: 'FillForegnd',
                  existed,
                  prevCell: existed ? structuredClone(shape.sheet.cells.FillForegnd) : undefined,
                  nextCell: structuredClone(nextCell),
                });
                shape.sheet.cells.FillForegnd = nextCell;
              }

              if (textColor && textFormula) {
                const effSections = resolveEffectiveSections(d, shape);
                const effCharEntry =
                  effSections.Character ??
                  Object.values(effSections).find((e) => e.section.name === 'Character');
                const masterShape = findMasterShape(d, shape);
                const effectiveText =
                  shape.text && shape.text.length > 0 ? shape.text : masterShape?.text;
                const hasEffectiveText = !!effectiveText?.some(
                  (r) => r.text.length > 0 || r.fld !== undefined,
                );

                const localCharKey = Object.prototype.hasOwnProperty.call(
                  shape.sheet.sections,
                  'Character',
                )
                  ? 'Character'
                  : (Object.entries(shape.sheet.sections).find(
                      ([, sec]) => sec.name === 'Character',
                    )?.[0] ?? 'Character');
                const existingCharSec = shape.sheet.sections[localCharKey];

                const targetRowIndexSet = new Set<number>();
                if (effCharEntry) {
                  effCharEntry.section.rows.forEach((row, idx) => {
                    if (!row.del) targetRowIndexSet.add(row.index ?? idx);
                  });
                }
                if (existingCharSec) {
                  existingCharSec.rows.forEach((row, idx) => {
                    if (!row.del) targetRowIndexSet.add(row.index ?? idx);
                  });
                }
                if (hasEffectiveText) {
                  targetRowIndexSet.add(0);
                }

                if (targetRowIndexSet.size > 0) {
                  const prevSection = existingCharSec ? structuredClone(existingCharSec) : undefined;
                  let charSec = existingCharSec;
                  if (!charSec) {
                    charSec = { name: 'Character', cells: {}, rows: [] };
                    shape.sheet.sections[localCharKey] = charSec;
                  }

                  const sortedIndices = Array.from(targetRowIndexSet).sort((a, b) => a - b);
                  for (const rowIdx of sortedIndices) {
                    const nextCell = createCell('Color', textColor, {
                      unit: 'COLOR',
                      formula: textFormula,
                    });
                    const match = charSec.rows.find(
                      (r, idx) => r.index === rowIdx || (r.index === undefined && idx === rowIdx),
                    );
                    if (match) {
                      if (match.del !== true) {
                        match.cells.Color = nextCell;
                      }
                    } else {
                      charSec.rows.push({
                        index: rowIdx,
                        cells: { Color: nextCell },
                      });
                    }
                  }

                  undoEntries.push({
                    kind: 'section',
                    shapeId,
                    sectionKey: localCharKey,
                    prevSection,
                    nextSection: structuredClone(charSec),
                  });
                }
              }
            }
            captured = true;
          } else {
            for (const entry of undoEntries) {
              const shape = shapeMap.get(entry.shapeId);
              if (!shape) continue;
              if (entry.kind === 'cell') {
                shape.sheet.cells[entry.cellName] = structuredClone(entry.nextCell);
              } else {
                shape.sheet.sections[entry.sectionKey] = structuredClone(entry.nextSection);
              }
            }
          }

          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
        undo(d) {
          const pIdx = d.pages.findIndex((p) => p.id === activePageId);
          if (pIdx === -1) return d;
          const nextPage = structuredClone(d.pages[pIdx]);
          const shapeMap = buildShapeMapRecursive(nextPage.shapes);

          for (let i = undoEntries.length - 1; i >= 0; i -= 1) {
            const entry = undoEntries[i];
            const shape = shapeMap.get(entry.shapeId);
            if (!shape) continue;

            if (entry.kind === 'cell') {
              if (entry.existed && entry.prevCell) {
                shape.sheet.cells[entry.cellName] = structuredClone(entry.prevCell);
              } else {
                delete shape.sheet.cells[entry.cellName];
              }
            } else if (entry.prevSection) {
              shape.sheet.sections[entry.sectionKey] = structuredClone(entry.prevSection);
            } else {
              delete shape.sheet.sections[entry.sectionKey];
            }
          }

          const pages = d.pages.slice();
          pages[pIdx] = nextPage;
          return { ...d, pages };
        },
      };

      runCmd(cmd, activePageId);
    },

    recolorShapesByStyle: (fromStyleLabel, toStyleLabel) => {
      const fromPreset = SHAPE_STYLE_PRESETS.find((p) => p.label === fromStyleLabel);
      const toPreset = SHAPE_STYLE_PRESETS.find((p) => p.label === toStyleLabel);
      if (!fromPreset || !toPreset) return;
      if (fromPreset.label === toPreset.label) {
        set({ statusMessage: 'Recolor: select different source and target styles.' });
        return;
      }

      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;

      const normalizeColorHex = (d: VDocument, raw: string | undefined): string | null => {
        if (!raw) return null;
        const s = raw.trim();
        if (!s || /^themed$/i.test(s) || /^inh$/i.test(s)) return null;
        if (/^#[0-9a-f]{6}$/i.test(s)) return s.toUpperCase();
        if (/^#[0-9a-f]{3}$/i.test(s)) {
          return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toUpperCase();
        }
        const rgb = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(s);
        if (rgb) {
          const toHex = (n: string) =>
            Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0').toUpperCase();
          return `#${toHex(rgb[1])}${toHex(rgb[2])}${toHex(rgb[3])}`;
        }
        const idx = Number(s);
        if (Number.isInteger(idx) && idx >= 0) {
          const docColor = d.colors[idx];
          if (docColor && /^#[0-9a-f]{6}$/i.test(docColor)) return docColor.toUpperCase();
          const stdColor = VISIO_STANDARD_COLORS[idx];
          if (stdColor) return stdColor.toUpperCase();
        }
        return null;
      };

      const hexToRgbFormulaLocal = (hex: string): string => {
        const m6 = /^#([0-9a-fA-F]{6})$/.exec(hex.trim());
        if (!m6) return hex.trim();
        const v = m6[1];
        return `RGB(${parseInt(v.slice(0, 2), 16)},${parseInt(v.slice(2, 4), 16)},${parseInt(v.slice(4, 6), 16)})`;
      };

      const readResolvedNum = (
        d: VDocument,
        shape: VShape,
        cellName: string,
        fallback: number,
      ): number => {
        const resolved = resolveShapeCell(d, shape, cellName);
        if (!resolved) return fallback;
        if (typeof resolved.cell.numericValue === 'number' && Number.isFinite(resolved.cell.numericValue)) {
          return resolved.cell.numericValue;
        }
        const n = Number(resolved.cell.value);
        return Number.isFinite(n) ? n : fallback;
      };

      const cellIsTruthy = (cell: VCell | undefined): boolean => {
        if (!cell) return false;
        const val = cell.numericValue ?? Number(cell.value);
        if (Number.isFinite(val)) return val !== 0;
        return cell.value.trim().toLowerCase() === 'true';
      };

      const getGeometrySections = (d: VDocument, shape: VShape): VSection[] => {
        const effectiveSections = resolveEffectiveSections(d, shape);
        return Object.entries(effectiveSections)
          .filter(
            ([key, entry]) =>
              key === 'Geometry' || key.startsWith('Geometry:') || entry.section.name === 'Geometry',
          )
          .map(([, entry]) => entry.section);
      };

      const hasVisibleLine = (d: VDocument, shape: VShape): boolean => {
        if (Math.round(readResolvedNum(d, shape, 'LinePattern', 1)) === 0) return false;
        if (readResolvedNum(d, shape, 'LineWeight', 0.75 / 72) <= 0) return false;
        const geomSections = getGeometrySections(d, shape);
        return !(geomSections.length > 0 && geomSections.every((sec) => cellIsTruthy(sec.cells.NoLine)));
      };

      const hasVisibleFill = (d: VDocument, shape: VShape): boolean => {
        if (isConnectorShape(shape)) return false;
        if (Math.round(readResolvedNum(d, shape, 'FillPattern', 1)) === 0) return false;
        return getGeometrySections(d, shape).some((sec) => !cellIsTruthy(sec.cells.NoFill));
      };

      const getEffectiveCharRowIndices = (d: VDocument, shape: VShape): number[] => {
        const effSections = resolveEffectiveSections(d, shape);
        const effChar =
          effSections.Character ??
          Object.values(effSections).find((e) => e.section.name === 'Character');
        const masterShape = findMasterShape(d, shape);
        const effectiveText = shape.text && shape.text.length > 0 ? shape.text : masterShape?.text;
        const hasText = !!effectiveText?.some((r) => r.text.length > 0 || r.fld !== undefined);
        const rowIndices = new Set<number>();
        if (effChar) {
          effChar.section.rows.forEach((r, idx) => {
            if (!r.del) rowIndices.add(r.index ?? idx);
          });
        }
        const localCharKey = Object.prototype.hasOwnProperty.call(shape.sheet.sections, 'Character')
          ? 'Character'
          : (Object.entries(shape.sheet.sections).find(([, s]) => s.name === 'Character')?.[0] ??
            'Character');
        const existingCharSec = shape.sheet.sections[localCharKey];
        if (existingCharSec) {
          existingCharSec.rows.forEach((r, idx) => {
            if (!r.del) rowIndices.add(r.index ?? idx);
          });
        }
        if (hasText && rowIndices.size === 0) rowIndices.add(0);
        return Array.from(rowIndices).sort((a, b) => a - b);
      };

      const coloredNonDefaultPresets = SHAPE_STYLE_PRESETS.filter((p) => p.label !== 'Default');
      const coloredLinesAndTexts = new Set(
        coloredNonDefaultPresets.flatMap((p) => [p.line.toUpperCase(), p.text.toUpperCase()]),
      );
      const coloredFills = new Set(coloredNonDefaultPresets.map((p) => p.fill.toUpperCase()));

      const getShapeStyleMatchInfo = (
        d: VDocument,
        shape: VShape,
        preset: (typeof SHAPE_STYLE_PRESETS)[number],
      ) => {
        const lineOk = hasVisibleLine(d, shape);
        const fillOk = hasVisibleFill(d, shape);
        const lineHex = lineOk
          ? normalizeColorHex(d, resolveShapeCell(d, shape, 'LineColor')?.cell.value)
          : null;
        const fillHex = fillOk
          ? normalizeColorHex(d, resolveShapeCell(d, shape, 'FillForegnd')?.cell.value)
          : null;
        const charRowIndices = getEffectiveCharRowIndices(d, shape);
        const charHexByRow = new Map<number, string | null>();
        for (const ix of charRowIndices) {
          charHexByRow.set(
            ix,
            normalizeColorHex(d, resolveShapeCell(d, shape, 'Color', 'Character', ix)?.cell.value),
          );
        }

        const targetLine = preset.line.toUpperCase();
        const targetFill = preset.fill.toUpperCase();
        const targetText = preset.text.toUpperCase();

        const lineMatches = lineHex !== null && lineHex === targetLine;
        const fillMatches = fillHex !== null && fillHex === targetFill;
        const matchingCharRows = charRowIndices.filter((ix) => charHexByRow.get(ix) === targetText);

        let matches = false;
        if (preset.label === 'Default') {
          const hasOtherColoredChannel =
            (lineHex !== null && coloredLinesAndTexts.has(lineHex)) ||
            (fillHex !== null && coloredFills.has(fillHex)) ||
            charRowIndices.some((ix) => {
              const hx = charHexByRow.get(ix);
              return hx !== null && hx !== undefined && coloredLinesAndTexts.has(hx);
            });
          matches = !hasOtherColoredChannel && (lineMatches || matchingCharRows.length > 0 || fillMatches);
        } else {
          matches = lineMatches || fillMatches || matchingCharRows.length > 0;
        }

        return { matches, lineMatches, fillMatches, matchingCharRows };
      };

      const nextShapes = structuredClone(page.shapes);
      const lineFormula = hexToRgbFormulaLocal(toPreset.line);
      const fillFormula = hexToRgbFormulaLocal(toPreset.fill);
      const textFormula = hexToRgbFormulaLocal(toPreset.text);
      let updatedCount = 0;

      const visit = (shape: VShape): void => {
        const info = getShapeStyleMatchInfo(doc, shape, fromPreset);
        if (info.matches) {
          let touched = false;
          if (info.lineMatches) {
            shape.sheet.cells.LineColor = createCell('LineColor', toPreset.line, {
              unit: 'COLOR',
              formula: lineFormula,
            });
            touched = true;
          }
          if (info.fillMatches) {
            shape.sheet.cells.FillForegnd = createCell('FillForegnd', toPreset.fill, {
              unit: 'COLOR',
              formula: fillFormula,
            });
            touched = true;
          }
          if (info.matchingCharRows.length > 0) {
            const localCharKey = Object.prototype.hasOwnProperty.call(shape.sheet.sections, 'Character')
              ? 'Character'
              : (Object.entries(shape.sheet.sections).find(([, s]) => s.name === 'Character')?.[0] ??
                'Character');
            let charSec = shape.sheet.sections[localCharKey];
            if (!charSec) {
              charSec = { name: 'Character', cells: {}, rows: [] };
              shape.sheet.sections[localCharKey] = charSec;
            }
            for (const rowIdx of info.matchingCharRows) {
              const nextCell = createCell('Color', toPreset.text, {
                unit: 'COLOR',
                formula: textFormula,
              });
              const match = charSec.rows.find(
                (r, idx) => r.index === rowIdx || (r.index === undefined && idx === rowIdx),
              );
              if (match) {
                if (match.del !== true) match.cells.Color = nextCell;
              } else {
                charSec.rows.push({ index: rowIdx, cells: { Color: nextCell } });
              }
            }
            touched = true;
          }
          if (touched) updatedCount += 1;
        }
        for (const child of shape.shapes) {
          visit(child);
        }
      };

      for (const s of nextShapes) visit(s);

      if (updatedCount === 0) {
        set({ statusMessage: `Recolor: no shapes matched "${fromPreset.label}".` });
        return;
      }

      runCmd(
        createReplacePageShapesCommand(
          activePageId,
          nextShapes,
          undefined,
          `Recolor: ${fromPreset.label} → ${toPreset.label}`,
        ),
        activePageId,
      );
      set({
        statusMessage: `Recolored ${updatedCount} shape${updatedCount === 1 ? '' : 's'} from ${fromPreset.label} to ${toPreset.label}.`,
      });
    },

    removeShapesByStyle: (styleLabel) => {
      const preset = SHAPE_STYLE_PRESETS.find((p) => p.label === styleLabel);
      if (!preset) return;

      const { doc, activePageId, selectedShapeIds } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;

      const normalizeColorHex = (d: VDocument, raw: string | undefined): string | null => {
        if (!raw) return null;
        const s = raw.trim();
        if (!s || /^themed$/i.test(s) || /^inh$/i.test(s)) return null;
        if (/^#[0-9a-f]{6}$/i.test(s)) return s.toUpperCase();
        if (/^#[0-9a-f]{3}$/i.test(s)) {
          return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toUpperCase();
        }
        const rgb = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(s);
        if (rgb) {
          const toHex = (n: string) =>
            Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0').toUpperCase();
          return `#${toHex(rgb[1])}${toHex(rgb[2])}${toHex(rgb[3])}`;
        }
        const idx = Number(s);
        if (Number.isInteger(idx) && idx >= 0) {
          const docColor = d.colors[idx];
          if (docColor && /^#[0-9a-f]{6}$/i.test(docColor)) return docColor.toUpperCase();
          const stdColor = VISIO_STANDARD_COLORS[idx];
          if (stdColor) return stdColor.toUpperCase();
        }
        return null;
      };

      const readResolvedNum = (
        d: VDocument,
        shape: VShape,
        cellName: string,
        fallback: number,
      ): number => {
        const resolved = resolveShapeCell(d, shape, cellName);
        if (!resolved) return fallback;
        if (typeof resolved.cell.numericValue === 'number' && Number.isFinite(resolved.cell.numericValue)) {
          return resolved.cell.numericValue;
        }
        const n = Number(resolved.cell.value);
        return Number.isFinite(n) ? n : fallback;
      };

      const cellIsTruthy = (cell: VCell | undefined): boolean => {
        if (!cell) return false;
        const val = cell.numericValue ?? Number(cell.value);
        if (Number.isFinite(val)) return val !== 0;
        return cell.value.trim().toLowerCase() === 'true';
      };

      const getGeometrySections = (d: VDocument, shape: VShape): VSection[] => {
        const effectiveSections = resolveEffectiveSections(d, shape);
        return Object.entries(effectiveSections)
          .filter(
            ([key, entry]) =>
              key === 'Geometry' || key.startsWith('Geometry:') || entry.section.name === 'Geometry',
          )
          .map(([, entry]) => entry.section);
      };

      const hasVisibleLine = (d: VDocument, shape: VShape): boolean => {
        if (Math.round(readResolvedNum(d, shape, 'LinePattern', 1)) === 0) return false;
        if (readResolvedNum(d, shape, 'LineWeight', 0.75 / 72) <= 0) return false;
        const geomSections = getGeometrySections(d, shape);
        return !(geomSections.length > 0 && geomSections.every((sec) => cellIsTruthy(sec.cells.NoLine)));
      };

      const hasVisibleFill = (d: VDocument, shape: VShape): boolean => {
        if (isConnectorShape(shape)) return false;
        if (Math.round(readResolvedNum(d, shape, 'FillPattern', 1)) === 0) return false;
        return getGeometrySections(d, shape).some((sec) => !cellIsTruthy(sec.cells.NoFill));
      };

      const coloredNonDefaultPresets = SHAPE_STYLE_PRESETS.filter((p) => p.label !== 'Default');
      const coloredLinesAndTexts = new Set(
        coloredNonDefaultPresets.flatMap((p) => [p.line.toUpperCase(), p.text.toUpperCase()]),
      );
      const coloredFills = new Set(coloredNonDefaultPresets.map((p) => p.fill.toUpperCase()));

      const shapeMatches = (d: VDocument, shape: VShape): boolean => {
        const lineHex = hasVisibleLine(d, shape)
          ? normalizeColorHex(d, resolveShapeCell(d, shape, 'LineColor')?.cell.value)
          : null;
        const fillHex = hasVisibleFill(d, shape)
          ? normalizeColorHex(d, resolveShapeCell(d, shape, 'FillForegnd')?.cell.value)
          : null;
        const effSections = resolveEffectiveSections(d, shape);
        const effChar =
          effSections.Character ??
          Object.values(effSections).find((e) => e.section.name === 'Character');
        const masterShape = findMasterShape(d, shape);
        const effectiveText = shape.text && shape.text.length > 0 ? shape.text : masterShape?.text;
        const hasText = !!effectiveText?.some((r) => r.text.length > 0 || r.fld !== undefined);
        const rowIndices = new Set<number>();
        if (effChar) {
          effChar.section.rows.forEach((r, idx) => {
            if (!r.del) rowIndices.add(r.index ?? idx);
          });
        }
        if (hasText && rowIndices.size === 0) rowIndices.add(0);
        const textHexes: string[] = [];
        for (const ix of rowIndices) {
          const hex = normalizeColorHex(d, resolveShapeCell(d, shape, 'Color', 'Character', ix)?.cell.value);
          if (hex) textHexes.push(hex);
        }

        const targetLine = preset.line.toUpperCase();
        const targetFill = preset.fill.toUpperCase();
        const targetText = preset.text.toUpperCase();
        const lineMatches = lineHex !== null && lineHex === targetLine;
        const fillMatches = fillHex !== null && fillHex === targetFill;
        const textMatches = textHexes.some((t) => t === targetText);

        if (preset.label === 'Default') {
          const hasOtherColoredChannel =
            (lineHex !== null && coloredLinesAndTexts.has(lineHex)) ||
            (fillHex !== null && coloredFills.has(fillHex)) ||
            textHexes.some((hx) => coloredLinesAndTexts.has(hx));
          return !hasOtherColoredChannel && (lineMatches || fillMatches || textMatches);
        }
        return lineMatches || fillMatches || textMatches;
      };

      const removedIds = new Set<number>();
      const collectIds = (s: VShape): void => {
        removedIds.add(s.id);
        s.shapes.forEach(collectIds);
      };

      const filterShapes = (shapes: VShape[]): VShape[] => {
        const out: VShape[] = [];
        for (const s of shapes) {
          if (shapeMatches(doc, s)) {
            collectIds(s);
            continue;
          }
          if (s.shapes.length > 0) {
            const nextChildren = filterShapes(s.shapes);
            if (nextChildren.length === 0) {
              removedIds.add(s.id);
              continue;
            }
            out.push({ ...s, shapes: nextChildren });
          } else {
            out.push(s);
          }
        }
        return out;
      };

      const nextShapes = filterShapes(structuredClone(page.shapes));
      if (removedIds.size === 0) {
        set({ statusMessage: `Remove by Color: no shapes matched "${preset.label}".` });
        return;
      }

      const nextConnects = page.connects.filter(
        (c) => !removedIds.has(c.fromSheet) && !removedIds.has(c.toSheet),
      );
      const survivingSelection = selectedShapeIds.filter((id) => !removedIds.has(id));

      runCmd(
        createReplacePageShapesCommand(
          activePageId,
          nextShapes,
          nextConnects,
          `Remove by Color: ${preset.label}`,
        ),
        activePageId,
        {
          selectedShapeIds: survivingSelection,
          selectedConnectionPoint: null,
          editingTextShapeId: null,
        },
      );
      set({
        statusMessage: `Removed ${removedIds.size} shape${removedIds.size === 1 ? '' : 's'} matching ${preset.label}.`,
      });
    },

    applyTheme: (themeId) => {
      const palette = THEME_PRESETS[themeId];
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) {
        set({ themeId });
        return;
      }

      let current = doc;
      commandStack.beginTransaction(`Apply Theme: ${palette.label}`);
      for (const shape of findAllShapesRecursive(page.shapes)) {
        if (isConnectorShape(shape)) {
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              'LineColor',
              createCell('LineColor', palette.connectorColor, { unit: 'COLOR' }),
            ),
            current,
          );
        } else {
          const isDecision = shape.name.toLowerCase().includes('decision');
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              'FillForegnd',
              createCell('FillForegnd', isDecision ? palette.accentFill : palette.fillSoft, {
                unit: 'COLOR',
              }),
            ),
            current,
          );
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              'LineColor',
              createCell('LineColor', isDecision ? palette.accentStroke : palette.primary, {
                unit: 'COLOR',
              }),
            ),
            current,
          );
        }
      }
      commandStack.commit();
      commitDoc(current, activePageId, { themeId });
    },

    reLayoutActivePage: () => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;

      const nodes = page.shapes.filter((s) => !isConnectorShape(s) && s.type !== 'Guide');
      if (nodes.length === 0) return;

      const pageW = page.sheet.cells.PageWidth?.numericValue ?? 8.5;
      const pageH = page.sheet.cells.PageHeight?.numericValue ?? 11;
      const cols = Math.max(1, Math.min(3, Math.ceil(Math.sqrt(nodes.length))));
      const spacingX = Math.min(2.6, (pageW - 1.5) / cols);
      const spacingY = 1.9;
      const totalRows = Math.ceil(nodes.length / cols);
      const startY = Math.min(pageH - 1.25, pageH * 0.5 + ((totalRows - 1) * spacingY) * 0.5);

      let current = doc;
      commandStack.beginTransaction('Re-Layout Page');
      nodes.forEach((shape, idx) => {
        const col = idx % cols;
        const row = Math.floor(idx / cols);
        const rowCount = Math.min(cols, nodes.length - row * cols);
        const rowStartX = pageW * 0.5 - ((rowCount - 1) * spacingX) * 0.5;
        const px = rowStartX + col * spacingX;
        const py = startY - row * spacingY;

        current = commandStack.execute(
          createSetCellCommand(
            { kind: 'shape', pageId: activePageId, shapeId: shape.id },
            'PinX',
            createCell('PinX', px, { unit: 'IN', formula: fmtIn(px) }),
          ),
          current,
        );
        current = commandStack.execute(
          createSetCellCommand(
            { kind: 'shape', pageId: activePageId, shapeId: shape.id },
            'PinY',
            createCell('PinY', py, { unit: 'IN', formula: fmtIn(py) }),
          ),
          current,
        );
      });
      commandStack.commit();
      commitDoc(current, activePageId, { statusMessage: 'Page shapes arranged cleanly.' });
    },

    validateDiagram: () => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return [];

      const issues: string[] = [];
      const logEntries: DiagnosticLogEntry[] = [];
      const timestamp = new Date().toISOString();
      const fileName = doc.metadata.fileName;
      const allShapes = findAllShapesRecursive(page.shapes);

      // 1. Check unconnected connectors
      for (const shape of allShapes) {
        if (isConnectorShape(shape)) {
          const hasBegin = page.connects.some((c) => c.fromSheet === shape.id && c.fromCell === 'BeginX');
          const hasEnd = page.connects.some((c) => c.fromSheet === shape.id && c.fromCell === 'EndX');
          if (!hasBegin || !hasEnd) {
            const msg = `Unconnected connector "${shape.name}" (ID ${shape.id}).`;
            issues.push(msg);
            logEntries.push({
              id: nextLogId('val'),
              timestamp,
              source: 'validation',
              severity: 'warning',
              fileName,
              message: msg,
            });
          }
        }
      }

      // 2. Check overlapping top-level 2D shapes
      const boxes: Array<{ shape: VShape; bbox: Rect2D }> = page.shapes
        .filter((s) => !isConnectorShape(s) && s.type !== 'Guide')
        .map((shape) => ({ shape, bbox: getShapeBoundingBoxInPage([shape]) }));

      for (let i = 0; i < boxes.length; i += 1) {
        for (let j = i + 1; j < boxes.length; j += 1) {
          const a = boxes[i].bbox;
          const b = boxes[j].bbox;
          const overlaps =
            a.x < b.x + b.width - 0.02 &&
            a.x + a.width > b.x + 0.02 &&
            a.y < b.y + b.height - 0.02 &&
            a.y + a.height > b.y + 0.02;
          if (overlaps) {
            const msg = `Shapes "${boxes[i].shape.name}" and "${boxes[j].shape.name}" overlap.`;
            issues.push(msg);
            logEntries.push({
              id: nextLogId('val'),
              timestamp,
              source: 'validation',
              severity: 'warning',
              fileName,
              message: msg,
            });
          }
        }
      }

      // 3. Check missing required Shape Data values & formula errors
      for (const shape of allShapes) {
        for (const cell of Object.values(shape.sheet.cells)) {
          if (cell.err) {
            const cellKey = `Sheet.${shape.id}.${cell.name}`;
            const msg = `Formula error on "${shape.name}" (${cell.name}): ${cell.err}`;
            issues.push(msg);
            logEntries.push({
              id: nextLogId('val'),
              timestamp,
              source: 'validation',
              severity: 'error',
              fileName,
              cellKey,
              message: msg,
            });
          }
        }
        const propSec = shape.sheet.sections.Property;
        if (propSec) {
          for (const row of propSec.rows) {
            const val = row.cells.Value?.value?.trim() ?? '';
            const label = row.cells.Label?.value || row.name || `Row ${row.index ?? ''}`;
            if (row.cells.Ask?.numericValue === 1 && !val) {
              const msg = `Missing required Shape Data "${label}" on "${shape.name}".`;
              issues.push(msg);
              logEntries.push({
                id: nextLogId('val'),
                timestamp,
                source: 'validation',
                severity: 'warning',
                fileName,
                message: msg,
              });
            }
          }
        }
      }

      if (logEntries.length === 0) {
        logEntries.push({
          id: nextLogId('val'),
          timestamp,
          source: 'validation',
          severity: 'info',
          fileName,
          message: 'Diagram validation passed',
        });
      }

      set((state) => ({
        diagnostics: issues,
        activityLog: appendActivityLog(state.activityLog, logEntries),
        statusMessage:
          issues.length === 0 ? 'Diagram validation passed with 0 issues.' : `Found ${issues.length} issue(s).`,
      }));
      return issues;
    },

    // -----------------------------------------------------------------------
    // Layers & Guides
    // -----------------------------------------------------------------------
    addLayer: (name, color = '#2B579A') => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page) return;

      const existingRows = page.sheet.sections.Layer?.rows ?? [];
      const nextIndex = existingRows.reduce((m, r) => Math.max(m, r.index ?? -1), -1) + 1;
      const newRow: VRow = {
        index: nextIndex,
        name,
        type: 'Row',
        cells: {
          Name: createCell('Name', name, { unit: 'STR' }),
          NameUniv: createCell('NameUniv', name, { unit: 'STR' }),
          Color: createCell('Color', color, { unit: 'COLOR' }),
          Visible: createCell('Visible', 1, { unit: 'BOOL' }),
          Print: createCell('Print', 1, { unit: 'BOOL' }),
          Active: createCell('Active', existingRows.length === 0 ? 1 : 0, { unit: 'BOOL' }),
          Lock: createCell('Lock', 0, { unit: 'BOOL' }),
          Snap: createCell('Snap', 1, { unit: 'BOOL' }),
          Glue: createCell('Glue', 1, { unit: 'BOOL' }),
          ColorTrans: createCell('ColorTrans', 0, { unit: 'PER' }),
        },
      };

      runCmd(
        createSetLayerCommand(activePageId, [...existingRows, newRow], { label: `Add Layer ${name}` }),
        activePageId,
      );
    },

    updateLayer: (index, patch) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      const existingRows = page?.sheet.sections.Layer?.rows;
      if (!existingRows) return;

      const nextRows = existingRows.map((row, idx) => {
        if ((row.index ?? idx) !== index) return row;
        const nextCells = { ...row.cells };
        for (const [key, val] of Object.entries(patch)) {
          if (val === undefined) continue;
          const num = Number(val);
          const isNumeric = val.trim() !== '' && Number.isFinite(num);
          nextCells[key] = createCell(key, isNumeric ? num : val, {
            numericValue: isNumeric ? num : undefined,
          });
        }
        return {
          ...row,
          ...(patch.Name !== undefined ? { name: patch.Name } : {}),
          cells: nextCells,
        };
      });

      runCmd(createSetLayerCommand(activePageId, nextRows, { label: 'Update Layer' }), activePageId);
    },

    deleteLayer: (index) => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      const existingRows = page?.sheet.sections.Layer?.rows;
      if (!existingRows) return;

      const nextRows = existingRows.filter((row, idx) => (row.index ?? idx) !== index);
      let current = doc;
      commandStack.beginTransaction('Delete Layer');
      current = commandStack.execute(createSetLayerCommand(activePageId, nextRows), current);

      for (const shape of findAllShapesRecursive(page.shapes)) {
        const indices = getLayerIndices(shape);
        if (indices.includes(index)) {
          const filtered = indices.filter((i) => i !== index).join(';');
          current = commandStack.execute(
            createSetCellCommand(
              { kind: 'shape', pageId: activePageId, shapeId: shape.id },
              'LayerMember',
              createCell('LayerMember', filtered, { unit: 'STR' }),
            ),
            current,
          );
        }
      }
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    assignSelectedToLayers: (layerIndices) => {
      const { doc, activePageId, selectedShapeIds } = get();
      if (selectedShapeIds.length === 0) return;

      const serialized = Array.from(new Set(layerIndices)).sort((a, b) => a - b).join(';');
      let current = doc;
      commandStack.beginTransaction('Assign Layers');
      for (const id of selectedShapeIds) {
        current = commandStack.execute(
          createSetCellCommand(
            { kind: 'shape', pageId: activePageId, shapeId: id },
            'LayerMember',
            createCell('LayerMember', serialized, { unit: 'STR' }),
          ),
          current,
        );
      }
      commandStack.commit();
      commitDoc(current, activePageId);
    },

    addGuide: (orientation, position) => {
      const pageId = get().activePageId;
      set((state) => {
        const current = state.guidesByPage[pageId] ?? [];
        const nextId = current.reduce((m, g) => Math.max(m, g.id), 0) + 1;
        return {
          guidesByPage: {
            ...state.guidesByPage,
            [pageId]: [...current, { id: nextId, orientation, position }],
          },
        };
      });
    },

    moveGuide: (id, position) => {
      const pageId = get().activePageId;
      set((state) => {
        const current = state.guidesByPage[pageId] ?? [];
        return {
          guidesByPage: {
            ...state.guidesByPage,
            [pageId]: current.map((g) => (g.id === id ? { ...g, position } : g)),
          },
        };
      });
    },

    deleteGuide: (id) => {
      const pageId = get().activePageId;
      set((state) => {
        const current = state.guidesByPage[pageId] ?? [];
        return {
          guidesByPage: {
            ...state.guidesByPage,
            [pageId]: current.filter((g) => g.id !== id),
          },
        };
      });
    },

    clearGuidesOnPage: (targetPageId) => {
      const pageId = targetPageId ?? get().activePageId;
      set((state) => ({
        guidesByPage: {
          ...state.guidesByPage,
          [pageId]: [],
        },
        statusMessage: 'Cleared all guides on page.',
      }));
    },

    // -----------------------------------------------------------------------
    // Stencils & Master Editing
    // -----------------------------------------------------------------------
    openStencilFile: async (bytes, fileName) => {
      const timestamp = new Date().toISOString();
      const format = getFileFormat(fileName);
      try {
        const { stencil, warnings } = await loadStencilFromBytes(bytes, fileName);
        const masterShapes: VShape[] = [];
        const cellErrors: Array<{ cellKey: string; error: string }> = [];

        for (const master of stencil.masters) {
          const collected = findAllShapesRecursive(master.shapes);
          masterShapes.push(...collected);
          for (const shape of collected) {
            collectSheetCellErrors(shape.sheet, `Master.${master.id}.Sheet.${shape.id}`, cellErrors);
          }
        }

        const logEntries: DiagnosticLogEntry[] = [
          ...warnings.map((w) => ({
            id: nextLogId('st'),
            timestamp,
            source: 'stencil' as const,
            severity: 'warning' as const,
            fileName,
            message: w,
          })),
          ...cellErrors.map((e) => ({
            id: nextLogId('fm'),
            timestamp,
            source: 'formula' as const,
            severity: 'error' as const,
            fileName,
            cellKey: e.cellKey,
            message: `Formula error in ${e.cellKey}: ${e.error}`,
          })),
        ];

        const errorCount = cellErrors.length;
        const warningCount = warnings.length;
        const status: FileLoadLogEntry['status'] =
          errorCount > 0 ? 'error' : warningCount > 0 ? 'warnings' : 'ok';

        if (logEntries.length === 0) {
          logEntries.push({
            id: nextLogId('st'),
            timestamp,
            source: 'stencil',
            severity: 'info',
            fileName,
            message: `Loaded stencil "${stencil.title}" (${stencil.masters.length} masters, ${masterShapes.length} shapes).`,
          });
        }

        const fileEntry: FileLoadLogEntry = {
          id: nextLogId('file'),
          timestamp,
          fileName,
          format,
          kind: 'stencil',
          pages: 0,
          masters: stencil.masters.length,
          shapes: masterShapes.length,
          warningCount,
          errorCount,
          status,
          summary: `Stencil "${stencil.title}" loaded`,
        };

        const errorStrings = cellErrors.map((e) => `Formula error in ${e.cellKey}: ${e.error}`);
        const newDiagnostics = [...warnings, ...errorStrings];

        set((state) => {
          const existingIds = new Set(state.stencils.map((s) => s.id));
          let uniqueId = stencil.id;
          let suffix = 2;
          while (existingIds.has(uniqueId)) {
            uniqueId = `${stencil.id}-${suffix}`;
            suffix += 1;
          }
          const loadedStencil: VStencil = { ...stencil, id: uniqueId, isDirty: false };
          return {
            stencils: [...state.stencils, loadedStencil],
            diagnostics: newDiagnostics.length > 0 ? [...state.diagnostics, ...newDiagnostics] : state.diagnostics,
            fileLoadLog: [...state.fileLoadLog, fileEntry],
            activityLog: appendActivityLog(state.activityLog, logEntries),
            statusMessage: `Loaded stencil "${stencil.title}" (${stencil.masters.length} masters).`,
          };
        });
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        const fileEntry: FileLoadLogEntry = {
          id: nextLogId('file'),
          timestamp,
          fileName,
          format,
          kind: 'stencil',
          pages: 0,
          masters: 0,
          shapes: 0,
          warningCount: 0,
          errorCount: 1,
          status: 'error',
          summary: message,
        };
        const logEntry: DiagnosticLogEntry = {
          id: nextLogId('st'),
          timestamp,
          source: 'stencil',
          severity: 'error',
          fileName,
          message: `Failed to load stencil "${fileName}": ${message}`,
        };
        set((state) => ({
          fileLoadLog: [...state.fileLoadLog, fileEntry],
          activityLog: appendActivityLog(state.activityLog, [logEntry]),
          diagnostics: [...state.diagnostics, logEntry.message],
          statusMessage: `Failed to load stencil: ${message}`,
        }));
      }
    },

    restoreRememberedStencils: async () => {
      if (restoredRememberedStencilsAttempted || typeof indexedDB === 'undefined') {
        return;
      }
      restoredRememberedStencilsAttempted = true;
      const saved = await listOpenedStencils();
      if (saved.length === 0) return;

      for (const entry of saved) {
        const alreadyLoaded = get().stencils.some(
          (s) => s.fileName.trim().toLowerCase() === entry.fileName.trim().toLowerCase(),
        );
        if (alreadyLoaded) continue;

        const res = await reopenRememberedStencilHandle(entry);
        if (res.ok) {
          await get().openStencilFile(res.bytes, res.file.name);
        } else {
          await removeOpenedStencil(entry.id);
          const warnEntry: DiagnosticLogEntry = {
            id: nextLogId('st'),
            timestamp: new Date().toISOString(),
            source: 'stencil',
            severity: 'warning',
            fileName: entry.fileName,
            message: `Could not reopen remembered stencil "${entry.fileName}" (${res.reason}). Removed from saved stencils.`,
          };
          set((state) => ({
            activityLog: appendActivityLog(state.activityLog, [warnEntry]),
            diagnostics: [...state.diagnostics, warnEntry.message],
            statusMessage: warnEntry.message,
          }));
        }
      }
    },

    closeStencil: (stencilId) => {
      if (stencilId.startsWith('builtin-')) return;
      const { stencils, editingMaster } = get();
      const target = stencils.find((s) => s.id === stencilId);
      if (!target) return;
      if (editingMaster && editingMaster.stencilId === stencilId) {
        get().finishEditMaster(false);
      }
      void removeOpenedStencilByFileName(target.fileName);
      set((state) => ({
        stencils: state.stencils.filter((s) => s.id !== stencilId),
        statusMessage: `Closed stencil "${target.title}".`,
      }));
    },

    clearRememberedStencils: async () => {
      const { stencils, editingMaster } = get();
      if (editingMaster && !editingMaster.stencilId.startsWith('builtin-')) {
        get().finishEditMaster(false);
      }
      const clearedDbCount = await clearOpenedStencils();
      const nonBuiltinCount = stencils.filter((s) => !s.id.startsWith('builtin-')).length;
      const totalCleared = Math.max(clearedDbCount, nonBuiltinCount);
      set((state) => ({
        stencils: state.stencils.filter((s) => s.id.startsWith('builtin-')),
        statusMessage:
          totalCleared > 0
            ? `Cleared ${totalCleared} saved stencil(s) from IndexedDB and workspace.`
            : 'Cleared saved stencil data from IndexedDB.',
      }));
      return totalCleared;
    },

    createCustomStencil: (title) => {
      const cleanTitle = title.trim() || 'Custom Stencil';
      const id = `custom-${Date.now()}-${Math.floor(Math.random() * 1000)}`;
      const stencil: VStencil = {
        id,
        title: cleanTitle,
        fileName: `${cleanTitle.replace(/\s+/g, '_')}.vssx`,
        readOnly: false,
        isDirty: true,
        masters: [],
      };
      set((state) => ({
        stencils: [...state.stencils, stencil],
        statusMessage: `Created stencil "${cleanTitle}".`,
      }));
      return stencil;
    },

    addSelectedShapeToStencil: (stencilId, name) => {
      const { doc, activePageId, selectedShapeIds, stencils } = get();
      const page = getPageById(doc, activePageId);
      const stencil = stencils.find((s) => s.id === stencilId);
      if (!page || !stencil || stencil.readOnly || selectedShapeIds.length === 0) return;

      const shape = findShapeRecursive(page.shapes, selectedShapeIds[0]);
      if (!shape) return;

      const maxMasterId = stencils.reduce(
        (m, st) => st.masters.reduce((mm, master) => Math.max(mm, master.id), m),
        5000,
      );
      const masterId = maxMasterId + 1;
      const masterName = name?.trim() || getShapeTextString(shape) || shape.name;

      const templateShape = cloneShapeDeep(shape);
      templateShape.id = 1;
      delete templateShape.masterId;
      delete templateShape.masterShapeId;

      const master = createMaster({
        id: masterId,
        name: masterName,
        nameU: masterName,
        shapes: [templateShape],
      });

      set({
        stencils: stencils.map((s) =>
          s.id === stencilId ? { ...s, isDirty: true, masters: [...s.masters, master] } : s,
        ),
        statusMessage: `Added "${masterName}" to stencil "${stencil.title}".`,
      });
    },

    sanitizeStencilColouring: () => {
      const { doc, activePageId } = get();
      const page = getPageById(doc, activePageId);
      if (!page || page.shapes.length === 0) return;

      const { doc: evalDoc } = evaluatePageCopy(doc, activePageId);
      const evalPage = getPageById(evalDoc, activePageId);
      const evalShapeMap = evalPage ? buildShapeMapRecursive(evalPage.shapes) : new Map<number, VShape>();

      const sharedMasterIds = new Set<number>();
      const collectMasterIds = (sh: VShape, out: Set<number>): void => {
        if (sh.masterId !== undefined) out.add(sh.masterId);
        sh.shapes.forEach((child) => collectMasterIds(child, out));
      };
      for (const p of doc.pages) {
        if (p.id === activePageId) continue;
        p.shapes.forEach((sh) => collectMasterIds(sh, sharedMasterIds));
      }

      const prevShapes = structuredClone(page.shapes);
      const nextShapes = structuredClone(page.shapes);

      const res = sanitizeColouring(nextShapes, {
        findMaster: (sh) => findMasterShape(evalDoc, sh),
        resolveEvaluatedCell: (sh, cellName, sectionKey, rowSelector) => {
          const evalShape = evalShapeMap.get(sh.id);
          if (!evalShape) return undefined;
          return resolveShapeCell(evalDoc, evalShape, cellName, sectionKey, rowSelector)?.cell;
        },
        shouldSuppressInheritedRows: (sh) =>
          sh.masterId !== undefined && sharedMasterIds.has(sh.masterId),
      });

      const masterIds = new Set<number>();
      nextShapes.forEach((sh) => collectMasterIds(sh, masterIds));

      const prevMasters = doc.masters;
      const nextMasters = { ...doc.masters };
      let masterFrozen = 0;
      let masterActions = 0;
      let masterFlags = 0;
      let masterRemaining = 0;
      for (const mid of masterIds) {
        if (sharedMasterIds.has(mid)) continue;
        const m = doc.masters[mid];
        if (!m) continue;
        const clone = structuredClone(m);
        const mr = sanitizeColouring(clone.shapes);
        masterFrozen += mr.frozenCells;
        masterActions += mr.removedActions;
        masterFlags += mr.removedFlags;
        masterRemaining += mr.remainingReferences;
        nextMasters[mid] = clone;
      }

      const totalFrozen = res.frozenCells + masterFrozen;
      const totalActions = res.removedActions + masterActions;
      const totalFlags = res.removedFlags + masterFlags;
      const totalRemaining = res.remainingReferences + masterRemaining;

      const pageId = activePageId;
      const cmd: Command<VDocument> = {
        label: 'Sanitize Stencil Colouring',
        execute(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          pages[i] = { ...d.pages[i], shapes: structuredClone(nextShapes) };
          return { ...d, pages, masters: nextMasters };
        },
        undo(d) {
          const i = d.pages.findIndex((p) => p.id === pageId);
          if (i === -1) return d;
          const pages = d.pages.slice();
          pages[i] = { ...d.pages[i], shapes: structuredClone(prevShapes) };
          return { ...d, pages, masters: prevMasters };
        },
      };
      const nextDoc = commandStack.execute(cmd, doc);
      commitDoc(nextDoc, pageId);
      set({
        statusMessage:
          totalFrozen + totalActions + totalFlags === 0
            ? 'Sanitize Colouring: nothing to sanitize on this sheet.'
            : `Sanitize Colouring: froze ${totalFrozen} cells, removed ${totalActions} actions and ${totalFlags} flags` +
              (totalRemaining > 0 ? ` (${totalRemaining} references remain)` : '') +
              '.',
      });
    },

    sanitizeOpenStencilsColouring: () => {
      const { stencils } = get();
      let frozen = 0;
      let actions = 0;
      let flags = 0;
      let count = 0;
      let modifiedStencils = 0;
      const next = stencils.map((st) => {
        if (st.id.startsWith('builtin-')) return st;
        count += 1;
        let stFrozen = 0;
        let stActions = 0;
        let stFlags = 0;
        const masters = st.masters.map((m) => {
          const clone = structuredClone(m);
          const r = sanitizeColouring(clone.shapes);
          stFrozen += r.frozenCells;
          stActions += r.removedActions;
          stFlags += r.removedFlags;
          return clone;
        });
        frozen += stFrozen;
        actions += stActions;
        flags += stFlags;
        const changed = stFrozen + stActions + stFlags > 0;
        if (changed) modifiedStencils += 1;
        return changed ? { ...st, isDirty: true, masters } : { ...st, masters };
      });
      set({
        stencils: next,
        statusMessage:
          count === 0
            ? 'Sanitize Colouring: no opened (non built-in) stencils to sanitize.'
            : frozen + actions + flags === 0
              ? `Sanitize Colouring (${count} stencil${count === 1 ? '' : 's'}): already clean.`
              : `Sanitize Colouring (${modifiedStencils}/${count} stencil${count === 1 ? '' : 's'}): froze ${frozen} cells, removed ${actions} actions and ${flags} flags. Export modified stencils to save.`,
      });
    },

    clearMasterLinking: () => {
      const { doc } = get();
      const prevDoc = doc;
      const { doc: clearedDoc, detachedShapes, clearedMasters } = clearDocumentMasterLinking(doc);
      if (detachedShapes === 0 && clearedMasters === 0) {
        set({
          statusMessage:
            'Clear Master Linking: no saved masters or master links found in this sheet.',
        });
        return;
      }

      const cmd: Command<VDocument> = {
        label: 'Clear Master Linking',
        execute() {
          return structuredClone(clearedDoc);
        },
        undo() {
          return prevDoc;
        },
      };
      const nextDoc = commandStack.execute(cmd, doc);
      commitDocAllPages(nextDoc, {
        editingMaster: null,
        statusMessage: `Cleared ${clearedMasters} saved master${clearedMasters === 1 ? '' : 's'} and detached ${detachedShapes} shape${detachedShapes === 1 ? '' : 's'} from master links.`,
      });
    },

    addStencilSectionHeader: (stencilId, label, insertIndex) => {
      const { stencils } = get();
      const stencil = stencils.find((s) => s.id === stencilId);
      if (!stencil) return null;

      const maxMasterId = stencils.reduce(
        (m, st) => st.masters.reduce((mm, master) => Math.max(mm, master.id), m),
        5000,
      );
      const header = createSectionHeaderMaster(maxMasterId + 1, label);
      const clampedIdx =
        insertIndex !== undefined
          ? Math.max(0, Math.min(stencil.masters.length, insertIndex))
          : stencil.masters.length;
      const nextMasters = [...stencil.masters];
      nextMasters.splice(clampedIdx, 0, header);

      set({
        stencils: stencils.map((s) =>
          s.id === stencilId ? { ...s, isDirty: true, masters: nextMasters } : s,
        ),
        statusMessage: `Added section header "${header.name}" to "${stencil.title}".`,
      });
      return header;
    },

    renameStencilMaster: (stencilId, masterId, nextLabel) => {
      const clean = nextLabel.trim();
      if (!clean) return;
      set((state) => ({
        stencils: state.stencils.map((s) => {
          if (s.id !== stencilId) return s;
          return {
            ...s,
            isDirty: true,
            masters: s.masters.map((m) => {
              if (m.id !== masterId) return m;
              const formatted = isSectionDividerMaster(m)
                ? formatVisioSectionHeaderName(clean)
                : clean;
              return { ...m, name: formatted, nameU: formatted };
            }),
          };
        }),
      }));
    },

    deleteStencilMaster: (stencilId, masterId) => {
      set((state) => ({
        stencils: state.stencils.map((s) =>
          s.id === stencilId
            ? { ...s, isDirty: true, masters: s.masters.filter((m) => m.id !== masterId) }
            : s,
        ),
        statusMessage: 'Removed item from stencil.',
      }));
    },

    moveStencilMaster: (sourceStencilId, masterId, targetStencilId, targetIndex) => {
      const { stencils } = get();
      const source = stencils.find((s) => s.id === sourceStencilId);
      const target = stencils.find((s) => s.id === targetStencilId);
      if (!source || !target) return;

      const sourceIdx = source.masters.findIndex((m) => m.id === masterId);
      if (sourceIdx === -1) return;
      const item = source.masters[sourceIdx];

      if (sourceStencilId === targetStencilId) {
        const clamped = Math.max(0, Math.min(source.masters.length, targetIndex));
        let insertAt = clamped > sourceIdx ? clamped - 1 : clamped;
        insertAt = Math.max(0, Math.min(source.masters.length - 1, insertAt));
        if (insertAt === sourceIdx) return;

        const nextMasters = [...source.masters];
        nextMasters.splice(sourceIdx, 1);
        nextMasters.splice(insertAt, 0, item);

        set({
          stencils: stencils.map((s) =>
            s.id === sourceStencilId ? { ...s, isDirty: true, masters: nextMasters } : s,
          ),
          statusMessage: `Moved "${item.name.replace(/^[-\s]+|[-\s]+$/g, '') || item.name}" in "${source.title}".`,
        });
        return;
      }

      // Cross-stencil move: ensure master ID stays unique in the destination stencil
      let movedItem = item;
      if (target.masters.some((m) => m.id === item.id)) {
        const maxId = stencils.reduce(
          (m, st) => st.masters.reduce((mm, mmaster) => Math.max(mm, mmaster.id), m),
          5000,
        );
        movedItem = { ...item, id: maxId + 1 };
      }

      const nextSourceMasters = source.masters.filter((m) => m.id !== masterId);
      const nextTargetMasters = [...target.masters];
      const clamped = Math.max(0, Math.min(nextTargetMasters.length, targetIndex));
      nextTargetMasters.splice(clamped, 0, movedItem);

      set({
        stencils: stencils.map((s) => {
          if (s.id === sourceStencilId) return { ...s, isDirty: true, masters: nextSourceMasters };
          if (s.id === targetStencilId) return { ...s, isDirty: true, masters: nextTargetMasters };
          return s;
        }),
        statusMessage: `Moved "${movedItem.name.replace(/^[-\s]+|[-\s]+$/g, '') || movedItem.name}" to "${target.title}".`,
      });
    },

    exportStencil: async (stencilId) => {
      const stencil = get().stencils.find((s) => s.id === stencilId);
      if (!stencil) {
        throw new Error(`Stencil "${stencilId}" not found.`);
      }
      const bytes = await exportStencilToVssx(stencil);
      set((state) => ({
        stencils: state.stencils.map((s) =>
          s.id === stencilId ? { ...s, isDirty: false } : s,
        ),
      }));
      return bytes;
    },

    startEditMaster: (stencilId, masterId) => {
      const { doc, activePageId, stencils, editingMaster } = get();
      if (editingMaster) return;

      const stencil = stencils.find((s) => s.id === stencilId);
      const master = stencil?.masters.find((m) => m.id === masterId);
      if (!stencil || !master) return;

      const tempPageId = getNextPageId(doc);
      const tempPage = createPage({
        id: tempPageId,
        name: `[Master] ${master.name}`,
        width: 4,
        height: 4,
        shapes: master.shapes.map((s) => {
          const copy = cloneShapeDeep(s);
          copy.sheet.cells.PinX = createCell('PinX', 2, { unit: 'IN', formula: '2 in' });
          copy.sheet.cells.PinY = createCell('PinY', 2, { unit: 'IN', formula: '2 in' });
          return copy;
        }),
      });

      const nextDoc: VDocument = {
        ...doc,
        pages: [...doc.pages, tempPage],
      };

      commitDoc(nextDoc, tempPageId, {
        activePageId: tempPageId,
        selectedShapeIds: tempPage.shapes[0] ? [tempPage.shapes[0].id] : [],
        editingMaster: {
          stencilId,
          masterId,
          returnPageId: activePageId,
        },
        statusMessage: `Editing master "${master.name}".`,
      });
    },

    finishEditMaster: (save) => {
      const { doc, activePageId, editingMaster, stencils } = get();
      if (!editingMaster) return;

      const tempPage = getPageById(doc, activePageId);
      let nextStencils = stencils;
      let nextMasters = doc.masters;

      if (save && tempPage) {
        const updatedShapes = tempPage.shapes.map((s) => cloneShapeDeep(s));
        nextStencils = stencils.map((st) => {
          if (st.id !== editingMaster.stencilId) return st;
          return {
            ...st,
            isDirty: true,
            masters: st.masters.map((m) =>
              m.id === editingMaster.masterId ? { ...m, shapes: updatedShapes } : m,
            ),
          };
        });

        const existingMaster = doc.masters[editingMaster.masterId];
        if (existingMaster) {
          nextMasters = {
            ...doc.masters,
            [editingMaster.masterId]: {
              ...existingMaster,
              shapes: updatedShapes.map((s) => cloneShapeDeep(s)),
            },
          };
        }
      }

      const nextPages = doc.pages.filter((p) => p.id !== activePageId);
      const returnId = nextPages.some((p) => p.id === editingMaster.returnPageId)
        ? editingMaster.returnPageId
        : (nextPages[0]?.id ?? 0);

      const nextDoc: VDocument = {
        ...doc,
        masters: nextMasters,
        pages: nextPages,
      };

      commitDoc(nextDoc, returnId, {
        activePageId: returnId,
        selectedShapeIds: [],
        editingMaster: null,
        stencils: nextStencils,
        statusMessage: save ? 'Master changes saved.' : 'Master editing cancelled.',
      });
    },

    // -----------------------------------------------------------------------
    // File I/O & Templates
    // -----------------------------------------------------------------------
    newDocument: (template = 'flowchart') => {
      const prevState = get();
      const updatedPrev = prevState.hasOpenDocument
        ? prevState.openDocuments.map((s) =>
            s.id === prevState.activeDocumentId
              ? {
                  ...s,
                  doc: prevState.doc,
                  activePageId: prevState.activePageId,
                  selectedShapeIds: prevState.selectedShapeIds,
                  zoom: prevState.zoom,
                  panX: prevState.panX,
                  panY: prevState.panY,
                  guidesByPage: prevState.guidesByPage,
                  hasUnsavedChanges: prevState.hasUnsavedChanges,
                  legacyUpgradePrompt: prevState.legacyUpgradePrompt,
                }
              : s,
          )
        : [];

      const newId = `doc-${nextDocSessionSeq++}`;
      const nextStack = new CommandStack<VDocument>({ maxDepth: 100 });
      commandStacks.set(newId, nextStack);
      commandStack = nextStack;

      const { doc, selectedIds } = createTemplateDocument(template);
      const nextPageId = doc.pages[0]?.id ?? 0;
      const nextZoom = template === 'blank' ? 0.7 : 0.9;
      const nextSession: OpenDocumentSession = {
        id: newId,
        doc,
        activePageId: nextPageId,
        selectedShapeIds: selectedIds,
        zoom: nextZoom,
        panX: 0,
        panY: 0,
        guidesByPage: {},
        hasUnsavedChanges: false,
        legacyUpgradePrompt: false,
      };

      set({
        hasOpenDocument: true,
        openDocuments: [...updatedPrev, nextSession],
        activeDocumentId: newId,
        doc,
        activePageId: nextPageId,
        selectedShapeIds: selectedIds,
        selectedConnectionPoint: null,
        editingTextShapeId: null,
        activeTextSelection: null,
        editingMaster: null,
        diagnostics: [],
        legacyUpgradePrompt: false,
        hasUnsavedChanges: false,
        guidesByPage: {},
        panX: 0,
        panY: 0,
        zoom: nextZoom,
        activeInspectorTab: 'details',
        showBackstage: false,
        statusMessage: `Created new ${template} drawing.`,
        ...syncHistory(),
      });
      void get().restoreRememberedStencils();
    },

    switchDocument: (docId) => {
      const state = get();
      if (docId === state.activeDocumentId) return;
      const target = state.openDocuments.find((s) => s.id === docId);
      if (!target) return;

      const updatedSessions = state.openDocuments.map((s) =>
        s.id === state.activeDocumentId
          ? {
              ...s,
              doc: state.doc,
              activePageId: state.activePageId,
              selectedShapeIds: state.selectedShapeIds,
              zoom: state.zoom,
              panX: state.panX,
              panY: state.panY,
              guidesByPage: state.guidesByPage,
              hasUnsavedChanges: state.hasUnsavedChanges,
              legacyUpgradePrompt: state.legacyUpgradePrompt,
            }
          : s,
      );

      let nextStack = commandStacks.get(docId);
      if (!nextStack) {
        nextStack = new CommandStack<VDocument>({ maxDepth: 100 });
        commandStacks.set(docId, nextStack);
      }
      commandStack = nextStack;

      set({
        openDocuments: updatedSessions,
        activeDocumentId: docId,
        doc: target.doc,
        activePageId: target.activePageId,
        selectedShapeIds: target.selectedShapeIds,
        selectedConnectionPoint: null,
        editingTextShapeId: null,
        activeTextSelection: null,
        editingMaster: null,
        zoom: target.zoom,
        panX: target.panX,
        panY: target.panY,
        guidesByPage: target.guidesByPage,
        hasUnsavedChanges: target.hasUnsavedChanges,
        legacyUpgradePrompt: target.legacyUpgradePrompt,
        statusMessage: `Switched to "${target.doc.metadata.fileName}".`,
        ...syncHistory(),
      });
    },

    requestCloseDocument: (docId) => {
      const state = get();
      const target = state.openDocuments.find((s) => s.id === docId);
      if (!target) return;
      const isDirty =
        docId === state.activeDocumentId ? state.hasUnsavedChanges : target.hasUnsavedChanges;
      if (!isDirty) {
        get().closeDocument(docId);
        return;
      }
      set({ pendingCloseDocumentId: docId });
    },

    cancelCloseDocument: () => {
      set({ pendingCloseDocumentId: null });
    },

    closeDocument: (docId) => {
      const state = get();
      const idx = state.openDocuments.findIndex((s) => s.id === docId);
      if (idx === -1) return;
      const nextPendingCloseId =
        state.pendingCloseDocumentId === docId ? null : state.pendingCloseDocumentId;
      const closedName =
        docId === state.activeDocumentId
          ? state.doc.metadata.fileName
          : state.openDocuments[idx].doc.metadata.fileName;

      if (state.openDocuments.length <= 1) {
        commandStacks.delete(docId);
        const newId = `doc-${nextDocSessionSeq++}`;
        const nextStack = new CommandStack<VDocument>({ maxDepth: 100 });
        commandStacks.set(newId, nextStack);
        commandStack = nextStack;
        const { doc } = createTemplateDocument('blank');
        const nextPageId = doc.pages[0]?.id ?? 0;
        set({
          hasOpenDocument: false,
          openDocuments: [],
          activeDocumentId: '',
          pendingCloseDocumentId: null,
          doc,
          activePageId: nextPageId,
          selectedShapeIds: [],
          selectedConnectionPoint: null,
          editingTextShapeId: null,
          activeTextSelection: null,
          editingMaster: null,
          diagnostics: [],
          legacyUpgradePrompt: false,
          hasUnsavedChanges: false,
          guidesByPage: {},
          panX: 0,
          panY: 0,
          zoom: 0.7,
          statusMessage: `Closed "${closedName}".`,
          ...syncHistory(),
        });
        return;
      }

      const remaining = state.openDocuments.filter((s) => s.id !== docId);
      commandStacks.delete(docId);

      if (docId !== state.activeDocumentId) {
        set({
          openDocuments: remaining,
          pendingCloseDocumentId: nextPendingCloseId,
          statusMessage: `Closed "${closedName}".`,
        });
        return;
      }

      const nextTarget = remaining[Math.min(idx, remaining.length - 1)];
      let nextStack = commandStacks.get(nextTarget.id);
      if (!nextStack) {
        nextStack = new CommandStack<VDocument>({ maxDepth: 100 });
        commandStacks.set(nextTarget.id, nextStack);
      }
      commandStack = nextStack;

      set({
        openDocuments: remaining,
        activeDocumentId: nextTarget.id,
        pendingCloseDocumentId: nextPendingCloseId,
        doc: nextTarget.doc,
        activePageId: nextTarget.activePageId,
        selectedShapeIds: nextTarget.selectedShapeIds,
        selectedConnectionPoint: null,
        editingTextShapeId: null,
        activeTextSelection: null,
        editingMaster: null,
        zoom: nextTarget.zoom,
        panX: nextTarget.panX,
        panY: nextTarget.panY,
        guidesByPage: nextTarget.guidesByPage,
        hasUnsavedChanges: nextTarget.hasUnsavedChanges,
        legacyUpgradePrompt: nextTarget.legacyUpgradePrompt,
        statusMessage: `Closed "${closedName}". Switched to "${nextTarget.doc.metadata.fileName}".`,
        ...syncHistory(),
      });
    },

    openFileBytes: async (bytes, fileName) => {
      const lower = fileName.toLowerCase();
      const isLegacy = lower.endsWith('.vsd') || lower.endsWith('.vss') || lower.endsWith('.vst');
      const isStencil = lower.endsWith('.vssx') || lower.endsWith('.vssm') || lower.endsWith('.vss');
      const timestamp = new Date().toISOString();
      const format = getFileFormat(fileName);

      try {
        if (isStencil) {
          await get().openStencilFile(bytes, fileName);
          return;
        }

        let loadedDoc: VDocument;
        let warnings: string[] = [];

        if (isLegacy) {
          const result = readVsd(bytes, fileName);
          loadedDoc = result.document;
          warnings = result.warnings;
        } else {
          const result = await readVsdx(bytes, { fileName });
          loadedDoc = result.document;
          warnings = result.warnings;
        }

        if (loadedDoc.pages.length === 0) {
          loadedDoc.pages.push(createPage({ id: 0, name: 'Page-1' }));
        }

        const newDocId = `doc-${nextDocSessionSeq++}`;
        const nextStack = new CommandStack<VDocument>({ maxDepth: 100 });
        commandStacks.set(newDocId, nextStack);
        commandStack = nextStack;
        const evalRes = evaluator.evaluateDocument(loadedDoc);
        const evalErrors = evalRes.errors.map((e) => `Formula error in ${e.cellKey}: ${e.error}`);
        const cycleErrors = evalRes.cycles.map((c) => `Circular reference detected: ${c.join(' -> ')}`);

        const pageCount = loadedDoc.pages.length;
        const masterCount = Object.keys(loadedDoc.masters).length;
        const totalShapes = loadedDoc.pages.reduce(
          (sum, p) => sum + findAllShapesRecursive(p.shapes).length,
          0,
        );

        const logEntries: DiagnosticLogEntry[] = [
          ...warnings.map((w) => ({
            id: nextLogId('file'),
            timestamp,
            source: 'file' as const,
            severity: 'warning' as const,
            fileName,
            message: w,
          })),
          ...evalRes.errors.map((e) => ({
            id: nextLogId('fm'),
            timestamp,
            source: 'formula' as const,
            severity: 'error' as const,
            fileName,
            cellKey: e.cellKey,
            message: `Formula error in ${e.cellKey}: ${e.error}`,
          })),
          ...cycleErrors.map((msg) => ({
            id: nextLogId('fm'),
            timestamp,
            source: 'formula' as const,
            severity: 'error' as const,
            fileName,
            message: msg,
          })),
        ];

        const errorCount = evalRes.errors.length + cycleErrors.length;
        const warningCount = warnings.length;
        const status: FileLoadLogEntry['status'] =
          errorCount > 0 ? 'error' : warningCount > 0 ? 'warnings' : 'ok';

        if (logEntries.length === 0) {
          logEntries.push({
            id: nextLogId('file'),
            timestamp,
            source: 'file',
            severity: 'info',
            fileName,
            message: `Opened "${fileName}" (${pageCount} pages, ${masterCount} masters, ${totalShapes} shapes).`,
          });
        }

        const fileEntry: FileLoadLogEntry = {
          id: nextLogId('file'),
          timestamp,
          fileName,
          format,
          kind: 'drawing',
          pages: pageCount,
          masters: masterCount,
          shapes: totalShapes,
          warningCount,
          errorCount,
          status,
          summary: isLegacy ? 'Legacy binary file upgraded in memory' : 'Drawing opened',
        };

        set((state) => {
          const updatedPrev = state.hasOpenDocument
            ? state.openDocuments.map((s) =>
                s.id === state.activeDocumentId
                  ? {
                      ...s,
                      doc: state.doc,
                      activePageId: state.activePageId,
                      selectedShapeIds: state.selectedShapeIds,
                      zoom: state.zoom,
                      panX: state.panX,
                      panY: state.panY,
                      guidesByPage: state.guidesByPage,
                      hasUnsavedChanges: state.hasUnsavedChanges,
                      legacyUpgradePrompt: state.legacyUpgradePrompt,
                    }
                  : s,
              )
            : [];
          const nextPageId = loadedDoc.pages[0].id;
          const nextSession: OpenDocumentSession = {
            id: newDocId,
            doc: loadedDoc,
            activePageId: nextPageId,
            selectedShapeIds: [],
            zoom: state.zoom,
            panX: 0,
            panY: 0,
            guidesByPage: {},
            hasUnsavedChanges: false,
            legacyUpgradePrompt: isLegacy,
          };
          return {
            hasOpenDocument: true,
            openDocuments: [...updatedPrev, nextSession],
            activeDocumentId: newDocId,
            doc: loadedDoc,
            activePageId: nextPageId,
            selectedShapeIds: [],
            selectedConnectionPoint: null,
            editingTextShapeId: null,
            activeTextSelection: null,
            editingMaster: null,
            diagnostics: [...warnings, ...evalErrors, ...cycleErrors],
            fileLoadLog: [...state.fileLoadLog, fileEntry],
            activityLog: appendActivityLog(state.activityLog, logEntries),
            legacyUpgradePrompt: isLegacy,
            hasUnsavedChanges: false,
            guidesByPage: {},
            activeInspectorTab: 'details',
            showBackstage: false,
            panX: 0,
            panY: 0,
            statusMessage: isLegacy
              ? `Opened legacy file "${fileName}". Save will upgrade to .vsdx.`
              : `Opened "${fileName}".`,
            ...syncHistory(),
          };
        });
        void get().restoreRememberedStencils();
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        const fileEntry: FileLoadLogEntry = {
          id: nextLogId('file'),
          timestamp,
          fileName,
          format,
          kind: 'drawing',
          pages: 0,
          masters: 0,
          shapes: 0,
          warningCount: 0,
          errorCount: 1,
          status: 'error',
          summary: message,
        };
        const logEntry: DiagnosticLogEntry = {
          id: nextLogId('file'),
          timestamp,
          source: 'file',
          severity: 'error',
          fileName,
          message: `Failed to open "${fileName}": ${message}`,
        };
        set((state) => ({
          fileLoadLog: [...state.fileLoadLog, fileEntry],
          activityLog: appendActivityLog(state.activityLog, [logEntry]),
          diagnostics: [...state.diagnostics, logEntry.message],
          statusMessage: `Failed to open "${fileName}": ${message}`,
        }));
      }
    },

    saveDocumentBytes: async (format) => {
      const { activeDocumentId } = get();
      return get().saveDocumentBytesForId(activeDocumentId, format);
    },

    saveDocumentBytesForId: async (docId, format) => {
      const state = get();
      const isActive = docId === state.activeDocumentId || !docId;
      const targetSession = state.openDocuments.find((s) => s.id === docId);
      const sourceDoc = isActive ? state.doc : targetSession?.doc;
      if (!sourceDoc) {
        throw new Error(`Document session "${docId}" not found.`);
      }
      const docCopy: VDocument = structuredClone(sourceDoc);
      evaluator.evaluateDocument(docCopy);
      docCopy.metadata.modifiedAt = new Date().toISOString();
      const bytes = await writeVsdx(docCopy, format ? { format } : undefined);
      if (isActive) {
        set((curr) => ({
          doc: docCopy,
          legacyUpgradePrompt: false,
          hasUnsavedChanges: false,
          openDocuments: curr.openDocuments.map((s) =>
            s.id === curr.activeDocumentId
              ? { ...s, doc: docCopy, hasUnsavedChanges: false, legacyUpgradePrompt: false }
              : s,
          ),
          statusMessage: `Saved "${docCopy.metadata.fileName}".`,
        }));
      } else {
        set((curr) => ({
          openDocuments: curr.openDocuments.map((s) =>
            s.id === docId
              ? { ...s, doc: docCopy, hasUnsavedChanges: false, legacyUpgradePrompt: false }
              : s,
          ),
          statusMessage: `Saved "${docCopy.metadata.fileName}".`,
        }));
      }
      return bytes;
    },
  };
});
