/**
 * Visio ShapeSheet DAG Dependency Tracker & Topological Evaluator.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Builds a dependency DAG across DocumentSheet, PageSheet, and all shapes
 * (including nested Group sub-shapes), detects circular references with
 * `#REF!`, evaluates formulas in topological order, and supports coordinate
 * transforms for `PAR(PNT(...))`, `LOCTOPAR`, and `PARTOLOC` glue formulas.
 */

import type {
  VCell,
  VDocument,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
} from '@/types/visio';
import {
  extractCellRefs,
  FormulaSyntaxError,
  parseFormula,
  type AstNode,
  type CallNode,
  type CellRefNode,
} from '@/core/shapesheet/parser';
import {
  asBoolean,
  asNumber,
  asString,
  boolVal,
  emptyVal,
  errVal,
  evaluateBuiltinFunction,
  numVal,
  pntVal,
  strVal,
  type FormulaErrorCode,
  type FormulaValue,
  type FunctionEvalContext,
  type PageEvalInfo,
} from '@/core/shapesheet/functions';
import {
  findMasterShape,
  resolveDocumentCell,
  resolvePageCell,
  resolveShapeCell,
  type RowSelector,
} from '@/core/shapesheet/inheritance';
import {
  findShapeChain,
  pageToShapeLocal,
  shapeLocalToPage,
} from '@/core/geometry/transforms';

/** Result summary returned after evaluating a Visio page or document. */
export interface EvaluationResult {
  updatedCells: number;
  errors: Array<{ cellKey: string; error: string }>;
  cycles: string[][];
}

/** Resolved write target produced by evaluating a `SETATREF(...)` formula write-back. */
export interface SetAtRefWriteTarget {
  shapeId: number;
  sectionKey?: string;
  rowKey?: string | number;
  cellName: string;
  computedValue: number;
}

/** Single cell patch produced by executing a shape Action formula (`SETF`). */
export interface ShapeCellPatch {
  shapeId: number;
  sectionKey?: string;
  rowKey?: string | number;
  cellName: string;
  cell: VCell;
  clonedFromMasterRow?: VRow;
}

/** Result of executing a shape `Actions` / `Action` row formula. */
export interface ExecuteShapeActionResult {
  menuLabel: string;
  patches: ShapeCellPatch[];
}

const KNOWN_ERROR_CODES = new Set<string>([
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
]);

const HEX_COLOR_RE = /^#(?:[0-9a-f]{3}|[0-9a-f]{4}|[0-9a-f]{6}|[0-9a-f]{8})$/i;

const INH_OR_NO_FORMULA_RE = /^(?:inh|no\s+formula)$/i;

const TRANSFORM_CELL_NAMES = [
  'PinX',
  'PinY',
  'Width',
  'Height',
  'LocPinX',
  'LocPinY',
  'Angle',
  'FlipX',
  'FlipY',
] as const;

const PARENT_SPACE_CELLS = new Set<string>([
  'PINX',
  'PINY',
  'BEGINX',
  'BEGINY',
  'ENDX',
  'ENDY',
]);

const TEXT_CELL_NAMES = new Set<string>([
  'LABEL',
  'PROMPT',
  'FORMAT',
  'SORTKEY',
  'COMMENT',
  'NAME',
  'NAMEUNIV',
  'TIP',
  'BULLETSTR',
  'LAYERMEMBER',
]);

const FLOAT_EPSILON = 1e-12;

// ---------------------------------------------------------------------------
// Top-Level Formula Inspection Helpers
// ---------------------------------------------------------------------------

/**
 * Returns `true` if the top-level expression of `formula` is wrapped in
 * `GUARD(...)` or `THEMEGUARD(...)` (case-insensitive).
 */
export function isGuarded(formula?: string): boolean {
  if (!formula) return false;
  const trimmed = formula.trim();
  if (trimmed === '' || INH_OR_NO_FORMULA_RE.test(trimmed)) return false;
  try {
    const ast = parseFormula(trimmed);
    return ast.kind === 'call' && (ast.name === 'GUARD' || ast.name === 'THEMEGUARD');
  } catch {
    return false;
  }
}

/**
 * Returns `true` if the top-level expression of `formula` is a `SETATREF(...)` call.
 */
export function isSetAtRef(formula?: string): boolean {
  if (!formula) return false;
  const trimmed = formula.trim();
  if (trimmed === '' || INH_OR_NO_FORMULA_RE.test(trimmed)) return false;
  try {
    const ast = parseFormula(trimmed);
    return ast.kind === 'call' && ast.name === 'SETATREF';
  } catch {
    return false;
  }
}

/**
 * Extract the target `CellRefNode` (first argument) from a top-level
 * `SETATREF(target, ...)` formula, or `null` if not a valid `SETATREF` ref.
 */
export function extractSetAtRefTarget(formula: string): CellRefNode | null {
  const trimmed = formula.trim();
  if (trimmed === '' || INH_OR_NO_FORMULA_RE.test(trimmed)) return null;
  try {
    const ast = parseFormula(trimmed);
    if (ast.kind === 'call' && ast.name === 'SETATREF' && ast.args.length >= 1) {
      const first = ast.args[0];
      return first.kind === 'cellRef' ? first : null;
    }
    return null;
  } catch {
    return null;
  }
}

// ---------------------------------------------------------------------------
// Cell Reference Parsing & Canonical Key Normalization
// ---------------------------------------------------------------------------

interface ParsedCellPath {
  /** Base section name when targeting a section/row cell (e.g. "Geometry", "Property", "Connection"). */
  sectionName?: string;
  /** Zero-based section index for multi-instance sections like Geometry:0 / Geometry:1. */
  sectionIndex?: number;
  /** Named row identifier (e.g. "Cost", "Row_1"). */
  rowName?: string;
  /** Numeric row index (e.g. 1, 2). */
  rowIndex?: number;
  /** Target cell name within the sheet, section, or row. */
  cellName: string;
}

const SECTION_ALIAS_MAP: Record<string, string> = {
  PROP: 'Property',
  PROPERTY: 'Property',
  USER: 'User',
  CONTROLS: 'Control',
  CONTROL: 'Control',
  CONNECTIONS: 'Connection',
  CONNECTION: 'Connection',
  SCRATCH: 'Scratch',
  CHAR: 'Character',
  CHARACTER: 'Character',
  PARA: 'Paragraph',
  PARAGRAPH: 'Paragraph',
  TABS: 'Tabs',
  LAYER: 'Layer',
  LAYERS: 'Layer',
  ACTIONS: 'Action',
  ACTION: 'Action',
  HYPERLINK: 'Hyperlink',
  HYPERLINKS: 'Hyperlink',
  FIELD: 'Field',
  FIELDS: 'Field',
  GEOMETRY: 'Geometry',
};

function parseCellPath(cellRef: string): ParsedCellPath {
  const parts = cellRef.split('.');
  if (parts.length === 1) {
    return { cellName: parts[0] };
  }

  const head = parts[0];
  const headUpper = head.toUpperCase();

  // Geometry<N>.<cell><row> (e.g. Geometry1.X2) or Geometry<N>.<singleton> (e.g. Geometry1.NoFill)
  const geomMatch = /^GEOMETRY(\d+)$/i.exec(head);
  if (geomMatch) {
    const sectionIndex = Math.max(0, Number(geomMatch[1]) - 1);
    if (parts.length === 2) {
      const seg = parts[1];
      const rowMatch = /^([A-Za-z]+)(\d+)$/.exec(seg);
      if (rowMatch) {
        return {
          sectionName: 'Geometry',
          sectionIndex,
          rowIndex: Number(rowMatch[2]),
          cellName: rowMatch[1],
        };
      }
      return {
        sectionName: 'Geometry',
        sectionIndex,
        cellName: seg,
      };
    }
    if (parts.length >= 3) {
      const rowSeg = parts[1];
      const rowIdxMatch = /^ROW_(\d+)$/i.exec(rowSeg);
      if (rowIdxMatch) {
        return {
          sectionName: 'Geometry',
          sectionIndex,
          rowIndex: Number(rowIdxMatch[1]),
          cellName: parts[2],
        };
      }
      if (/^\d+$/.test(rowSeg)) {
        return {
          sectionName: 'Geometry',
          sectionIndex,
          rowIndex: Number(rowSeg),
          cellName: parts[2],
        };
      }
      return {
        sectionName: 'Geometry',
        sectionIndex,
        rowName: rowSeg,
        cellName: parts[2],
      };
    }
  }

  const canonicalSection = SECTION_ALIAS_MAP[headUpper];
  if (canonicalSection) {
    // Property / User: Prop.Cost -> Value, Prop.Cost.Label -> Label
    if (canonicalSection === 'Property' || canonicalSection === 'User') {
      if (parts.length === 2) {
        return {
          sectionName: canonicalSection,
          rowName: parts[1],
          cellName: 'Value',
        };
      }
      return {
        sectionName: canonicalSection,
        rowName: parts[1],
        cellName: parts.slice(2).join('.'),
      };
    }

    // Control / Connection / Scratch / Character / Paragraph / etc.
    if (parts.length === 2) {
      const seg = parts[1];
      const rowCellMatch = /^([A-Za-z]+?)(\d+)$/.exec(seg);
      if (rowCellMatch) {
        const colName = rowCellMatch[1];
        const rowIndex = Number(rowCellMatch[2]);
        const result: ParsedCellPath = {
          sectionName: canonicalSection,
          rowIndex,
          cellName: colName,
        };
        if (canonicalSection === 'Control') {
          result.rowName = `Row_${rowIndex}`;
        }
        return result;
      }
      // Visio shorthand: Controls.TextPosition -> Controls.TextPosition.X
      if (canonicalSection === 'Control') {
        return {
          sectionName: canonicalSection,
          rowName: seg,
          cellName: 'X',
        };
      }
      // Visio shorthand: Char.Size / Para.HorzAlign -> Character.0.Size / Paragraph.0.HorzAlign
      if (canonicalSection === 'Character' || canonicalSection === 'Paragraph') {
        return {
          sectionName: canonicalSection,
          rowIndex: 0,
          cellName: seg,
        };
      }
      return {
        sectionName: canonicalSection,
        cellName: seg,
      };
    }

    if (parts.length >= 3) {
      const rowSeg = parts[1];
      const rowIdxMatch = /^ROW_(\d+)$/i.exec(rowSeg);
      const cellName = parts.slice(2).join('.');
      if (rowIdxMatch) {
        return {
          sectionName: canonicalSection,
          rowName: rowSeg,
          rowIndex: Number(rowIdxMatch[1]),
          cellName,
        };
      }
      if (/^\d+$/.test(rowSeg)) {
        return {
          sectionName: canonicalSection,
          rowIndex: Number(rowSeg),
          cellName,
        };
      }
      return {
        sectionName: canonicalSection,
        rowName: rowSeg,
        cellName,
      };
    }
  }

  return { cellName: cellRef };
}

function getSectionKeyForNode(section: VSection): string {
  if (section.name === 'Geometry') {
    return `Geometry:${section.index ?? 0}`;
  }
  if (section.index !== undefined && section.index > 0) {
    return `${section.name}:${section.index}`;
  }
  return section.name;
}

function getRowKeyForNode(section: VSection, row: VRow): string {
  if (section.name === 'Property' || section.name === 'User') {
    if (row.name !== undefined) return row.name;
    if (row.index !== undefined) return String(row.index);
    return 'Row';
  }
  if (section.name === 'Control') {
    if (row.name !== undefined) return row.name;
    if (row.index !== undefined) return `Row_${row.index}`;
    return 'Row';
  }
  if (row.index !== undefined) return String(row.index);
  if (row.name !== undefined) return row.name;
  return 'Row';
}

function formatNormalizedCellPath(path: ParsedCellPath): string {
  if (!path.sectionName) {
    return path.cellName;
  }
  const sectionKey =
    path.sectionName === 'Geometry'
      ? `Geometry:${path.sectionIndex ?? 0}`
      : path.sectionIndex !== undefined && path.sectionIndex > 0
        ? `${path.sectionName}:${path.sectionIndex}`
        : path.sectionName;

  if (path.rowName !== undefined) {
    return `${sectionKey}.${path.rowName}.${path.cellName}`;
  }
  if (path.rowIndex !== undefined) {
    return `${sectionKey}.${path.rowIndex}.${path.cellName}`;
  }
  return `${sectionKey}.${path.cellName}`;
}

function formatSheetPrefix(
  ref: CellRefNode,
  ownerShapeId?: number,
): string {
  const sheetPart = ref.sheet
    ? ref.sheet
    : ownerShapeId !== undefined
      ? `Sheet.${ownerShapeId}`
      : '';

  if (ref.pageName !== undefined) {
    const pagePrefix = `Pages[${ref.pageName}]!`;
    if (!sheetPart || sheetPart.toUpperCase() === 'THEPAGE') {
      return pagePrefix;
    }
    return `${pagePrefix}${sheetPart}!`;
  }

  if (!sheetPart) return '';
  if (sheetPart.toUpperCase() === 'THEPAGE') return 'ThePage!';
  if (sheetPart.toUpperCase() === 'THEDOC') return 'TheDoc!';
  const sheetIdMatch = /^SHEET\.?(\d+)$/i.exec(sheetPart);
  if (sheetIdMatch) {
    return `Sheet.${sheetIdMatch[1]}!`;
  }
  return `${sheetPart}!`;
}

function buildCanonicalKey(
  scopePrefix: string,
  cellName: string,
  section?: VSection,
  row?: VRow,
): string {
  if (!section) {
    return `${scopePrefix}!${cellName}`;
  }
  const secKey = getSectionKeyForNode(section);
  if (!row) {
    return `${scopePrefix}!${secKey}.${cellName}`;
  }
  return `${scopePrefix}!${secKey}.${getRowKeyForNode(section, row)}.${cellName}`;
}

// ---------------------------------------------------------------------------
// Value Formatting & Conversion Helpers
// ---------------------------------------------------------------------------

function formatCachedNumber(value: number): string {
  const normalized = Object.is(value, -0) ? 0 : value;
  if (Number.isInteger(normalized)) {
    return String(normalized);
  }
  return String(Number(normalized.toFixed(10)));
}

function isYCoordinateCell(cellName: string): boolean {
  const upper = cellName.toUpperCase();
  return (
    upper === 'Y' ||
    upper === 'B' ||
    upper === 'D' ||
    upper === 'YDYN' ||
    upper.endsWith('Y')
  );
}

function isStringLikeCell(cell: VCell): boolean {
  if (typeof cell.unit === 'string' && cell.unit.toUpperCase() === 'STR') {
    return true;
  }
  return TEXT_CELL_NAMES.has(cell.name.toUpperCase());
}

function isEvaluableFormula(formula?: string): formula is string {
  if (formula === undefined) return false;
  const trimmed = formula.trim();
  if (trimmed === '') return false;
  if (INH_OR_NO_FORMULA_RE.test(trimmed)) return false;
  return true;
}

function cellToFormulaValue(cell: VCell): FormulaValue {
  if (cell.err && KNOWN_ERROR_CODES.has(cell.err)) {
    return errVal(cell.err as FormulaErrorCode);
  }

  const unitUpper = typeof cell.unit === 'string' ? cell.unit.toUpperCase() : '';
  const valStr = cell.value ?? '';

  if (unitUpper === 'COLOR' || HEX_COLOR_RE.test(valStr.trim())) {
    return strVal(valStr);
  }

  if (unitUpper === 'STR') {
    return strVal(valStr);
  }

  if (unitUpper === 'BOOL') {
    if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
      return boolVal(cell.numericValue !== 0);
    }
    const lower = valStr.trim().toLowerCase();
    return boolVal(lower === '1' || lower === 'true');
  }

  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return numVal(cell.numericValue, cell.unit);
  }

  const trimmed = valStr.trim();
  if (trimmed !== '') {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return numVal(parsed, cell.unit);
    }
    return strVal(valStr);
  }

  return emptyVal();
}

function writeValueToCell(cell: VCell, val: FormulaValue): void {
  switch (val.kind) {
    case 'error':
      cell.err = val.code;
      cell.value = val.code;
      delete cell.numericValue;
      return;
    case 'number': {
      const n = Object.is(val.value, -0) ? 0 : val.value;
      cell.numericValue = n;
      cell.value = formatCachedNumber(n);
      delete cell.err;
      return;
    }
    case 'boolean':
      cell.numericValue = val.value ? 1 : 0;
      cell.value = val.value ? '1' : '0';
      delete cell.err;
      return;
    case 'string':
      cell.value = val.value;
      delete cell.numericValue;
      delete cell.err;
      return;
    case 'point': {
      const coord = isYCoordinateCell(cell.name) ? val.y : val.x;
      const n = Object.is(coord, -0) ? 0 : coord;
      cell.numericValue = n;
      cell.value = formatCachedNumber(n);
      delete cell.err;
      return;
    }
    case 'empty':
      cell.value = '';
      delete cell.numericValue;
      delete cell.err;
      return;
  }
}

// ---------------------------------------------------------------------------
// Sheet / Section / Row Lookup Helpers
// ---------------------------------------------------------------------------

function findSheetSection(sheet: VShapeSheet, path: ParsedCellPath): VSection | undefined {
  if (!path.sectionName) return undefined;
  const targetIndex = path.sectionIndex ?? 0;

  // Exact direct keys first (handle both Visio XML "Actions" and singular "Action")
  const candidateKeys =
    path.sectionName === 'Geometry'
      ? [`Geometry:${targetIndex}`, ...(targetIndex === 0 ? ['Geometry'] : [])]
      : path.sectionName === 'Action' || path.sectionName === 'Actions'
        ? [
            'Actions',
            'Action',
            `Actions:${targetIndex}`,
            `Action:${targetIndex}`,
          ]
        : [
            path.sectionName,
            `${path.sectionName}:${targetIndex}`,
          ];

  for (const key of candidateKeys) {
    if (Object.prototype.hasOwnProperty.call(sheet.sections, key)) {
      return sheet.sections[key];
    }
  }

  // Case-insensitive scan by section.name + index
  const targetUpper = path.sectionName.toUpperCase();
  const isActionSection = targetUpper === 'ACTION' || targetUpper === 'ACTIONS';
  for (const section of Object.values(sheet.sections)) {
    const secUpper = section.name.toUpperCase();
    const nameMatch = isActionSection
      ? secUpper === 'ACTION' || secUpper === 'ACTIONS'
      : secUpper === targetUpper;
    if (nameMatch && (section.index ?? 0) === targetIndex) {
      return section;
    }
  }

  return undefined;
}

function findSectionRow(section: VSection, path: ParsedCellPath): VRow | undefined {
  if (path.rowName !== undefined) {
    const targetName = path.rowName.toLowerCase();
    const byName = section.rows.find(
      (r) => r.name !== undefined && r.name.toLowerCase() === targetName,
    );
    if (byName) return byName;
  }
  if (path.rowIndex !== undefined) {
    const rowIndex = path.rowIndex;
    if (
      (section.name === 'Connection' || section.name === 'Control') &&
      rowIndex >= 1 &&
      section.rows.some((r) => r.index === 0)
    ) {
      const zeroBased = section.rows.find((r) => r.index === rowIndex - 1);
      if (zeroBased) return zeroBased;
      if (rowIndex <= section.rows.length) {
        return section.rows[rowIndex - 1];
      }
    }

    const byIndex = section.rows.find((r) => r.index === rowIndex);
    if (byIndex) return byIndex;

    // Fallback for Control rows named Row_<N> without explicit numeric index
    const rowNameFallback = `row_${rowIndex}`;
    const byRowName = section.rows.find(
      (r) => r.name !== undefined && r.name.toLowerCase() === rowNameFallback,
    );
    if (byRowName) return byRowName;

    // Fallback for 1-based positional lookup on indexed sections
    if (rowIndex >= 1 && rowIndex <= section.rows.length) {
      return section.rows[rowIndex - 1];
    }
  }
  return undefined;
}

function findCellCaseInsensitive(
  cells: Record<string, VCell>,
  cellName: string,
): { key: string; cell: VCell } | undefined {
  if (Object.prototype.hasOwnProperty.call(cells, cellName)) {
    return { key: cellName, cell: cells[cellName] };
  }
  const targetUpper = cellName.toUpperCase();
  for (const [k, cell] of Object.entries(cells)) {
    if (k.toUpperCase() === targetUpper) {
      return { key: k, cell };
    }
  }
  return undefined;
}

function findPageByName(doc: VDocument, pageName: string): VPage | undefined {
  const target = pageName.toLowerCase();
  return doc.pages.find(
    (p) => p.name.toLowerCase() === target || p.nameU.toLowerCase() === target,
  );
}

function parseSheetId(sheetName: string): number | null {
  const match = /^SHEET\.?(\d+)$/i.exec(sheetName.trim());
  return match ? Number(match[1]) : null;
}

// ---------------------------------------------------------------------------
// Internal Evaluation Context
// ---------------------------------------------------------------------------

interface DagNode {
  key: string;
  cell: VCell;
  formula: string;
  ast: AstNode | null;
  syntaxError: boolean;
  isHexLiteral: boolean;
  isInheritedInh?: boolean;
  ownerPage: VPage;
  ownerShape?: VShape;
  scopeKey: string;
  deps: string[];
}

interface PageEvalEnv {
  doc: VDocument;
  page: VPage;
  shapesById: Map<number, VShape>;
  parentChainById: Map<number, VShape[]>;
  masterSiblingsByScope: Map<string, Map<number, VShape>>;
  masterScopeKeyByShapeId: Map<number, string>;
  nodes: Map<string, DagNode>;
  nodesUpper: Map<string, DagNode>;
  evaluatedValues: Map<string, FormulaValue>;
}

function indexShapesRecursive(
  doc: VDocument,
  shapes: readonly VShape[],
  ancestors: readonly VShape[],
  shapesById: Map<number, VShape>,
  parentChainById: Map<number, VShape[]>,
  masterSiblingsByScope: Map<string, Map<number, VShape>>,
  masterScopeKeyByShapeId: Map<number, string>,
): void {
  for (const shape of shapes) {
    shapesById.set(shape.id, shape);
    parentChainById.set(shape.id, [...ancestors]);

    if (shape.masterId !== undefined) {
      let containerId = shape.id;
      let foundMasterAncestor = false;
      for (const anc of ancestors) {
        if (anc.masterId === shape.masterId) {
          containerId = anc.id;
          foundMasterAncestor = true;
          break;
        }
      }
      if (!foundMasterAncestor && ancestors.length > 0) {
        const parent = ancestors[ancestors.length - 1];
        if (parent.masterId === undefined) {
          containerId = parent.id;
        }
      }
      const scopeKey = `${containerId}:${shape.masterId}`;
      masterScopeKeyByShapeId.set(shape.id, scopeKey);
      const effectiveMasterShapeId =
        shape.masterShapeId !== undefined
          ? shape.masterShapeId
          : doc.masters[shape.masterId]?.shapes[0]?.id;
      if (effectiveMasterShapeId !== undefined) {
        let map = masterSiblingsByScope.get(scopeKey);
        if (!map) {
          map = new Map();
          masterSiblingsByScope.set(scopeKey, map);
        }
        map.set(effectiveMasterShapeId, shape);
      }
    }

    if (shape.shapes.length > 0) {
      indexShapesRecursive(
        doc,
        shape.shapes,
        [...ancestors, shape],
        shapesById,
        parentChainById,
        masterSiblingsByScope,
        masterScopeKeyByShapeId,
      );
    }
  }
}

function resolveTargetOwner(
  env: PageEvalEnv,
  ref: CellRefNode,
  currentShape?: VShape,
):
  | { kind: 'doc'; sheet: VShapeSheet; scopePrefix: string }
  | { kind: 'page'; page: VPage; sheet: VShapeSheet; scopePrefix: string }
  | { kind: 'shape'; page: VPage; shape: VShape; scopePrefix: string }
  | null {
  // Explicit Pages[...]!... reference
  if (ref.pageName !== undefined) {
    const targetPage = findPageByName(env.doc, ref.pageName);
    if (!targetPage) return null;
    const isCurrentPage = targetPage === env.page;
    const sheetName = ref.sheet ?? 'ThePage';

    if (sheetName.toUpperCase() === 'THEPAGE') {
      return {
        kind: 'page',
        page: targetPage,
        sheet: targetPage.sheet,
        scopePrefix: isCurrentPage ? 'ThePage' : `Pages[${targetPage.name}]`,
      };
    }

    const shapeId = parseSheetId(sheetName);
    if (shapeId !== null) {
      const chain = findShapeChain(targetPage.shapes, shapeId);
      if (!chain) return null;
      const targetShape = chain[chain.length - 1];
      return {
        kind: 'shape',
        page: targetPage,
        shape: targetShape,
        scopePrefix: isCurrentPage
          ? `Sheet.${targetShape.id}`
          : `Pages[${targetPage.name}]!Sheet.${targetShape.id}`,
      };
    }
    return null;
  }

  // Explicit sheet qualifier (Sheet.5, ThePage, TheDoc, Parent)
  if (ref.sheet !== undefined) {
    const upper = ref.sheet.toUpperCase();
    if (upper === 'THEDOC') {
      return {
        kind: 'doc',
        sheet: env.doc.documentSheet,
        scopePrefix: 'TheDoc',
      };
    }
    if (upper === 'THEPAGE') {
      return {
        kind: 'page',
        page: env.page,
        sheet: env.page.sheet,
        scopePrefix: 'ThePage',
      };
    }
    if (upper === 'PARENT' && currentShape) {
      const parents = env.parentChainById.get(currentShape.id);
      if (parents && parents.length > 0) {
        const parent = parents[parents.length - 1];
        return {
          kind: 'shape',
          page: env.page,
          shape: parent,
          scopePrefix: `Sheet.${parent.id}`,
        };
      }
      return {
        kind: 'page',
        page: env.page,
        sheet: env.page.sheet,
        scopePrefix: 'ThePage',
      };
    }

    const shapeId = parseSheetId(ref.sheet);
    if (shapeId !== null) {
      const shape = env.shapesById.get(shapeId);
      if (shape) {
        return {
          kind: 'shape',
          page: env.page,
          shape,
          scopePrefix: `Sheet.${shape.id}`,
        };
      }
      // Fallback: resolve Master-sibling reference `Sheet.<masterShapeId>!` within enclosing Master instance
      if (currentShape && currentShape.masterId !== undefined) {
        const scopeKey = env.masterScopeKeyByShapeId.get(currentShape.id);
        const sibling = scopeKey ? env.masterSiblingsByScope.get(scopeKey)?.get(shapeId) : undefined;
        if (sibling) {
          return {
            kind: 'shape',
            page: env.page,
            shape: sibling,
            scopePrefix: `Sheet.${sibling.id}`,
          };
        }
      }
      return null;
    }
    return null;
  }

  // Unqualified local reference
  if (currentShape) {
    return {
      kind: 'shape',
      page: env.page,
      shape: currentShape,
      scopePrefix: `Sheet.${currentShape.id}`,
    };
  }

  return {
    kind: 'page',
    page: env.page,
    sheet: env.page.sheet,
    scopePrefix: 'ThePage',
  };
}

function lookupRefKeyAndCell(
  env: PageEvalEnv,
  ref: CellRefNode,
  currentShape?: VShape,
): { key: string; cell: VCell; ownerShape?: VShape } | null {
  const owner = resolveTargetOwner(env, ref, currentShape);
  if (!owner) return null;

  const path = parseCellPath(ref.cell);
  const sheet = owner.kind === 'shape' ? owner.shape.sheet : owner.sheet;

  if (!path.sectionName) {
    const found = findCellCaseInsensitive(sheet.cells, path.cellName);
    if (found) {
      const key = buildCanonicalKey(owner.scopePrefix, found.key);
      return owner.kind === 'shape'
        ? { key, cell: found.cell, ownerShape: owner.shape }
        : { key, cell: found.cell };
    }

    // Fallback to inheritance cascade for missing local cell
    if (owner.kind === 'shape') {
      const resolved = resolveShapeCell(env.doc, owner.shape, path.cellName);
      if (resolved) {
        return {
          key: buildCanonicalKey(owner.scopePrefix, resolved.cell.name),
          cell: resolved.cell,
          ownerShape: owner.shape,
        };
      }
    } else if (owner.kind === 'page') {
      const resolved = resolvePageCell(owner.page, path.cellName);
      if (resolved) {
        return {
          key: buildCanonicalKey(owner.scopePrefix, resolved.cell.name),
          cell: resolved.cell,
        };
      }
    } else {
      const resolved = resolveDocumentCell(env.doc, path.cellName);
      if (resolved) {
        return {
          key: buildCanonicalKey(owner.scopePrefix, resolved.cell.name),
          cell: resolved.cell,
        };
      }
    }
    return null;
  }

  // Section / row cell lookup
  const section = findSheetSection(sheet, path);
  let matchedLocalRow: VRow | undefined;
  if (section) {
    if (path.rowName === undefined && path.rowIndex === undefined) {
      const found = findCellCaseInsensitive(section.cells, path.cellName);
      if (found) {
        const key = buildCanonicalKey(owner.scopePrefix, found.key, section);
        return owner.kind === 'shape'
          ? { key, cell: found.cell, ownerShape: owner.shape }
          : { key, cell: found.cell };
      }
    } else {
      const row = findSectionRow(section, path);
      if (row && row.del !== true) {
        matchedLocalRow = row;
        const found = findCellCaseInsensitive(row.cells, path.cellName);
        if (found) {
          const key = buildCanonicalKey(owner.scopePrefix, found.key, section, row);
          return owner.kind === 'shape'
            ? { key, cell: found.cell, ownerShape: owner.shape }
            : { key, cell: found.cell };
        }
      }
    }
  }

  // Fallback to inheritance cascade for shape section/row cells
  if (owner.kind === 'shape') {
    const sectionKey =
      path.sectionName === 'Geometry'
        ? `Geometry:${path.sectionIndex ?? 0}`
        : path.sectionName;
    let rowSelector: RowSelector =
      path.rowName !== undefined ? path.rowName : path.rowIndex;

    if (matchedLocalRow) {
      rowSelector =
        path.rowName !== undefined && matchedLocalRow.name !== undefined
          ? matchedLocalRow.name
          : (matchedLocalRow.index ?? matchedLocalRow.name ?? rowSelector);
    } else if (
      (path.sectionName === 'Connection' || path.sectionName === 'Control') &&
      path.rowIndex !== undefined
    ) {
      const masterShape = findMasterShape(env.doc, owner.shape);
      const masterSec = masterShape ? findSheetSection(masterShape.sheet, path) : undefined;
      const masterRow = masterSec ? findSectionRow(masterSec, path) : undefined;
      if (masterRow) {
        rowSelector =
          path.rowName !== undefined && masterRow.name !== undefined
            ? masterRow.name
            : (masterRow.index ?? rowSelector);
      }
    }

    let resolved = resolveShapeCell(
      env.doc,
      owner.shape,
      path.cellName,
      sectionKey,
      rowSelector,
    );
    if (!resolved && (sectionKey === 'Action' || sectionKey === 'Actions')) {
      const altKey = sectionKey === 'Action' ? 'Actions' : 'Action';
      resolved = resolveShapeCell(
        env.doc,
        owner.shape,
        path.cellName,
        altKey,
        rowSelector,
      );
    }
    if (resolved) {
      const canonical = `${owner.scopePrefix}!${formatNormalizedCellPath(path)}`;
      return { key: canonical, cell: resolved.cell, ownerShape: owner.shape };
    }
  }

  return null;
}

function collectTransformDependencies(
  env: PageEvalEnv,
  ast: AstNode,
  currentShape: VShape | undefined,
  deps: Set<string>,
): void {
  const addShapeTransformDeps = (shape: VShape): void => {
    const chain = findShapeChain(env.page.shapes, shape.id);
    if (!chain) return;
    for (const s of chain) {
      for (const cellName of TRANSFORM_CELL_NAMES) {
        const key = `Sheet.${s.id}!${cellName}`;
        if (env.nodes.has(key)) {
          deps.add(key);
        }
      }
    }
  };

  const visit = (node: AstNode): void => {
    switch (node.kind) {
      case 'call': {
        if (node.name === 'PAR' || node.name === 'LOCTOPAR' || node.name === 'PARTOLOC') {
          if (node.args.length >= 1) {
            const refs = extractCellRefs(node.args[0]);
            for (const ref of refs) {
              const owner = resolveTargetOwner(env, ref, currentShape);
              if (owner && owner.kind === 'shape' && owner.page === env.page) {
                addShapeTransformDeps(owner.shape);
              }
            }
          }
          if (currentShape) {
            const parents = env.parentChainById.get(currentShape.id);
            if (parents) {
              for (const p of parents) {
                addShapeTransformDeps(p);
              }
            }
          }
        }
        for (const arg of node.args) {
          visit(arg);
        }
        return;
      }
      case 'unary':
        visit(node.operand);
        return;
      case 'binary':
        visit(node.left);
        visit(node.right);
        return;
      case 'number':
      case 'string':
      case 'boolean':
      case 'empty':
      case 'cellRef':
        return;
    }
  };

  visit(ast);
}

function computePageEvalInfo(doc: VDocument, page: VPage): PageEvalInfo {
  const foregroundPages = doc.pages.filter((p) => !p.isBackground);
  if (!page.isBackground && foregroundPages.length > 0) {
    const idx = foregroundPages.indexOf(page);
    return {
      pageNumber: idx >= 0 ? idx + 1 : 1,
      pageCount: foregroundPages.length,
      pageName: page.name,
    };
  }
  const idx = doc.pages.indexOf(page);
  return {
    pageNumber: idx >= 0 ? idx + 1 : 1,
    pageCount: doc.pages.length || 1,
    pageName: page.name,
  };
}

function getShapePlainText(doc: VDocument, shape: VShape): string {
  if (shape.text && shape.text.length > 0) {
    return shape.text.map((r) => r.text).join('');
  }
  const masterShape = findMasterShape(doc, shape);
  if (masterShape?.text && masterShape.text.length > 0) {
    return masterShape.text.map((r) => r.text).join('');
  }
  return '';
}

function hasValidCachedValue(cell: VCell): boolean {
  if (cell.err && KNOWN_ERROR_CODES.has(cell.err)) {
    return false;
  }
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return true;
  }
  const trimmed = (cell.value ?? '').trim();
  if (trimmed === '' || KNOWN_ERROR_CODES.has(trimmed)) {
    return false;
  }
  return true;
}

const ACTION_STUB_FUNCTIONS = new Set<string>([
  'SETF',
  'OPENTEXTWIN',
  '_XFTRIGGER',
  'DOCMD',
  'DOOLEVERB',
  'CALLTHIS',
  'RUNADDON',
  'RUNADDONWARGS',
  'RUNMACRO',
  'QUEUEMARKEREVENT',
  'GOTOPAGE',
  'HYPERLINK',
  'OPENFILE',
  'PLAYSOUND',
  '_WALKGLUE',
]);

function transformPointBetweenSpaces(
  env: PageEvalEnv,
  x: number,
  y: number,
  srcSheet: string,
  dstSheet: string,
  mode: 'loctopar' | 'partoloc',
  currentShape?: VShape,
): { x: number; y: number } | undefined {
  const resolveChainByName = (name: string): VShape[] | null => {
    const trimmed = name.trim();
    if (!trimmed) return null;
    const upper = trimmed.toUpperCase();
    if (upper === 'THEPAGE' || upper === 'THEDOC') return [];
    const id = parseSheetId(trimmed);
    if (id !== null) {
      return findShapeChain(env.page.shapes, id);
    }
    return null;
  };

  if (mode === 'loctopar') {
    const srcChain = srcSheet
      ? resolveChainByName(srcSheet)
      : currentShape
        ? findShapeChain(env.page.shapes, currentShape.id)
        : [];
    if (!srcChain) return undefined;

    const pagePt = srcChain.length > 0 ? shapeLocalToPage({ x, y }, srcChain, env.doc) : { x, y };

    const dstChain = dstSheet
      ? resolveChainByName(dstSheet)
      : currentShape
        ? env.parentChainById.get(currentShape.id) ?? []
        : [];
    if (!dstChain) return undefined;

    if (dstChain.length === 0) return pagePt;
    return pageToShapeLocal(pagePt, dstChain, env.doc) ?? undefined;
  }

  // mode === 'partoloc'
  const srcChain = srcSheet
    ? resolveChainByName(srcSheet)
    : currentShape
      ? env.parentChainById.get(currentShape.id) ?? []
      : [];
  if (!srcChain) return undefined;

  const pagePt = srcChain.length > 0 ? shapeLocalToPage({ x, y }, srcChain, env.doc) : { x, y };

  const dstChain = dstSheet
    ? resolveChainByName(dstSheet)
    : currentShape
      ? findShapeChain(env.page.shapes, currentShape.id)
      : [];
  if (!dstChain) return undefined;

  if (dstChain.length === 0) return pagePt;
  return pageToShapeLocal(pagePt, dstChain, env.doc) ?? undefined;
}

function buildFunctionContext(
  env: PageEvalEnv,
  currentShape?: VShape,
  currentCell?: VCell,
): FunctionEvalContext {
  return {
    transformPoint: (x, y, srcSheet, dstSheet, mode) =>
      transformPointBetweenSpaces(env, x, y, srcSheet, dstSheet, mode, currentShape),
    getDocMeta: () => env.doc.metadata,
    getPageInfo: () => computePageEvalInfo(env.doc, env.page),
    getShapeText: () => (currentShape ? getShapePlainText(env.doc, currentShape) : ''),
    getMasterName: () =>
      currentShape && currentShape.masterId !== undefined
        ? (env.doc.masters[currentShape.masterId]?.name ?? '')
        : '',
    getCurrentCellCachedValue: () =>
      currentCell && hasValidCachedValue(currentCell) ? cellToFormulaValue(currentCell) : undefined,
    getCurrentCellName: () => currentCell?.name,
  };
}

function evaluateParCall(
  env: PageEvalEnv,
  call: CallNode,
  currentShape: VShape | undefined,
  evalNode: (n: AstNode) => FormulaValue,
): FormulaValue {
  if (call.args.length < 1) return errVal('#VALUE!');
  const argAst = call.args[0];
  const rawVal = evalNode(argAst);
  if (rawVal.kind === 'error') return rawVal;
  if (rawVal.kind !== 'point') return errVal('#VALUE!');

  // Determine source coordinate space from cell references inside PAR(PNT(...))
  const refs = extractCellRefs(argAst);
  if (refs.length === 0) {
    return rawVal;
  }

  let srcShape: VShape | undefined;
  let allParentSpace = true;
  let hasShapeRef = false;

  for (const ref of refs) {
    const owner = resolveTargetOwner(env, ref, currentShape);
    if (owner && owner.kind === 'shape') {
      hasShapeRef = true;
      srcShape = owner.shape;
      const path = parseCellPath(ref.cell);
      const isParentCell = !path.sectionName && PARENT_SPACE_CELLS.has(path.cellName.toUpperCase());
      if (!isParentCell) {
        allParentSpace = false;
      }
    }
  }

  if (!hasShapeRef || !srcShape) {
    return rawVal;
  }

  // Destination space is the current shape's parent (page if top-level)
  const dstChain = currentShape ? env.parentChainById.get(currentShape.id) ?? [] : [];

  let pagePt: { x: number; y: number };
  if (allParentSpace) {
    // Source coordinates are already in srcShape's parent space (e.g. PinX / PinY)
    const srcParentChain = env.parentChainById.get(srcShape.id) ?? [];
    pagePt =
      srcParentChain.length > 0
        ? shapeLocalToPage({ x: rawVal.x, y: rawVal.y }, srcParentChain, env.doc)
        : { x: rawVal.x, y: rawVal.y };
  } else {
    // Source coordinates are in srcShape's local space (e.g. Connections.X1, Connections.Y1)
    const srcChain = findShapeChain(env.page.shapes, srcShape.id);
    if (!srcChain) return rawVal;
    pagePt = shapeLocalToPage({ x: rawVal.x, y: rawVal.y }, srcChain, env.doc);
  }

  if (dstChain.length === 0) {
    return pntVal(pagePt.x, pagePt.y, rawVal.unit);
  }

  const localInDst = pageToShapeLocal(pagePt, dstChain, env.doc);
  if (!localInDst) return errVal('#VALUE!');
  return pntVal(localInDst.x, localInDst.y, rawVal.unit);
}

function compareValues(left: FormulaValue, right: FormulaValue): number | null {
  const lEmpty = left.kind === 'empty';
  const rEmpty = right.kind === 'empty';
  if (lEmpty && rEmpty) return 0;

  if (
    (left.kind === 'number' || left.kind === 'boolean' || lEmpty) &&
    (right.kind === 'number' || right.kind === 'boolean' || rEmpty)
  ) {
    const ln = asNumber(left);
    const rn = asNumber(right);
    if (ln !== null && rn !== null) {
      if (Math.abs(ln - rn) < FLOAT_EPSILON) return 0;
      return ln < rn ? -1 : 1;
    }
  }

  if (left.kind === 'point' || right.kind === 'point') {
    return null;
  }

  const ls = asString(left).toLowerCase();
  const rs = asString(right).toLowerCase();
  if (ls === rs) return 0;
  return ls < rs ? -1 : 1;
}

interface EvalHooks {
  setAtRefExprValue?: FormulaValue;
}

function evaluateAst(
  env: PageEvalEnv,
  ast: AstNode,
  currentShape: VShape | undefined,
  fnCtx: FunctionEvalContext,
  hooks?: EvalHooks,
): FormulaValue {
  const evalNode = (node: AstNode): FormulaValue => {
    switch (node.kind) {
      case 'number':
        return numVal(node.value, node.unit);
      case 'string':
        return strVal(node.value);
      case 'boolean':
        return boolVal(node.value);
      case 'empty':
        return emptyVal();
      case 'cellRef': {
        if (
          node.sheet === undefined &&
          node.pageName === undefined &&
          node.cell.toUpperCase() === 'THETEXT'
        ) {
          return strVal(fnCtx.getShapeText?.() ?? '');
        }
        const resolved = lookupRefKeyAndCell(env, node, currentShape);
        if (!resolved) {
          return errVal('#REF!');
        }
        const cached = env.evaluatedValues.get(resolved.key);
        if (cached !== undefined) {
          return cached;
        }
        const upperCached = env.nodesUpper.get(resolved.key.toUpperCase());
        if (upperCached) {
          const val = env.evaluatedValues.get(upperCached.key);
          if (val !== undefined) return val;
        }
        return cellToFormulaValue(resolved.cell);
      }
      case 'unary': {
        const operand = evalNode(node.operand);
        if (operand.kind === 'error') return operand;
        if (node.op === 'NOT') {
          return boolVal(!asBoolean(operand));
        }
        const n = asNumber(operand);
        if (n === null) return errVal('#VALUE!');
        const unit = operand.kind === 'number' ? operand.unit : undefined;
        return numVal(node.op === '-' ? -n : n, unit);
      }
      case 'binary': {
        const left = evalNode(node.left);
        if (left.kind === 'error') return left;
        const right = evalNode(node.right);
        if (right.kind === 'error') return right;

        switch (node.op) {
          case '&':
            return strVal(`${asString(left)}${asString(right)}`);
          case '+':
          case '-':
          case '*':
          case '/':
          case '^': {
            const ln = asNumber(left);
            const rn = asNumber(right);
            if (ln === null || rn === null) return errVal('#VALUE!');
            const unit =
              left.kind === 'number' && left.unit !== undefined
                ? left.unit
                : right.kind === 'number'
                  ? right.unit
                  : undefined;
            if (node.op === '+') return numVal(ln + rn, unit);
            if (node.op === '-') return numVal(ln - rn, unit);
            if (node.op === '*') return numVal(ln * rn, unit);
            if (node.op === '/') {
              if (rn === 0) return errVal('#DIV/0!');
              return numVal(ln / rn, unit);
            }
            if (ln === 0 && rn < 0) return errVal('#DIV/0!');
            const powRes = Math.pow(ln, rn);
            return Number.isFinite(powRes) ? numVal(powRes, unit) : errVal('#NUM!');
          }
          case '=':
          case '<>':
          case '<':
          case '<=':
          case '>':
          case '>=': {
            const cmp = compareValues(left, right);
            if (cmp === null) return errVal('#VALUE!');
            switch (node.op) {
              case '=':
                return boolVal(cmp === 0);
              case '<>':
                return boolVal(cmp !== 0);
              case '<':
                return boolVal(cmp < 0);
              case '<=':
                return boolVal(cmp <= 0);
              case '>':
                return boolVal(cmp > 0);
              case '>=':
                return boolVal(cmp >= 0);
            }
          }
        }
      }
      case 'call': {
        // Short-circuit IF so untaken branch does not raise division-by-zero / #REF!
        if (node.name === 'IF') {
          if (node.args.length < 2) return errVal('#VALUE!');
          const cond = evalNode(node.args[0]);
          if (cond.kind === 'error') return cond;
          if (asBoolean(cond)) {
            return evalNode(node.args[1]);
          }
          return node.args.length >= 3 ? evalNode(node.args[2]) : boolVal(false);
        }

        // Handle PAR(...) with source-shape -> owner-parent coordinate transformation
        if (node.name === 'PAR') {
          return evaluateParCall(env, node, currentShape, evalNode);
        }

        // SETATREFEXPR returns override value during write-back, else evaluates its argument
        if (node.name === 'SETATREFEXPR') {
          if (hooks?.setAtRefExprValue !== undefined) {
            return hooks.setAtRefExprValue;
          }
          return node.args.length >= 1 ? evalNode(node.args[0]) : numVal(0);
        }

        if (node.name === 'SETATREFEVAL') {
          return node.args.length >= 1 ? evalNode(node.args[0]) : numVal(0);
        }

        // SETATREF(target, expr, ignoreEval): return 0 when ignoreEval is truthy
        if (node.name === 'SETATREF') {
          if (node.args.length >= 3) {
            const ignoreEval = evalNode(node.args[2]);
            if (ignoreEval.kind !== 'error' && asBoolean(ignoreEval)) {
              return numVal(0);
            }
          }
          return node.args.length >= 1 ? evalNode(node.args[0]) : emptyVal();
        }

        // Action/UI trigger stubs: avoid spurious errors from unresolved action targets
        if (ACTION_STUB_FUNCTIONS.has(node.name)) {
          return numVal(0);
        }

        const evalArgs = node.args.map(evalNode);
        return evaluateBuiltinFunction(node.name, evalArgs, fnCtx);
      }
    }
  };

  return evalNode(ast);
}

// ---------------------------------------------------------------------------
// ShapeSheetEvaluator
// ---------------------------------------------------------------------------

/**
 * Dependency-graph evaluator for Visio ShapeSheets.
 * Evaluates singleton cells, tabular section/row cells, cross-sheet references,
 * `PAR(PNT(...))` glue formulas, and detects dependency cycles.
 */
export class ShapeSheetEvaluator {
  /**
   * Extract normalized dependency cell keys referenced by `formula`.
   * Pass `shapeId` to qualify local cell references (e.g. `Width` -> `Sheet.1!Width`).
   */
  public getDependencies(formula: string, shapeId?: number): string[] {
    if (!isEvaluableFormula(formula)) return [];
    const trimmed = formula.trim();
    if (HEX_COLOR_RE.test(trimmed)) return [];

    let ast: AstNode;
    try {
      ast = parseFormula(trimmed);
    } catch {
      return [];
    }

    const refs = extractCellRefs(ast);
    const deps: string[] = [];
    const seen = new Set<string>();

    for (const ref of refs) {
      const prefix = formatSheetPrefix(ref, shapeId);
      const path = parseCellPath(ref.cell);
      const normalizedPath = formatNormalizedCellPath(path);
      const key = `${prefix}${normalizedPath}`;
      const upperKey = key.toUpperCase();
      if (!seen.has(upperKey)) {
        seen.add(upperKey);
        deps.push(key);
      }
    }

    return deps;
  }

  /**
   * Evaluate a single ShapeSheet formula string against `doc`, `page`, and optional `shape`
   * without mutating any cells (useful for Formula Bar live preview).
   */
  public evaluateSingleFormula(
    formula: string,
    doc: VDocument,
    page: VPage,
    shape?: VShape,
  ): FormulaValue {
    const trimmed = formula.trim();
    if (trimmed === '' || /^no\s+formula$/i.test(trimmed)) {
      return emptyVal();
    }
    if (HEX_COLOR_RE.test(trimmed)) {
      return strVal(trimmed);
    }

    let ast: AstNode;
    try {
      ast = parseFormula(trimmed);
    } catch (err) {
      if (err instanceof FormulaSyntaxError) {
        return errVal('#VALUE!');
      }
      return errVal('#VALUE!');
    }

    const env = this.createPageEnv(doc, page, false);
    const fnCtx = buildFunctionContext(env, shape);
    return evaluateAst(env, ast, shape, fnCtx);
  }

  /**
   * Build the full DAG for `doc.documentSheet`, `page.sheet`, and all shapes
   * on `page` (recursively including nested Group sub-shapes), detect cycles,
   * and evaluate every evaluable cell in topological order.
   */
  public evaluatePage(doc: VDocument, page: VPage): EvaluationResult {
    const env = this.createPageEnv(doc, page, true);
    const errors: Array<{ cellKey: string; error: string }> = [];
    const cycles: string[][] = [];
    const cycleSet = new Set<string>();
    const seenCycleSignatures = new Set<string>();

    // Populate DAG dependency edges for each evaluable node
    for (const node of env.nodes.values()) {
      if (!node.ast) continue;
      const depSet = new Set<string>();
      const refs = extractCellRefs(node.ast);

      for (const ref of refs) {
        const resolved = lookupRefKeyAndCell(env, ref, node.ownerShape);
        if (resolved) {
          const targetNode =
            env.nodes.get(resolved.key) ?? env.nodesUpper.get(resolved.key.toUpperCase());
          if (targetNode) {
            depSet.add(targetNode.key);
          }
        }
      }

      collectTransformDependencies(env, node.ast, node.ownerShape, depSet);
      node.deps = Array.from(depSet);
    }

    // 3-color DFS topological sort with cycle detection
    // 0 = unvisited, 1 = visiting, 2 = visited
    const color = new Map<string, 0 | 1 | 2>();
    const stack: string[] = [];
    const stackIndex = new Map<string, number>();
    const evalOrder: string[] = [];

    const visit = (key: string): void => {
      color.set(key, 1);
      stackIndex.set(key, stack.length);
      stack.push(key);

      const node = env.nodes.get(key);
      if (node) {
        for (const depKey of node.deps) {
          const depColor = color.get(depKey) ?? 0;
          if (depColor === 1) {
            const startIdx = stackIndex.get(depKey);
            if (startIdx !== undefined) {
              const rawCycle = stack.slice(startIdx);
              for (const member of rawCycle) {
                cycleSet.add(member);
              }
              const sig = this.canonicalizeCycleSignature(rawCycle);
              if (!seenCycleSignatures.has(sig)) {
                seenCycleSignatures.add(sig);
                cycles.push(rawCycle);
              }
            }
          } else if (depColor === 0 && env.nodes.has(depKey)) {
            visit(depKey);
          }
        }
      }

      stack.pop();
      stackIndex.delete(key);
      color.set(key, 2);
      evalOrder.push(key);
    };

    for (const key of env.nodes.keys()) {
      if ((color.get(key) ?? 0) === 0) {
        visit(key);
      }
    }

    // Evaluate cells in topological order
    let updatedCells = 0;

    for (const key of evalOrder) {
      const node = env.nodes.get(key);
      if (!node) continue;

      if (cycleSet.has(key)) {
        if (node.isInheritedInh && hasValidCachedValue(node.cell)) {
          env.evaluatedValues.set(key, cellToFormulaValue(node.cell));
          continue;
        }
        const refErr = errVal('#REF!');
        writeValueToCell(node.cell, refErr);
        env.evaluatedValues.set(key, refErr);
        errors.push({ cellKey: key, error: '#REF!' });
        updatedCells += 1;
        continue;
      }

      if (node.isHexLiteral) {
        const colorVal = strVal(node.formula.trim());
        writeValueToCell(node.cell, colorVal);
        env.evaluatedValues.set(key, colorVal);
        updatedCells += 1;
        continue;
      }

      if (node.syntaxError || !node.ast) {
        if (isStringLikeCell(node.cell)) {
          const rawStr = strVal(node.formula);
          writeValueToCell(node.cell, rawStr);
          env.evaluatedValues.set(key, rawStr);
          updatedCells += 1;
        } else {
          const syntaxErr = errVal('#VALUE!');
          writeValueToCell(node.cell, syntaxErr);
          env.evaluatedValues.set(key, syntaxErr);
          errors.push({ cellKey: key, error: '#VALUE!' });
          updatedCells += 1;
        }
        continue;
      }

      const fnCtx = buildFunctionContext(env, node.ownerShape, node.cell);
      let val = evaluateAst(env, node.ast, node.ownerShape, fnCtx);

      // Preserve bare non-formula identifiers in STR cells (e.g. Label = "Cost" stored unquoted)
      if (
        val.kind === 'error' &&
        val.code === '#REF!' &&
        isStringLikeCell(node.cell) &&
        node.ast.kind === 'cellRef' &&
        node.ast.sheet === undefined &&
        node.ast.pageName === undefined &&
        !node.ast.cell.includes('.')
      ) {
        val = strVal(node.formula);
      }

      // Do not clobber valid cached V values from loaded files or master instances when evaluation errors
      if (
        val.kind === 'error' &&
        (env.doc.metadata.sourceFormat !== 'new' || node.ownerShape?.masterId !== undefined) &&
        hasValidCachedValue(node.cell)
      ) {
        env.evaluatedValues.set(key, cellToFormulaValue(node.cell));
        continue;
      }

      writeValueToCell(node.cell, val);
      env.evaluatedValues.set(
        key,
        val.kind === 'point'
          ? numVal(isYCoordinateCell(node.cell.name) ? val.y : val.x, val.unit)
          : val,
      );
      if (val.kind === 'error') {
        errors.push({ cellKey: key, error: val.code });
      }
      updatedCells += 1;
    }

    // Re-evaluate Master-inherited cells affected by local overrides on sparse instances
    updatedCells += this.evaluateSparseMasterOverrides(env);

    // Evaluate inherited Field sections from master shapes on this page
    updatedCells += this.evaluateInheritedFields(env);

    return { updatedCells, errors, cycles };
  }

  private evaluateSparseMasterOverrides(env: PageEvalEnv): number {
    const dirtyKeysUpper = new Set<string>();
    const dirtyScopes = new Set<string>();

    const allShapes: VShape[] = [];
    const collectShapes = (shapes: readonly VShape[]): void => {
      for (const s of shapes) {
        allShapes.push(s);
        if (s.shapes.length > 0) collectShapes(s.shapes);
      }
    };
    collectShapes(env.page.shapes);

    const markDirty = (shape: VShape, canonicalKey: string, cell: VCell): void => {
      dirtyKeysUpper.add(canonicalKey.toUpperCase());
      const scopeKey = env.masterScopeKeyByShapeId.get(shape.id);
      if (scopeKey) dirtyScopes.add(scopeKey);
      dirtyScopes.add(`shape:${shape.id}`);
      if (!env.evaluatedValues.has(canonicalKey)) {
        env.evaluatedValues.set(canonicalKey, cellToFormulaValue(cell));
      }
    };

    const findMatchingMasterRow = (masterSec: VSection, localRow: VRow): VRow | undefined => {
      if (localRow.name !== undefined) {
        const byName = masterSec.rows.find((mr) => mr.name === localRow.name);
        if (byName) return byName;
      }
      if (localRow.index !== undefined) {
        return masterSec.rows.find((mr) => mr.index === localRow.index);
      }
      return undefined;
    };

    const findMatchingLocalRow = (localSec: VSection | undefined, masterRow: VRow): VRow | undefined => {
      if (!localSec) return undefined;
      if (masterRow.name !== undefined) {
        const byName = localSec.rows.find((lr) => lr.name === masterRow.name);
        if (byName) return byName;
      }
      if (masterRow.index !== undefined) {
        return localSec.rows.find((lr) => lr.index === masterRow.index);
      }
      return undefined;
    };

    // 1. Seed dirtyKeys from local overrides that differ from the Master baseline
    for (const shape of allShapes) {
      if (shape.masterId === undefined) continue;
      const masterShape = findMasterShape(env.doc, shape);
      if (!masterShape) continue;
      const scopePrefix = `Sheet.${shape.id}`;

      for (const [cellName, localCell] of Object.entries(shape.sheet.cells)) {
        if (localCell.formula && /^inh$/i.test(localCell.formula.trim())) continue;
        const masterCell = masterShape.sheet.cells[cellName];
        if (!masterCell || !cellsEqual(localCell, masterCell)) {
          markDirty(shape, buildCanonicalKey(scopePrefix, localCell.name), localCell);
        }
      }

      for (const [secKey, localSec] of Object.entries(shape.sheet.sections)) {
        if (localSec.name === 'Field') continue;
        const masterSec = masterShape.sheet.sections[secKey];
        for (const [cellName, localCell] of Object.entries(localSec.cells)) {
          if (localCell.formula && /^inh$/i.test(localCell.formula.trim())) continue;
          const masterCell = masterSec?.cells[cellName];
          if (!masterCell || !cellsEqual(localCell, masterCell)) {
            markDirty(shape, buildCanonicalKey(scopePrefix, localCell.name, localSec), localCell);
          }
        }
        for (const localRow of localSec.rows) {
          if (localRow.del === true) continue;
          const masterRow = masterSec ? findMatchingMasterRow(masterSec, localRow) : undefined;
          for (const [cellName, localCell] of Object.entries(localRow.cells)) {
            if (localCell.formula && /^inh$/i.test(localCell.formula.trim())) continue;
            const masterCell = masterRow?.cells[cellName];
            if (!masterCell || !cellsEqual(localCell, masterCell)) {
              markDirty(
                shape,
                buildCanonicalKey(scopePrefix, localCell.name, localSec, localRow),
                localCell,
              );
            }
          }
        }
      }
    }

    if (dirtyKeysUpper.size === 0) return 0;

    // 2. Gather candidate Master-inherited formula cells on shapes in dirty scopes
    interface MasterCandidate {
      key: string;
      keyUpper: string;
      shape: VShape;
      masterCell: VCell;
      ast: AstNode;
      section?: VSection;
      sectionKey?: string;
      row?: VRow;
      depsUpper: string[];
    }

    const candidates = new Map<string, MasterCandidate>();

    const addCandidate = (
      shape: VShape,
      masterCell: VCell,
      section?: VSection,
      sectionKey?: string,
      row?: VRow,
    ): void => {
      if (!isEvaluableFormula(masterCell.formula)) return;
      const trimmed = masterCell.formula.trim();
      if (HEX_COLOR_RE.test(trimmed)) return;
      let ast: AstNode;
      try {
        ast = parseFormula(trimmed);
      } catch {
        return;
      }
      const key = buildCanonicalKey(`Sheet.${shape.id}`, masterCell.name, section, row);
      const keyUpper = key.toUpperCase();
      if (candidates.has(keyUpper) || env.nodesUpper.has(keyUpper)) return;

      const depsUpper: string[] = [];
      const refs = extractCellRefs(ast);
      for (const ref of refs) {
        const resolved = lookupRefKeyAndCell(env, ref, shape);
        if (resolved) {
          depsUpper.push(resolved.key.toUpperCase());
        }
      }
      candidates.set(keyUpper, {
        key,
        keyUpper,
        shape,
        masterCell,
        ast,
        section,
        sectionKey,
        row,
        depsUpper,
      });
    };

    for (const shape of allShapes) {
      if (shape.masterId === undefined) continue;
      const scopeKey = env.masterScopeKeyByShapeId.get(shape.id);
      if (!dirtyScopes.has(`shape:${shape.id}`) && (!scopeKey || !dirtyScopes.has(scopeKey))) {
        continue;
      }
      const masterShape = findMasterShape(env.doc, shape);
      if (!masterShape) continue;

      for (const [cellName, masterCell] of Object.entries(masterShape.sheet.cells)) {
        const localCell = shape.sheet.cells[cellName];
        if (localCell && !(localCell.formula && /^inh$/i.test(localCell.formula.trim()))) {
          continue;
        }
        addCandidate(shape, masterCell);
      }

      for (const [secKey, masterSec] of Object.entries(masterShape.sheet.sections)) {
        if (masterSec.name === 'Field') continue;
        const localSec = shape.sheet.sections[secKey];
        for (const [cellName, masterCell] of Object.entries(masterSec.cells)) {
          const localCell = localSec?.cells[cellName];
          if (localCell && !(localCell.formula && /^inh$/i.test(localCell.formula.trim()))) {
            continue;
          }
          addCandidate(shape, masterCell, masterSec, secKey);
        }
        for (const masterRow of masterSec.rows) {
          if (masterRow.del === true) continue;
          const localRow = findMatchingLocalRow(localSec, masterRow);
          if (localRow?.del === true) continue;
          for (const [cellName, masterCell] of Object.entries(masterRow.cells)) {
            const localCell = localRow?.cells[cellName];
            if (localCell && !(localCell.formula && /^inh$/i.test(localCell.formula.trim()))) {
              continue;
            }
            addCandidate(shape, masterCell, masterSec, secKey, masterRow);
          }
        }
      }
    }

    if (candidates.size === 0) return 0;

    // 3. Fixed-point mark candidates transitively dependent on dirtyKeys
    const affected = new Set<string>();
    let changed = true;
    while (changed) {
      changed = false;
      for (const cand of candidates.values()) {
        if (affected.has(cand.keyUpper)) continue;
        if (
          cand.depsUpper.some((d) => dirtyKeysUpper.has(d) || affected.has(d))
        ) {
          affected.add(cand.keyUpper);
          changed = true;
        }
      }
    }

    if (affected.size === 0) return 0;

    // 4. Topological sort of affected candidates (cycle-safe)
    const visitState = new Map<string, 1 | 2>();
    const order: MasterCandidate[] = [];
    const visit = (keyUpper: string): void => {
      if (visitState.has(keyUpper)) return;
      visitState.set(keyUpper, 1);
      const cand = candidates.get(keyUpper);
      if (cand) {
        for (const dep of cand.depsUpper) {
          if (affected.has(dep) && !visitState.has(dep)) {
            visit(dep);
          }
        }
        order.push(cand);
      }
      visitState.set(keyUpper, 2);
    };
    for (const keyUpper of affected) {
      visit(keyUpper);
    }

    // 5. Evaluate and materialize only when cleanly different from Master cache
    let updated = 0;
    for (const cand of order) {
      const fnCtx = buildFunctionContext(env, cand.shape, cand.masterCell);
      const val = evaluateAst(env, cand.ast, cand.shape, fnCtx);
      if (val.kind === 'error') continue;

      env.evaluatedValues.set(
        cand.key,
        val.kind === 'point'
          ? numVal(isYCoordinateCell(cand.masterCell.name) ? val.y : val.x, val.unit)
          : val,
      );
      const masterVal = cellToFormulaValue(cand.masterCell);
      if (formulaValuesEqual(val, masterVal)) continue;

      const nextCell: VCell = {
        name: cand.masterCell.name,
        value: cand.masterCell.value,
        formula: cand.masterCell.formula,
      };
      if (cand.masterCell.unit !== undefined) {
        nextCell.unit = cand.masterCell.unit;
      }
      writeValueToCell(nextCell, val);

      if (!cand.section || !cand.sectionKey) {
        cand.shape.sheet.cells[cand.masterCell.name] = nextCell;
      } else {
        let localSec = cand.shape.sheet.sections[cand.sectionKey];
        if (!localSec) {
          localSec = {
            name: cand.section.name,
            cells: {},
            rows: [],
          };
          if (cand.section.index !== undefined) {
            localSec.index = cand.section.index;
          }
          cand.shape.sheet.sections[cand.sectionKey] = localSec;
        }
        if (!cand.row) {
          localSec.cells[cand.masterCell.name] = nextCell;
        } else {
          let localRow = findMatchingLocalRow(localSec, cand.row);
          if (!localRow) {
            localRow = { cells: {} };
            if (cand.row.index !== undefined) localRow.index = cand.row.index;
            if (cand.row.name !== undefined) localRow.name = cand.row.name;
            if (cand.row.type !== undefined) localRow.type = cand.row.type;
            localSec.rows.push(localRow);
          }
          localRow.cells[cand.masterCell.name] = nextCell;
        }
      }
      updated += 1;
    }

    return updated;
  }

  private evaluateInheritedFields(env: PageEvalEnv): number {
    let updated = 0;

    const visitShapes = (shapes: readonly VShape[]): void => {
      for (const shape of shapes) {
        const masterShape = findMasterShape(env.doc, shape);
        const masterField = masterShape?.sheet.sections.Field;
        if (masterField && masterField.rows.length > 0) {
          let localField = shape.sheet.sections.Field;
          for (const masterRow of masterField.rows) {
            if (masterRow.del === true) continue;
            const masterValCell = masterRow.cells.Value;
            if (!masterValCell || !isEvaluableFormula(masterValCell.formula)) continue;

            const matchLocal = localField?.rows.find((lr) =>
              masterRow.name !== undefined && lr.name !== undefined
                ? lr.name === masterRow.name
                : masterRow.index !== undefined && lr.index === masterRow.index,
            );
            if (matchLocal?.del === true) continue;
            // Local non-Inh formula was already evaluated by the DAG
            if (matchLocal?.cells.Value && isEvaluableFormula(matchLocal.cells.Value.formula)) {
              continue;
            }

            let ast: AstNode;
            try {
              ast = parseFormula(masterValCell.formula.trim());
            } catch {
              continue;
            }

            const fnCtx = buildFunctionContext(env, shape, matchLocal?.cells.Value ?? masterValCell);
            const val = evaluateAst(env, ast, shape, fnCtx);
            if (val.kind === 'error') continue;

            if (!localField) {
              localField = { name: 'Field', cells: {}, rows: [] };
              shape.sheet.sections.Field = localField;
            }

            let targetRow = matchLocal;
            if (!targetRow) {
              targetRow = {
                cells: {},
              };
              if (masterRow.index !== undefined) targetRow.index = masterRow.index;
              if (masterRow.name !== undefined) targetRow.name = masterRow.name;
              if (masterRow.type !== undefined) targetRow.type = masterRow.type;
              localField.rows.push(targetRow);
            }

            const nextCell: VCell = {
              name: 'Value',
              value: matchLocal?.cells.Value?.value ?? masterValCell.value,
              formula: masterValCell.formula,
            };
            const unit = matchLocal?.cells.Value?.unit ?? masterValCell.unit;
            if (unit !== undefined) {
              nextCell.unit = unit;
            }
            writeValueToCell(nextCell, val);
            targetRow.cells.Value = nextCell;
            updated += 1;
          }
        }

        if (shape.shapes.length > 0) {
          visitShapes(shape.shapes);
        }
      }
    };

    visitShapes(env.page.shapes);
    return updated;
  }

  /**
   * Evaluate every page in `doc`, aggregating updated cell counts, errors, and cycles.
   */
  public evaluateDocument(doc: VDocument): EvaluationResult {
    let updatedCells = 0;
    const errors: Array<{ cellKey: string; error: string }> = [];
    const cycles: string[][] = [];

    for (const page of doc.pages) {
      const res = this.evaluatePage(doc, page);
      updatedCells += res.updatedCells;
      errors.push(...res.errors);
      cycles.push(...res.cycles);
    }

    return { updatedCells, errors, cycles };
  }

  private createPageEnv(doc: VDocument, page: VPage, registerNodes: boolean): PageEvalEnv {
    const shapesById = new Map<number, VShape>();
    const parentChainById = new Map<number, VShape[]>();
    const masterSiblingsByScope = new Map<string, Map<number, VShape>>();
    const masterScopeKeyByShapeId = new Map<number, string>();
    indexShapesRecursive(
      doc,
      page.shapes,
      [],
      shapesById,
      parentChainById,
      masterSiblingsByScope,
      masterScopeKeyByShapeId,
    );

    const env: PageEvalEnv = {
      doc,
      page,
      shapesById,
      parentChainById,
      masterSiblingsByScope,
      masterScopeKeyByShapeId,
      nodes: new Map(),
      nodesUpper: new Map(),
      evaluatedValues: new Map(),
    };

    if (registerNodes) {
      this.registerSheetNodes(env, doc.documentSheet, 'TheDoc', page);
      this.registerSheetNodes(env, page.sheet, 'ThePage', page);

      const registerShapes = (shapes: readonly VShape[]): void => {
        for (const shape of shapes) {
          this.registerSheetNodes(env, shape.sheet, `Sheet.${shape.id}`, page, shape);
          if (shape.shapes.length > 0) {
            registerShapes(shape.shapes);
          }
        }
      };
      registerShapes(page.shapes);
    }

    return env;
  }

  private registerSheetNodes(
    env: PageEvalEnv,
    sheet: VShapeSheet,
    scopePrefix: string,
    page: VPage,
    shape?: VShape,
  ): void {
    // Singleton cells
    for (const cell of Object.values(sheet.cells)) {
      this.maybeRegisterCell(env, scopePrefix, cell, page, shape);
    }

    // Section singleton & row cells
    for (const section of Object.values(sheet.sections)) {
      for (const cell of Object.values(section.cells)) {
        this.maybeRegisterCell(env, scopePrefix, cell, page, shape, section);
      }
      for (const row of section.rows) {
        if (row.del === true) continue;
        for (const cell of Object.values(row.cells)) {
          this.maybeRegisterCell(env, scopePrefix, cell, page, shape, section, row);
        }
      }
    }
  }

  private maybeRegisterCell(
    env: PageEvalEnv,
    scopePrefix: string,
    cell: VCell,
    page: VPage,
    shape?: VShape,
    section?: VSection,
    row?: VRow,
  ): void {
    let formulaToEval: string | undefined = cell.formula;
    let isInheritedInh = false;

    if (
      !isEvaluableFormula(formulaToEval) &&
      shape !== undefined &&
      shape.masterId !== undefined &&
      cell.formula !== undefined &&
      /^inh$/i.test(cell.formula.trim())
    ) {
      const masterShape = findMasterShape(env.doc, shape);
      const masterCell = masterShape
        ? this.findMatchingMasterCell(masterShape.sheet, cell.name, section, row)
        : undefined;
      if (masterCell && isEvaluableFormula(masterCell.formula)) {
        formulaToEval = masterCell.formula;
        isInheritedInh = true;
      }
    }

    if (!isEvaluableFormula(formulaToEval)) return;
    const trimmed = formulaToEval.trim();
    const key = buildCanonicalKey(scopePrefix, cell.name, section, row);

    if (HEX_COLOR_RE.test(trimmed)) {
      const node: DagNode = {
        key,
        cell,
        formula: formulaToEval,
        ast: null,
        syntaxError: false,
        isHexLiteral: true,
        isInheritedInh,
        ownerPage: page,
        ownerShape: shape,
        scopeKey: scopePrefix,
        deps: [],
      };
      env.nodes.set(key, node);
      env.nodesUpper.set(key.toUpperCase(), node);
      return;
    }

    let ast: AstNode | null = null;
    let syntaxError = false;
    try {
      ast = parseFormula(trimmed);
    } catch {
      syntaxError = true;
    }

    const node: DagNode = {
      key,
      cell,
      formula: formulaToEval,
      ast,
      syntaxError,
      isHexLiteral: false,
      isInheritedInh,
      ownerPage: page,
      ownerShape: shape,
      scopeKey: scopePrefix,
      deps: [],
    };
    env.nodes.set(key, node);
    env.nodesUpper.set(key.toUpperCase(), node);
  }

  private findMatchingMasterCell(
    masterSheet: VShapeSheet,
    cellName: string,
    section?: VSection,
    row?: VRow,
  ): VCell | undefined {
    if (!section) {
      return findCellCaseInsensitive(masterSheet.cells, cellName)?.cell;
    }
    const masterSec = findSheetSection(masterSheet, {
      sectionName: section.name,
      sectionIndex: section.index ?? 0,
      cellName,
    });
    if (!masterSec) return undefined;
    if (!row) {
      return findCellCaseInsensitive(masterSec.cells, cellName)?.cell;
    }
    const masterRow = masterSec.rows.find((mr) =>
      row.name !== undefined && mr.name !== undefined
        ? mr.name.toLowerCase() === row.name.toLowerCase()
        : row.index !== undefined && mr.index === row.index,
    );
    if (!masterRow || masterRow.del === true) return undefined;
    return findCellCaseInsensitive(masterRow.cells, cellName)?.cell;
  }

  private canonicalizeCycleSignature(cycle: readonly string[]): string {
    if (cycle.length === 0) return '';
    let minIdx = 0;
    for (let i = 1; i < cycle.length; i += 1) {
      if (cycle[i] < cycle[minIdx]) {
        minIdx = i;
      }
    }
    const rotated = [...cycle.slice(minIdx), ...cycle.slice(0, minIdx)];
    return rotated.join('->');
  }
}

// ---------------------------------------------------------------------------
// Value Equality & Shared Target-Address Helpers
// ---------------------------------------------------------------------------

function formulaValuesEqual(a: FormulaValue, b: FormulaValue): boolean {
  if (a.kind === 'error' || b.kind === 'error') {
    return a.kind === 'error' && b.kind === 'error' && a.code === b.code;
  }
  if (a.kind === 'empty' && b.kind === 'empty') {
    return true;
  }
  if (
    (a.kind === 'number' || a.kind === 'boolean') &&
    (b.kind === 'number' || b.kind === 'boolean')
  ) {
    const na = asNumber(a);
    const nb = asNumber(b);
    return na !== null && nb !== null && Math.abs(na - nb) <= FLOAT_EPSILON;
  }
  if (a.kind === 'string' && b.kind === 'string') {
    return a.value === b.value;
  }
  if (a.kind === 'point' && b.kind === 'point') {
    return Math.abs(a.x - b.x) <= FLOAT_EPSILON && Math.abs(a.y - b.y) <= FLOAT_EPSILON;
  }
  return false;
}

function cellsEqual(a: VCell, b: VCell): boolean {
  if ((a.err ?? '') !== (b.err ?? '')) {
    return false;
  }
  return formulaValuesEqual(cellToFormulaValue(a), cellToFormulaValue(b));
}

function createStandalonePageEnv(doc: VDocument, page: VPage): PageEvalEnv {
  const shapesById = new Map<number, VShape>();
  const parentChainById = new Map<number, VShape[]>();
  const masterSiblingsByScope = new Map<string, Map<number, VShape>>();
  const masterScopeKeyByShapeId = new Map<number, string>();
  indexShapesRecursive(
    doc,
    page.shapes,
    [],
    shapesById,
    parentChainById,
    masterSiblingsByScope,
    masterScopeKeyByShapeId,
  );
  return {
    doc,
    page,
    shapesById,
    parentChainById,
    masterSiblingsByScope,
    masterScopeKeyByShapeId,
    nodes: new Map(),
    nodesUpper: new Map(),
    evaluatedValues: new Map(),
  };
}

function cloneRowDeep(row: VRow): VRow {
  const cells: Record<string, VCell> = {};
  for (const [k, c] of Object.entries(row.cells)) {
    cells[k] = { ...c };
  }
  const cloned: VRow = { cells };
  if (row.index !== undefined) cloned.index = row.index;
  if (row.name !== undefined) cloned.name = row.name;
  if (row.type !== undefined) cloned.type = row.type;
  if (row.del !== undefined) cloned.del = row.del;
  return cloned;
}

function unwrapGetRef(node: AstNode): CellRefNode | null {
  if (node.kind === 'cellRef') {
    return node;
  }
  if (node.kind === 'call' && node.name === 'GETREF' && node.args.length >= 1) {
    return node.args[0].kind === 'cellRef' ? node.args[0] : null;
  }
  return null;
}

function findSetAtRefCall(node: AstNode): CallNode | null {
  if (node.kind === 'call') {
    if (node.name === 'SETATREF') {
      return node;
    }
    for (const arg of node.args) {
      const found = findSetAtRefCall(arg);
      if (found) return found;
    }
    return null;
  }
  if (node.kind === 'unary') {
    return findSetAtRefCall(node.operand);
  }
  if (node.kind === 'binary') {
    return findSetAtRefCall(node.left) ?? findSetAtRefCall(node.right);
  }
  return null;
}

interface ResolvedCellAddress {
  shape: VShape;
  sectionKey?: string;
  rowKey?: string | number;
  cellName: string;
  canonicalKey: string;
  existingCell?: VCell;
  localRow?: VRow;
  masterRow?: VRow;
}

function resolveTargetCellAddress(
  env: PageEvalEnv,
  targetRef: CellRefNode,
  currentShape: VShape,
): ResolvedCellAddress | null {
  const owner = resolveTargetOwner(env, targetRef, currentShape);
  if (!owner || owner.kind !== 'shape') {
    return null;
  }

  const targetShape = owner.shape;
  const masterShape = findMasterShape(env.doc, targetShape);
  const path = parseCellPath(targetRef.cell);

  if (!path.sectionName) {
    const localFound = findCellCaseInsensitive(targetShape.sheet.cells, path.cellName);
    const masterFound = masterShape
      ? findCellCaseInsensitive(masterShape.sheet.cells, path.cellName)
      : undefined;
    const cellName = localFound?.key ?? masterFound?.key ?? path.cellName;
    return {
      shape: targetShape,
      cellName,
      canonicalKey: buildCanonicalKey(owner.scopePrefix, cellName),
      existingCell: localFound?.cell ?? masterFound?.cell,
    };
  }

  // Locate actual section key on local shape or master shape (handles Actions vs Action)
  const localSec = findSheetSection(targetShape.sheet, path);
  const masterSec = masterShape ? findSheetSection(masterShape.sheet, path) : undefined;
  const activeSec = localSec ?? masterSec;

  let sectionKey =
    path.sectionName === 'Geometry'
      ? `Geometry:${path.sectionIndex ?? 0}`
      : path.sectionName;
  if (activeSec) {
    for (const [k, s] of Object.entries(localSec ? targetShape.sheet.sections : masterShape!.sheet.sections)) {
      if (s === activeSec) {
        sectionKey = k;
        break;
      }
    }
  }

  if (path.rowName === undefined && path.rowIndex === undefined) {
    const localFound = localSec ? findCellCaseInsensitive(localSec.cells, path.cellName) : undefined;
    const masterFound = masterSec ? findCellCaseInsensitive(masterSec.cells, path.cellName) : undefined;
    const cellName = localFound?.key ?? masterFound?.key ?? path.cellName;
    return {
      shape: targetShape,
      sectionKey,
      cellName,
      canonicalKey: activeSec
        ? buildCanonicalKey(owner.scopePrefix, cellName, activeSec)
        : `${owner.scopePrefix}!${sectionKey}.${cellName}`,
      existingCell: localFound?.cell ?? masterFound?.cell,
    };
  }

  const localRow = localSec ? findSectionRow(localSec, path) : undefined;
  const masterRow = masterSec ? findSectionRow(masterSec, path) : undefined;
  const activeRow = localRow ?? masterRow;
  const rowKey = path.rowName ?? path.rowIndex;

  const localFound = localRow ? findCellCaseInsensitive(localRow.cells, path.cellName) : undefined;
  const masterFound = masterRow ? findCellCaseInsensitive(masterRow.cells, path.cellName) : undefined;
  const cellName = localFound?.key ?? masterFound?.key ?? path.cellName;

  const canonicalKey =
    activeSec && activeRow
      ? buildCanonicalKey(owner.scopePrefix, cellName, activeSec, activeRow)
      : `${owner.scopePrefix}!${formatNormalizedCellPath(path)}`;

  return {
    shape: targetShape,
    sectionKey,
    rowKey,
    cellName,
    canonicalKey,
    existingCell: localFound?.cell ?? masterFound?.cell,
    localRow,
    masterRow,
  };
}

function formulaValueToLiteralFormula(val: FormulaValue, existingUnit?: string): string {
  switch (val.kind) {
    case 'boolean':
      return val.value ? 'TRUE' : 'FALSE';
    case 'number':
      if ((existingUnit ?? '').toUpperCase() === 'BOOL') {
        return val.value !== 0 ? 'TRUE' : 'FALSE';
      }
      return formatCachedNumber(val.value);
    case 'string':
      return `"${val.value.replace(/"/g, '""')}"`;
    case 'point':
      return formatCachedNumber(val.x);
    case 'empty':
    case 'error':
      return '';
  }
}

// ---------------------------------------------------------------------------
// SETATREF Write-Back & Action Execution Helpers
// ---------------------------------------------------------------------------

/**
 * Evaluate a `SETATREF(target, expr?, ignoreEval?)` write-back when a user edits
 * a cell such as `Height` on a Visio shape (e.g., `1-40 RU Rack Item`).
 * Returns the resolved target cell address and computed numeric value, or `null`
 * if the cell does not contain a valid `SETATREF`.
 */
export function evaluateSetAtRefWrite(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  cellName: string,
  newNumericValue: number,
): SetAtRefWriteTarget | null {
  if (!Number.isFinite(newNumericValue)) {
    return null;
  }

  const resolvedCell = resolveShapeCell(doc, shape, cellName);
  const formula = resolvedCell?.cell.formula;
  if (!isEvaluableFormula(formula)) {
    return null;
  }

  let ast: AstNode;
  try {
    ast = parseFormula(formula.trim());
  } catch {
    return null;
  }

  const setAtRefCall = findSetAtRefCall(ast);
  if (!setAtRefCall || setAtRefCall.args.length < 1) {
    return null;
  }

  const targetRef = unwrapGetRef(setAtRefCall.args[0]);
  if (!targetRef) {
    return null;
  }

  const env = createStandalonePageEnv(doc, page);
  const targetAddr = resolveTargetCellAddress(env, targetRef, shape);
  if (!targetAddr) {
    return null;
  }

  let computedValue = newNumericValue;
  if (setAtRefCall.args.length >= 2 && setAtRefCall.args[1].kind !== 'empty') {
    let exprAst: AstNode = setAtRefCall.args[1];
    if (exprAst.kind === 'call' && exprAst.name === 'SETATREFEVAL' && exprAst.args.length >= 1) {
      exprAst = exprAst.args[0];
    }
    const fnCtx = buildFunctionContext(env, shape, resolvedCell?.cell);
    const evaluated = evaluateAst(env, exprAst, shape, fnCtx, {
      setAtRefExprValue: numVal(newNumericValue),
    });
    if (evaluated.kind === 'error') {
      return null;
    }
    const num = asNumber(evaluated);
    if (num === null || !Number.isFinite(num)) {
      return null;
    }
    computedValue = Object.is(num, -0) ? 0 : num;
  }

  const result: SetAtRefWriteTarget = {
    shapeId: targetAddr.shape.id,
    cellName: targetAddr.cellName,
    computedValue,
  };
  if (targetAddr.sectionKey !== undefined) {
    result.sectionKey = targetAddr.sectionKey;
  }
  if (targetAddr.rowKey !== undefined) {
    result.rowKey = targetAddr.rowKey;
  }
  return result;
}

/**
 * Execute a shape `Actions` / `Action` row formula (e.g. `Install`, `Remove`, `Verify`)
 * on a scratch evaluation state without mutating `doc` or `shape`, returning the menu
 * label and ordered cell patches (`SETF` results, including `clonedFromMasterRow` when
 * a targeted row exists only on the Master shape).
 */
export function executeShapeAction(
  doc: VDocument,
  page: VPage,
  shape: VShape,
  actionRowKey: string | number,
): ExecuteShapeActionResult | null {
  const actionCell =
    resolveShapeCell(doc, shape, 'Action', 'Actions', actionRowKey) ??
    resolveShapeCell(doc, shape, 'Action', 'Action', actionRowKey);

  const actionFormula = actionCell?.cell.formula;
  if (!isEvaluableFormula(actionFormula)) {
    return null;
  }

  let ast: AstNode;
  try {
    ast = parseFormula(actionFormula.trim());
  } catch {
    return null;
  }

  const env = createStandalonePageEnv(doc, page);
  const fnCtx = buildFunctionContext(env, shape, actionCell?.cell);

  // Resolve menu label before applying side effects (matching clicked menu item)
  const menuCell =
    resolveShapeCell(doc, shape, 'Menu', 'Actions', actionRowKey) ??
    resolveShapeCell(doc, shape, 'Menu', 'Action', actionRowKey);
  let menuLabel = menuCell?.cell.value ?? String(actionRowKey);
  if (menuCell?.cell.formula && isEvaluableFormula(menuCell.cell.formula)) {
    try {
      const menuAst = parseFormula(menuCell.cell.formula.trim());
      const menuVal = evaluateAst(env, menuAst, shape, fnCtx);
      if (menuVal.kind !== 'error' && menuVal.kind !== 'empty') {
        menuLabel = asString(menuVal);
      }
    } catch {
      // Keep cached menuLabel
    }
  }

  const patchesByKey = new Map<string, ShapeCellPatch>();
  const clonedRowsByKey = new Map<string, VRow>();

  const runActionStmt = (node: AstNode): void => {
    if (node.kind === 'binary' && node.op === '+') {
      runActionStmt(node.left);
      runActionStmt(node.right);
      return;
    }

    if (node.kind === 'call') {
      if (node.name === 'IF') {
        if (node.args.length < 2) return;
        const cond = evaluateAst(env, node.args[0], shape, fnCtx);
        if (cond.kind === 'error') return;
        if (asBoolean(cond)) {
          runActionStmt(node.args[1]);
        } else if (node.args.length >= 3) {
          runActionStmt(node.args[2]);
        }
        return;
      }

      if (node.name === 'SETF') {
        if (node.args.length < 2) return;
        const targetRef = unwrapGetRef(node.args[0]);
        if (!targetRef) return;
        const targetAddr = resolveTargetCellAddress(env, targetRef, shape);
        if (!targetAddr) return;

        const nextVal = evaluateAst(env, node.args[1], shape, fnCtx);
        if (nextVal.kind === 'error') return;

        const existingUnit = targetAddr.existingCell?.unit;
        const nextCell: VCell = {
          name: targetAddr.cellName,
          value: targetAddr.existingCell?.value ?? '',
          formula: formulaValueToLiteralFormula(nextVal, existingUnit),
        };
        if (existingUnit !== undefined) {
          nextCell.unit = existingUnit;
        }
        writeValueToCell(nextCell, nextVal);

        const patch: ShapeCellPatch = {
          shapeId: targetAddr.shape.id,
          cellName: targetAddr.cellName,
          cell: nextCell,
        };
        if (targetAddr.sectionKey !== undefined) {
          patch.sectionKey = targetAddr.sectionKey;
        }
        if (targetAddr.rowKey !== undefined) {
          patch.rowKey = targetAddr.rowKey;
        }

        if (
          targetAddr.sectionKey !== undefined &&
          targetAddr.rowKey !== undefined &&
          !targetAddr.localRow &&
          targetAddr.masterRow
        ) {
          const rowCacheKey = `${targetAddr.shape.id}!${targetAddr.sectionKey}.${targetAddr.rowKey}`;
          let clonedRow = clonedRowsByKey.get(rowCacheKey);
          if (!clonedRow) {
            clonedRow = cloneRowDeep(targetAddr.masterRow);
            clonedRowsByKey.set(rowCacheKey, clonedRow);
          }
          clonedRow.cells[targetAddr.cellName] = { ...nextCell };
          patch.clonedFromMasterRow = clonedRow;
        }

        // Update scratch evaluation map so subsequent IF(...) / SETF(...) read the new value
        env.evaluatedValues.set(targetAddr.canonicalKey, nextVal);
        patchesByKey.set(targetAddr.canonicalKey.toUpperCase(), patch);
        return;
      }
    }
  };

  runActionStmt(ast);

  return {
    menuLabel,
    patches: Array.from(patchesByKey.values()),
  };
}
