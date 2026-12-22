import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronRight,
  Filter,
  Lock,
  Maximize2,
  Minimize2,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import {
  VISIO_FACTORY_DOCUMENT_CELLS,
  VISIO_FACTORY_PAGE_CELLS,
  createCell,
} from '@/core/document/factory';
import { isGuarded, ShapeSheetEvaluator } from '@/core/shapesheet/evaluator';
import type { FormulaValue } from '@/core/shapesheet/functions';
import {
  resolveDocumentCell,
  resolveEffectiveSections,
  resolvePageCell,
  resolveShapeCell,
  type CellOrigin,
  type ResolvedCell,
} from '@/core/shapesheet/inheritance';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VPage, VRow, VSection, VShape } from '@/types/visio';

// ---------------------------------------------------------------------------
// Types & Constants
// ---------------------------------------------------------------------------

type TargetKind = 'shape' | 'page' | 'document';
type ViewMode = 'formulas' | 'values';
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

type SectionFilterId =
  | 'shapeTransform'
  | 'oneDEndpoints'
  | 'lineFormat'
  | 'fillFormat'
  | 'textTransform'
  | 'textBlock'
  | 'protection'
  | 'shapeLayout'
  | 'miscellaneous'
  | 'geometry'
  | 'property'
  | 'user'
  | 'connection'
  | 'control'
  | 'character'
  | 'paragraph'
  | 'layer';

type AddableShapeSection = 'Property' | 'User' | 'Connection' | 'Control' | 'Geometry';

interface SectionFilterDef {
  id: SectionFilterId;
  label: string;
  kind: 'singleton' | 'tabular';
  scope: 'shape' | 'page';
}

interface SingletonGroupDef {
  id: SectionFilterId;
  title: string;
  cells: readonly string[];
}

interface ActiveCellRef {
  key: string;
  target: TargetKind;
  cellName: string;
  label: string;
  sectionKey?: string;
  sectionBaseName?: string;
  rowKey?: string | number;
  rowIndex?: number;
  unit?: string;
  formula: string;
  value: string;
  origin: CellOrigin;
  isLocal: boolean;
  isInherited: boolean;
  err?: string;
  readOnly: boolean;
}

const MIN_DRAWER_HEIGHT = 140;
const MAX_DRAWER_HEIGHT = 520;
const DEFAULT_DRAWER_HEIGHT = 280;

const previewEvaluator = new ShapeSheetEvaluator();

const SECTION_FILTERS: readonly SectionFilterDef[] = [
  { id: 'shapeTransform', label: 'Shape Transform', kind: 'singleton', scope: 'shape' },
  { id: 'oneDEndpoints', label: '1-D Endpoints', kind: 'singleton', scope: 'shape' },
  { id: 'lineFormat', label: 'Line Format', kind: 'singleton', scope: 'shape' },
  { id: 'fillFormat', label: 'Fill Format', kind: 'singleton', scope: 'shape' },
  { id: 'textTransform', label: 'Text Transform', kind: 'singleton', scope: 'shape' },
  { id: 'textBlock', label: 'Text Block', kind: 'singleton', scope: 'shape' },
  { id: 'protection', label: 'Protection', kind: 'singleton', scope: 'shape' },
  { id: 'shapeLayout', label: 'Shape Layout', kind: 'singleton', scope: 'shape' },
  { id: 'miscellaneous', label: 'Miscellaneous', kind: 'singleton', scope: 'shape' },
  { id: 'geometry', label: 'Geometry', kind: 'tabular', scope: 'shape' },
  { id: 'property', label: 'Property (Shape Data)', kind: 'tabular', scope: 'shape' },
  { id: 'user', label: 'User', kind: 'tabular', scope: 'shape' },
  { id: 'connection', label: 'Connection', kind: 'tabular', scope: 'shape' },
  { id: 'control', label: 'Control', kind: 'tabular', scope: 'shape' },
  { id: 'character', label: 'Character', kind: 'tabular', scope: 'shape' },
  { id: 'paragraph', label: 'Paragraph', kind: 'tabular', scope: 'shape' },
  { id: 'layer', label: 'Layer', kind: 'tabular', scope: 'page' },
];

const DEFAULT_ENABLED_SECTIONS: ReadonlySet<SectionFilterId> = new Set<SectionFilterId>([
  'shapeTransform',
  'oneDEndpoints',
  'lineFormat',
  'fillFormat',
  'textTransform',
  'textBlock',
  'protection',
  'shapeLayout',
  'miscellaneous',
  'geometry',
  'property',
  'user',
  'connection',
  'control',
  'character',
  'paragraph',
  'layer',
]);

const SHAPE_SINGLETON_GROUPS: readonly SingletonGroupDef[] = [
  {
    id: 'shapeTransform',
    title: 'Shape Transform',
    cells: [
      'PinX',
      'PinY',
      'Width',
      'Height',
      'LocPinX',
      'LocPinY',
      'Angle',
      'FlipX',
      'FlipY',
      'ResizeMode',
    ],
  },
  {
    id: 'oneDEndpoints',
    title: '1-D Endpoints',
    cells: ['BeginX', 'BeginY', 'EndX', 'EndY'],
  },
  {
    id: 'lineFormat',
    title: 'Line Format',
    cells: [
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
    ],
  },
  {
    id: 'fillFormat',
    title: 'Fill Format',
    cells: [
      'FillForegnd',
      'FillBkgnd',
      'FillPattern',
      'FillForegndTrans',
      'FillBkgndTrans',
      'ShdwForegnd',
      'ShdwBkgnd',
      'ShdwPattern',
      'ShapeShdwOffsetX',
      'ShapeShdwOffsetY',
      'ShapeShdwBlur',
      'ShapeShdwType',
    ],
  },
  {
    id: 'textTransform',
    title: 'Text Transform',
    cells: [
      'TxtPinX',
      'TxtPinY',
      'TxtWidth',
      'TxtHeight',
      'TxtLocPinX',
      'TxtLocPinY',
      'TxtAngle',
    ],
  },
  {
    id: 'textBlock',
    title: 'Text Block Format',
    cells: [
      'LeftMargin',
      'RightMargin',
      'TopMargin',
      'BottomMargin',
      'VerticalAlign',
      'TextBkgnd',
      'TextBkgndTrans',
      'DefaultTabStop',
    ],
  },
  {
    id: 'protection',
    title: 'Protection',
    cells: [
      'LockWidth',
      'LockHeight',
      'LockMoveX',
      'LockMoveY',
      'LockAspect',
      'LockDelete',
      'LockBegin',
      'LockEnd',
      'LockRotate',
      'LockVtxEdit',
      'LockTextEdit',
      'LockFormat',
      'LockGroup',
      'LockSelect',
    ],
  },
  {
    id: 'shapeLayout',
    title: 'Shape Layout',
    cells: [
      'ShapeRouteStyle',
      'ConLineRouteExt',
      'ConLineJumpCode',
      'ConLineJumpStyle',
      'ShapePlowCode',
      'ShapeFixedCode',
    ],
  },
  {
    id: 'miscellaneous',
    title: 'Miscellaneous',
    cells: [
      'NoObjHandles',
      'NonPrinting',
      'NoCtlHandles',
      'HideText',
      'GlueType',
      'ObjType',
      'Comment',
      'BegTrigger',
      'EndTrigger',
      'LayerMember',
    ],
  },
];

const KNOWN_SHAPE_SINGLETON_CELLS = new Set<string>(
  SHAPE_SINGLETON_GROUPS.flatMap((g) => g.cells),
);

const PAGE_SINGLETON_GROUPS: ReadonlyArray<{ id: string; title: string; cells: readonly string[] }> = [
  {
    id: 'page-props',
    title: 'Page Properties',
    cells: [
      'PageWidth',
      'PageHeight',
      'PageScale',
      'DrawingScale',
      'DrawingSizeType',
      'DrawingScaleType',
      'ShdwOffsetX',
      'ShdwOffsetY',
      'ScaleX',
      'ScaleY',
      'CenterX',
      'CenterY',
      'OnPage',
      'UIVisibility',
    ],
  },
  {
    id: 'page-print',
    title: 'Print Properties',
    cells: [
      'PaperKind',
      'PrintPageOrientation',
      'PrintFitOnPages',
      'PrintPagesAcross',
      'PrintPagesDown',
      'PrintGrid',
      'PrintTile',
      'PageLeftMargin',
      'PageRightMargin',
      'PageTopMargin',
      'PageBottomMargin',
    ],
  },
  {
    id: 'page-ruler-grid',
    title: 'Ruler & Grid',
    cells: [
      'XRulerDensity',
      'YRulerDensity',
      'XRulerOrigin',
      'YRulerOrigin',
      'XGridDensity',
      'YGridDensity',
      'XGridSpacing',
      'YGridSpacing',
      'XGridOrigin',
      'YGridOrigin',
    ],
  },
];

const KNOWN_PAGE_SINGLETON_CELLS = new Set<string>(
  PAGE_SINGLETON_GROUPS.flatMap((g) => g.cells),
);

const TABULAR_COLUMNS: Record<string, readonly string[]> = {
  Geometry: ['X', 'Y', 'A', 'B', 'C', 'D'],
  Property: ['Label', 'Value', 'Type', 'Format', 'Prompt', 'SortKey', 'Invisible', 'Ask'],
  User: ['Value', 'Prompt'],
  Connection: ['X', 'Y', 'DirX', 'DirY', 'Type', 'AutoGen', 'Prompt'],
  Control: ['X', 'Y', 'XDyn', 'YDyn', 'XCon', 'YCon', 'CanGlue', 'Tip'],
  Character: ['Font', 'Color', 'Style', 'Size', 'ColorTrans'],
  Paragraph: ['IndFirst', 'IndLeft', 'IndRight', 'SpLine', 'SpBefore', 'SpAfter', 'HorzAlign', 'Bullet'],
  Layer: ['Name', 'Color', 'Visible', 'Print', 'Active', 'Lock', 'Snap', 'Glue', 'ColorTrans'],
};

const SECTION_NAME_TO_FILTER: Record<string, SectionFilterId> = {
  Geometry: 'geometry',
  Property: 'property',
  User: 'user',
  Connection: 'connection',
  Control: 'control',
  Character: 'character',
  Paragraph: 'paragraph',
  Layer: 'layer',
};

const LAYER_CELL_KEYS = new Set<LayerCellKey>([
  'Name',
  'Color',
  'Visible',
  'Print',
  'Active',
  'Lock',
  'Snap',
  'Glue',
  'ColorTrans',
]);

const ADDABLE_SHAPE_SECTIONS: ReadonlyArray<{ section: AddableShapeSection; label: string }> = [
  { section: 'Property', label: 'Property (Shape Data)' },
  { section: 'User', label: 'User-defined Cell' },
  { section: 'Connection', label: 'Connection Point' },
  { section: 'Control', label: 'Control Handle' },
  { section: 'Geometry', label: 'Geometry Vertex (LineTo)' },
];

// ---------------------------------------------------------------------------
// Pure Helpers
// ---------------------------------------------------------------------------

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

function isLayerCellKey(name: string): name is LayerCellKey {
  return LAYER_CELL_KEYS.has(name as LayerCellKey);
}

function formatFormulaValue(val: FormulaValue): { text: string; isError: boolean } {
  switch (val.kind) {
    case 'error':
      return { text: val.code, isError: true };
    case 'number': {
      const n = Object.is(val.value, -0) ? 0 : val.value;
      const formatted = Number.isInteger(n) ? String(n) : String(Number(n.toFixed(6)));
      return { text: val.unit ? `${formatted} ${val.unit}` : formatted, isError: false };
    }
    case 'boolean':
      return { text: val.value ? 'TRUE' : 'FALSE', isError: false };
    case 'string':
      return { text: val.value === '' ? '""' : val.value, isError: false };
    case 'point': {
      const px = Number(val.x.toFixed(4));
      const py = Number(val.y.toFixed(4));
      return { text: `PNT(${px}, ${py})`, isError: false };
    }
    case 'empty':
      return { text: '—', isError: false };
  }
}

function formatCellReference(
  target: TargetKind,
  shape: VShape | undefined,
  cellName: string,
  section?: VSection,
  row?: VRow,
  rowFallbackIdx?: number,
): string {
  const prefix =
    target === 'shape' && shape
      ? `Sheet.${shape.id}!`
      : target === 'page'
        ? 'ThePage!'
        : 'TheDoc!';

  if (!section) {
    return `${prefix}${cellName}`;
  }

  const rowIdx = row?.index ?? rowFallbackIdx ?? 1;
  const rowName = row?.name;

  if (section.name === 'Geometry') {
    const geomNum = (section.index ?? 0) + 1;
    return row ? `${prefix}Geometry${geomNum}.${cellName}${rowIdx}` : `${prefix}Geometry${geomNum}.${cellName}`;
  }
  if (section.name === 'Property') {
    return `${prefix}Prop.${rowName ?? `Row_${rowIdx}`}.${cellName}`;
  }
  if (section.name === 'User') {
    return `${prefix}User.${rowName ?? `Row_${rowIdx}`}.${cellName}`;
  }
  if (section.name === 'Connection') {
    return `${prefix}Connections.${cellName}${rowIdx}`;
  }
  if (section.name === 'Control') {
    return `${prefix}Controls.${rowName ?? `Row_${rowIdx}`}.${cellName}`;
  }
  if (section.name === 'Character') {
    return `${prefix}Char.${cellName}${rowIdx}`;
  }
  if (section.name === 'Paragraph') {
    return `${prefix}Para.${cellName}${rowIdx}`;
  }
  if (section.name === 'Layer') {
    return `${prefix}Layers.${cellName}${rowIdx + 1}`;
  }
  return `${prefix}${section.name}.${rowName ?? rowIdx}.${cellName}`;
}

function getCellDisplayText(resolved: ResolvedCell | undefined, viewMode: ViewMode): string {
  if (!resolved) return '—';
  const { cell } = resolved;
  if (cell.err) return cell.err;
  if (viewMode === 'formulas') {
    if (cell.formula !== undefined && cell.formula !== '') {
      return cell.formula;
    }
    return cell.value !== '' ? cell.value : '—';
  }
  return cell.value !== '' ? cell.value : '—';
}

function getCellTooltip(resolved: ResolvedCell | undefined): string {
  if (!resolved) return 'Unset';
  const { cell, origin, sourceId } = resolved;
  const originLabel =
    origin === 'local'
      ? 'Local (Blue)'
      : origin === 'master'
        ? `Inherited from Master #${sourceId ?? ''}`
        : origin === 'style'
          ? `Inherited from Style #${sourceId ?? ''}`
          : 'Visio Factory Default';
  const parts = [
    `${cell.name}`,
    `Formula: ${cell.formula ?? '(literal)'}`,
    `Value: ${cell.value || '—'}${cell.unit ? ` ${cell.unit}` : ''}`,
    `Origin: ${originLabel}`,
  ];
  if (cell.err) parts.push(`Error: ${cell.err}`);
  if (isGuarded(cell.formula)) parts.push('Protected with GUARD()');
  return parts.join('\n');
}

function getRowColumns(section: VSection): string[] {
  const base = TABULAR_COLUMNS[section.name] ?? [];
  const colSet = new Set<string>(base);
  for (const row of section.rows) {
    for (const key of Object.keys(row.cells)) {
      colSet.add(key);
    }
  }
  return Array.from(colSet);
}

function getRowKey(section: VSection, row: VRow, idx: number): string | number {
  if (section.name === 'Property' || section.name === 'User') {
    if (row.name !== undefined && row.name !== '') return row.name;
    if (row.index !== undefined) return row.index;
    return idx + 1;
  }
  if (row.index !== undefined) return row.index;
  if (row.name !== undefined && row.name !== '') return row.name;
  return idx + 1;
}

function getOriginBadgeClass(origin: CellOrigin): string {
  switch (origin) {
    case 'local':
      return 'bg-[#E1ECFA] text-[#0000FF] border-[#B3D1F2]';
    case 'master':
      return 'bg-[#F3F2F1] text-[#323130] border-[#D2D0CE]';
    case 'style':
      return 'bg-[#F3F2F1] text-[#323130] border-[#D2D0CE]';
    case 'default':
      return 'bg-[#FAF9F8] text-[#605E5C] border-[#E1DFDD]';
  }
}

function createNewShapeRow(shape: VShape, sectionName: AddableShapeSection): { sectionKey: string; row: VRow } {
  if (sectionName === 'Geometry') {
    const geomKey = Object.keys(shape.sheet.sections).find(
      (k) => k === 'Geometry:0' || k === 'Geometry' || k.startsWith('Geometry:'),
    ) ?? 'Geometry:0';
    const existing = shape.sheet.sections[geomKey];
    const maxIdx = existing ? existing.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0) : 0;
    const nextIdx = maxIdx + 1;
    const rowType = nextIdx === 1 ? 'MoveTo' : 'LineTo';
    return {
      sectionKey: geomKey,
      row: {
        index: nextIdx,
        type: rowType,
        cells: {
          X: createCell('X', 0, { unit: 'IN', formula: 'Width*1' }),
          Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }),
        },
      },
    };
  }

  const existing = shape.sheet.sections[sectionName];
  const maxIdx = existing ? existing.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0) : 0;
  const nextIdx = maxIdx + 1;

  if (sectionName === 'Property') {
    const existingNames = new Set((existing?.rows ?? []).map((r) => r.name));
    let n = nextIdx;
    while (existingNames.has(`Row_${n}`)) n += 1;
    const name = `Row_${n}`;
    return {
      sectionKey: 'Property',
      row: {
        index: nextIdx,
        name,
        type: 'Row',
        cells: {
          Label: createCell('Label', `Property ${n}`, { unit: 'STR' }),
          Value: createCell('Value', '', { unit: 'STR' }),
          Type: createCell('Type', 0, { unit: 'NUM' }),
          Format: createCell('Format', '', { unit: 'STR' }),
          Prompt: createCell('Prompt', '', { unit: 'STR' }),
          SortKey: createCell('SortKey', '', { unit: 'STR' }),
          Invisible: createCell('Invisible', 0, { unit: 'BOOL' }),
          Ask: createCell('Ask', 0, { unit: 'BOOL' }),
        },
      },
    };
  }

  if (sectionName === 'User') {
    const existingNames = new Set((existing?.rows ?? []).map((r) => r.name));
    let n = nextIdx;
    while (existingNames.has(`User_${n}`)) n += 1;
    const name = `User_${n}`;
    return {
      sectionKey: 'User',
      row: {
        index: nextIdx,
        name,
        type: 'Row',
        cells: {
          Value: createCell('Value', 0, { unit: 'NUM', formula: '0' }),
          Prompt: createCell('Prompt', '', { unit: 'STR' }),
        },
      },
    };
  }

  if (sectionName === 'Connection') {
    return {
      sectionKey: 'Connection',
      row: {
        index: nextIdx,
        name: `Row_${nextIdx}`,
        type: 'Connection',
        cells: {
          X: createCell('X', 0, { unit: 'IN', formula: 'Width*0.5' }),
          Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0.5' }),
          DirX: createCell('DirX', 0, { unit: 'NUM' }),
          DirY: createCell('DirY', 0, { unit: 'NUM' }),
          Type: createCell('Type', 0, { unit: 'NUM' }),
          AutoGen: createCell('AutoGen', 0, { unit: 'BOOL' }),
          Prompt: createCell('Prompt', '', { unit: 'STR' }),
        },
      },
    };
  }

  // Control
  return {
    sectionKey: 'Control',
    row: {
      index: nextIdx,
      name: `Row_${nextIdx}`,
      type: 'Control',
      cells: {
        X: createCell('X', 0, { unit: 'IN', formula: 'Width*0.5' }),
        Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0.5' }),
        XDyn: createCell('XDyn', 0, { unit: 'IN', formula: 'Controls.Row_1' }),
        YDyn: createCell('YDyn', 0, { unit: 'IN', formula: 'Controls.Y1' }),
        XCon: createCell('XCon', 0, { unit: 'NUM' }),
        YCon: createCell('YCon', 0, { unit: 'NUM' }),
        CanGlue: createCell('CanGlue', 0, { unit: 'BOOL' }),
        Tip: createCell('Tip', '', { unit: 'STR' }),
      },
    },
  };
}

function getDefaultEditDraft(resolved: ResolvedCell | undefined): string {
  if (!resolved) return '';
  const { cell } = resolved;
  if (cell.formula !== undefined && cell.formula !== '') {
    return cell.formula;
  }
  return cell.value;
}

function resolveAnyLayerCell(row: VRow, colName: string): ResolvedCell {
  const existing = row.cells[colName];
  if (existing) {
    const isInh = existing.formula?.trim().toLowerCase() === 'inh';
    return {
      cell: existing,
      origin: isInh ? 'default' : 'local',
      isLocal: !isInh,
      isInherited: isInh,
    };
  }
  return {
    cell: createCell(colName, '', { unit: colName === 'Name' ? 'STR' : 'NUM' }),
    origin: 'default',
    isLocal: false,
    isInherited: true,
  };
}

function getSingletonCellsForShape(
  doc: VDocument,
  shape: VShape,
  group: SingletonGroupDef,
): string[] {
  const list = [...group.cells];
  if (group.id === 'miscellaneous') {
    for (const key of Object.keys(shape.sheet.cells)) {
      if (!KNOWN_SHAPE_SINGLETON_CELLS.has(key)) {
        list.push(key);
      }
    }
  }
  // Ensure we don't duplicate
  const seen = new Set<string>();
  return list.filter((k) => {
    if (seen.has(k)) return false;
    seen.add(k);
    return resolveShapeCell(doc, shape, k) !== undefined || k in shape.sheet.cells;
  });
}

function getSingletonCellsForPage(
  page: VPage,
  groupId: string,
  baseCells: readonly string[],
): string[] {
  const list = [...baseCells];
  if (groupId === 'page-props') {
    for (const key of Object.keys(page.sheet.cells)) {
      if (!KNOWN_PAGE_SINGLETON_CELLS.has(key) && !(key in VISIO_FACTORY_PAGE_CELLS)) {
        list.push(key);
      }
    }
  }
  return list;
}

function getDocumentCells(doc: VDocument): string[] {
  const set = new Set<string>(Object.keys(VISIO_FACTORY_DOCUMENT_CELLS));
  for (const key of Object.keys(doc.documentSheet.cells)) {
    set.add(key);
  }
  return Array.from(set);
}

// ---------------------------------------------------------------------------
// Component
// ---------------------------------------------------------------------------

export function ShapeSheetWindow() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const updateShapeCell = useEditorStore((s) => s.updateShapeCell);
  const updatePageCell = useEditorStore((s) => s.updatePageCell);
  const addSectionRow = useEditorStore((s) => s.addSectionRow);
  const deleteSectionRow = useEditorStore((s) => s.deleteSectionRow);
  const addLayer = useEditorStore((s) => s.addLayer);
  const updateLayer = useEditorStore((s) => s.updateLayer);
  const deleteLayer = useEditorStore((s) => s.deleteLayer);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const page = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );

  const selectedShape = useMemo(() => {
    const firstId = selectedShapeIds[0];
    if (firstId === undefined || !page) return undefined;
    return findShapeRecursive(page.shapes, firstId);
  }, [page, selectedShapeIds]);

  // Layout & panel state
  const [height, setHeight] = useState<number>(DEFAULT_DRAWER_HEIGHT);
  const [isPoppedOut, setIsPoppedOut] = useState<boolean>(false);
  const [targetTab, setTargetTab] = useState<TargetKind>(() =>
    selectedShape ? 'shape' : 'page',
  );
  const [viewMode, setViewMode] = useState<ViewMode>('formulas');
  const [enabledSections, setEnabledSections] = useState<Set<SectionFilterId>>(
    () => new Set(DEFAULT_ENABLED_SECTIONS),
  );
  const [collapsedSections, setCollapsedSections] = useState<Set<string>>(() => new Set());
  const [showSectionFilter, setShowSectionFilter] = useState<boolean>(false);
  const [showAddRowMenu, setShowAddRowMenu] = useState<boolean>(false);

  // Active cell & Formula Bar state
  const [activeCellKey, setActiveCellKey] = useState<string | null>(null);
  const [formulaDraft, setFormulaDraft] = useState<string>('');
  const [isFormulaBarDirty, setIsFormulaBarDirty] = useState<boolean>(false);

  // Inline editing state (double-click in grid)
  const [inlineEditKey, setInlineEditKey] = useState<string | null>(null);
  const [inlineDraft, setInlineDraft] = useState<string>('');
  const skipInlineBlurRef = useRef<boolean>(false);

  const filterMenuRef = useRef<HTMLDivElement>(null);
  const addRowMenuRef = useRef<HTMLDivElement>(null);
  const formulaInputRef = useRef<HTMLInputElement>(null);
  const prevSelectedShapeIdRef = useRef<number | undefined>(selectedShape?.id);

  // Track shape selection changes cleanly
  useEffect(() => {
    const prevId = prevSelectedShapeIdRef.current;
    const nextId = selectedShape?.id;
    if (nextId !== prevId) {
      prevSelectedShapeIdRef.current = nextId;
      if (nextId !== undefined) {
        setTargetTab('shape');
      } else if (targetTab === 'shape') {
        setTargetTab('page');
      }
      setInlineEditKey(null);
      setActiveCellKey(null);
      setIsFormulaBarDirty(false);
    }
  }, [selectedShape?.id, targetTab]);

  // Effective target respects missing shape selection
  const effectiveTarget: TargetKind =
    targetTab === 'shape' && !selectedShape ? 'page' : targetTab;

  // Close popovers on outside click
  useEffect(() => {
    if (!showSectionFilter && !showAddRowMenu) return;
    const onMouseDown = (ev: MouseEvent) => {
      const node = ev.target as Node;
      if (showSectionFilter && filterMenuRef.current && !filterMenuRef.current.contains(node)) {
        setShowSectionFilter(false);
      }
      if (showAddRowMenu && addRowMenuRef.current && !addRowMenuRef.current.contains(node)) {
        setShowAddRowMenu(false);
      }
    };
    window.addEventListener('mousedown', onMouseDown);
    return () => window.removeEventListener('mousedown', onMouseDown);
  }, [showSectionFilter, showAddRowMenu]);

  // Resize drag handler (top border of docked drawer)
  const handleResizeStart = useCallback(
    (ev: React.MouseEvent<HTMLDivElement>) => {
      if (isPoppedOut) return;
      ev.preventDefault();
      const startY = ev.clientY;
      const startHeight = height;

      const onMouseMove = (moveEv: MouseEvent) => {
        const deltaY = startY - moveEv.clientY;
        const clamped = Math.min(MAX_DRAWER_HEIGHT, Math.max(MIN_DRAWER_HEIGHT, startHeight + deltaY));
        setHeight(clamped);
      };

      const onMouseUp = () => {
        window.removeEventListener('mousemove', onMouseMove);
        window.removeEventListener('mouseup', onMouseUp);
      };

      window.addEventListener('mousemove', onMouseMove);
      window.addEventListener('mouseup', onMouseUp);
    },
    [height, isPoppedOut],
  );

  // Build effective sections for the active shape (with Master inheritance merge)
  const effectiveShapeSections = useMemo(() => {
    if (!selectedShape) return {};
    return resolveEffectiveSections(doc, selectedShape);
  }, [doc, selectedShape]);

  // Build registry of all currently displayed cells so active cell selection stays synced
  const activeCellMap = useMemo(() => {
    const map = new Map<string, ActiveCellRef>();
    if (!page) return map;

    if (effectiveTarget === 'shape' && selectedShape) {
      for (const group of SHAPE_SINGLETON_GROUPS) {
        if (!enabledSections.has(group.id)) continue;
        const cellNames = getSingletonCellsForShape(doc, selectedShape, group);
        for (const cellName of cellNames) {
          const resolved = resolveShapeCell(doc, selectedShape, cellName);
          if (!resolved) continue;
          const key = `shape:s:${cellName}`;
          map.set(key, {
            key,
            target: 'shape',
            cellName,
            label: formatCellReference('shape', selectedShape, cellName),
            unit: resolved.cell.unit,
            formula: getDefaultEditDraft(resolved),
            value: resolved.cell.value,
            origin: resolved.origin,
            isLocal: resolved.isLocal,
            isInherited: resolved.isInherited,
            err: resolved.cell.err,
            readOnly: false,
          });
        }
      }

      for (const [sectionKey, eff] of Object.entries(effectiveShapeSections)) {
        const filterId = SECTION_NAME_TO_FILTER[eff.section.name];
        if (filterId && !enabledSections.has(filterId)) continue;
        const columns = getRowColumns(eff.section);
        eff.rows.forEach(({ row, origin: rowOrigin }, idx) => {
          const rowKey = getRowKey(eff.section, row, idx);
          for (const colName of columns) {
            const resolved =
              resolveShapeCell(doc, selectedShape, colName, sectionKey, rowKey) ??
              (row.cells[colName]
                ? {
                    cell: row.cells[colName],
                    origin: rowOrigin,
                    isLocal: rowOrigin === 'local',
                    isInherited: rowOrigin !== 'local',
                  }
                : undefined);
            const fallbackCell = resolved?.cell ?? createCell(colName, '');
            const key = `shape:sec:${sectionKey}:r:${String(rowKey)}:c:${colName}`;
            map.set(key, {
              key,
              target: 'shape',
              cellName: colName,
              label: formatCellReference('shape', selectedShape, colName, eff.section, row, idx + 1),
              sectionKey,
              sectionBaseName: eff.section.name,
              rowKey,
              rowIndex: row.index ?? idx + 1,
              unit: fallbackCell.unit,
              formula: resolved ? getDefaultEditDraft(resolved) : '',
              value: fallbackCell.value,
              origin: resolved?.origin ?? 'default',
              isLocal: resolved?.isLocal ?? false,
              isInherited: resolved?.isInherited ?? true,
              err: fallbackCell.err,
              readOnly: false,
            });
          }
        });
      }
    } else if (effectiveTarget === 'page') {
      for (const group of PAGE_SINGLETON_GROUPS) {
        const cellNames = getSingletonCellsForPage(page, group.id, group.cells);
        for (const cellName of cellNames) {
          const resolved = resolvePageCell(page, cellName);
          if (!resolved) continue;
          const key = `page:s:${cellName}`;
          map.set(key, {
            key,
            target: 'page',
            cellName,
            label: formatCellReference('page', undefined, cellName),
            unit: resolved.cell.unit,
            formula: getDefaultEditDraft(resolved),
            value: resolved.cell.value,
            origin: resolved.origin,
            isLocal: resolved.isLocal,
            isInherited: resolved.isInherited,
            err: resolved.cell.err,
            readOnly: false,
          });
        }
      }

      if (enabledSections.has('layer')) {
        const layerSection = page.sheet.sections.Layer;
        const layerCols = TABULAR_COLUMNS.Layer;
        layerSection?.rows.forEach((row, idx) => {
          const layerIdx = row.index ?? idx;
          for (const colName of layerCols) {
            const resolved = resolveAnyLayerCell(row, colName);
            const key = `page:layer:${layerIdx}:c:${colName}`;
            map.set(key, {
              key,
              target: 'page',
              cellName: colName,
              label: formatCellReference('page', undefined, colName, layerSection, row, layerIdx),
              sectionKey: 'Layer',
              sectionBaseName: 'Layer',
              rowKey: layerIdx,
              rowIndex: layerIdx,
              unit: resolved.cell.unit,
              formula: getDefaultEditDraft(resolved),
              value: resolved.cell.value,
              origin: resolved.origin,
              isLocal: resolved.isLocal,
              isInherited: resolved.isInherited,
              err: resolved.cell.err,
              readOnly: !isLayerCellKey(colName),
            });
          }
        });
      }
    } else {
      for (const cellName of getDocumentCells(doc)) {
        const resolved = resolveDocumentCell(doc, cellName);
        if (!resolved) continue;
        const key = `doc:s:${cellName}`;
        map.set(key, {
          key,
          target: 'document',
          cellName,
          label: formatCellReference('document', undefined, cellName),
          unit: resolved.cell.unit,
          formula: getDefaultEditDraft(resolved),
          value: resolved.cell.value,
          origin: resolved.origin,
          isLocal: resolved.isLocal,
          isInherited: resolved.isInherited,
          err: resolved.cell.err,
          readOnly: true,
        });
      }
    }

    return map;
  }, [doc, page, selectedShape, effectiveTarget, enabledSections, effectiveShapeSections]);

  // Active cell reference (defaults to first cell in view)
  const activeCell = useMemo<ActiveCellRef | undefined>(() => {
    if (activeCellKey && activeCellMap.has(activeCellKey)) {
      return activeCellMap.get(activeCellKey);
    }
    const first = activeCellMap.values().next();
    return first.done ? undefined : first.value;
  }, [activeCellKey, activeCellMap]);

  // Keep formula bar draft synced with active cell when not actively typing
  useEffect(() => {
    if (!isFormulaBarDirty) {
      setFormulaDraft(activeCell?.formula ?? '');
    }
  }, [activeCell?.key, activeCell?.formula, isFormulaBarDirty]);

  // Live evaluation preview for the active Formula Bar draft
  const livePreview = useMemo(() => {
    if (!activeCell || !page) return null;
    const expr = formulaDraft.trim();
    if (expr === '') return { text: '—', isError: false };
    const result = previewEvaluator.evaluateSingleFormula(
      expr,
      doc,
      page,
      effectiveTarget === 'shape' ? selectedShape : undefined,
    );
    return formatFormulaValue(result);
  }, [activeCell, formulaDraft, doc, page, effectiveTarget, selectedShape]);

  const draftIsGuarded = useMemo(
    () => isGuarded(isFormulaBarDirty ? formulaDraft : activeCell?.formula),
    [isFormulaBarDirty, formulaDraft, activeCell?.formula],
  );

  // Commit cell helper
  const commitCellEdit = useCallback(
    (cellRef: ActiveCellRef, nextText: string) => {
      if (!page || cellRef.readOnly) {
        if (cellRef.readOnly && cellRef.target === 'document') {
          setStatusMessage('DocumentSheet cells are read-only in this inspector view.');
        }
        return;
      }

      const trimmed = nextText.trim();

      if (cellRef.target === 'shape' && selectedShape) {
        updateShapeCell(selectedShape.id, cellRef.cellName, trimmed, {
          formula: trimmed,
          unit: cellRef.unit,
          sectionKey: cellRef.sectionKey,
          rowKey: cellRef.rowKey,
        });
        return;
      }

      if (cellRef.target === 'page') {
        if (cellRef.sectionBaseName === 'Layer' && typeof cellRef.rowKey === 'number') {
          if (isLayerCellKey(cellRef.cellName)) {
            updateLayer(cellRef.rowKey, { [cellRef.cellName]: trimmed });
          }
          return;
        }
        updatePageCell(page.id, cellRef.cellName, trimmed, trimmed);
      }
    },
    [page, selectedShape, updateShapeCell, updatePageCell, updateLayer, setStatusMessage],
  );

  const handleSelectCell = useCallback((cellRef: ActiveCellRef) => {
    setActiveCellKey(cellRef.key);
    setFormulaDraft(cellRef.formula);
    setIsFormulaBarDirty(false);
  }, []);

  const handleStartInlineEdit = useCallback((cellRef: ActiveCellRef) => {
    setActiveCellKey(cellRef.key);
    setFormulaDraft(cellRef.formula);
    setIsFormulaBarDirty(false);
    if (cellRef.readOnly) return;
    skipInlineBlurRef.current = false;
    setInlineEditKey(cellRef.key);
    setInlineDraft(cellRef.formula);
  }, []);

  const handleCommitInline = useCallback(
    (cellRef: ActiveCellRef) => {
      if (skipInlineBlurRef.current) {
        skipInlineBlurRef.current = false;
        return;
      }
      setInlineEditKey(null);
      if (inlineDraft !== cellRef.formula) {
        commitCellEdit(cellRef, inlineDraft);
      }
    },
    [inlineDraft, commitCellEdit],
  );

  const handleCancelInline = useCallback(() => {
    skipInlineBlurRef.current = true;
    setInlineEditKey(null);
    setInlineDraft('');
  }, []);

  const handleAcceptFormulaBar = useCallback(() => {
    if (!activeCell || activeCell.readOnly) return;
    commitCellEdit(activeCell, formulaDraft);
    setIsFormulaBarDirty(false);
  }, [activeCell, formulaDraft, commitCellEdit]);

  const handleCancelFormulaBar = useCallback(() => {
    setFormulaDraft(activeCell?.formula ?? '');
    setIsFormulaBarDirty(false);
    formulaInputRef.current?.blur();
  }, [activeCell]);

  // Collapse toggle
  const toggleSectionCollapsed = useCallback((sectionId: string) => {
    setCollapsedSections((prev) => {
      const next = new Set(prev);
      if (next.has(sectionId)) {
        next.delete(sectionId);
      } else {
        next.add(sectionId);
      }
      return next;
    });
  }, []);

  // Section filter helpers
  const toggleSectionFilter = useCallback((id: SectionFilterId) => {
    setEnabledSections((prev) => {
      const next = new Set(prev);
      if (next.has(id)) {
        next.delete(id);
      } else {
        next.add(id);
      }
      return next;
    });
  }, []);

  // Add Row handlers
  const handleAddShapeSectionRow = useCallback(
    (sectionName: AddableShapeSection) => {
      if (!selectedShape) return;
      const { sectionKey, row } = createNewShapeRow(selectedShape, sectionName);
      addSectionRow(selectedShape.id, sectionKey, row);
      const filterId = SECTION_NAME_TO_FILTER[sectionName];
      if (filterId && !enabledSections.has(filterId)) {
        setEnabledSections((prev) => new Set(prev).add(filterId));
      }
      setCollapsedSections((prev) => {
        if (!prev.has(`sec:${sectionKey}`)) return prev;
        const next = new Set(prev);
        next.delete(`sec:${sectionKey}`);
        return next;
      });
      setShowAddRowMenu(false);
    },
    [selectedShape, addSectionRow, enabledSections],
  );

  const handleAddLayerRow = useCallback(() => {
    const existingCount = page?.sheet.sections.Layer?.rows.length ?? 0;
    addLayer(`Layer-${existingCount + 1}`, '#2B579A');
    setEnabledSections((prev) => new Set(prev).add('layer'));
    setShowAddRowMenu(false);
  }, [page, addLayer]);

  const handleDeleteRow = useCallback(
    (sectionKey: string, sectionName: string, rowKey: string | number) => {
      if (effectiveTarget === 'shape' && selectedShape) {
        deleteSectionRow(selectedShape.id, sectionKey, rowKey);
      } else if (effectiveTarget === 'page' && sectionName === 'Layer' && typeof rowKey === 'number') {
        deleteLayer(rowKey);
      }
    },
    [effectiveTarget, selectedShape, deleteSectionRow, deleteLayer],
  );

  if (!page) return null;

  const shapeTabularEntries = Object.entries(effectiveShapeSections).filter(([, eff]) => {
    const filterId = SECTION_NAME_TO_FILTER[eff.section.name];
    return !filterId || enabledSections.has(filterId);
  });

  const renderCellContent = (cellRef: ActiveCellRef, resolved: ResolvedCell | undefined) => {
    const isActive = activeCell?.key === cellRef.key;
    const isInlineEditing = inlineEditKey === cellRef.key;
    const hasErr = Boolean(cellRef.err);
    const cellGuarded = isGuarded(resolved?.cell.formula);

    if (isInlineEditing) {
      return (
        <input
          type="text"
          autoFocus
          value={inlineDraft}
          onChange={(e) => setInlineDraft(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              handleCommitInline(cellRef);
            } else if (e.key === 'Escape') {
              e.preventDefault();
              handleCancelInline();
            }
          }}
          onBlur={() => handleCommitInline(cellRef)}
          className="h-full w-full border border-[#2B579A] bg-white px-1 py-0 font-mono text-[11px] text-black outline-none"
        />
      );
    }

    const colorClass = hasErr
      ? 'text-[#A4262C] font-semibold'
      : cellRef.isLocal
        ? 'text-[#0000FF]'
        : 'text-black';

    const bgClass = hasErr
      ? 'bg-[#FDE7E9]'
      : isActive
        ? 'bg-[#E1ECFA] ring-1 ring-inset ring-[#2B579A]'
        : 'bg-white hover:bg-[#F3F2F1]';

    return (
      <div
        role="gridcell"
        tabIndex={-1}
        title={getCellTooltip(resolved)}
        onClick={() => handleSelectCell(cellRef)}
        onDoubleClick={() => handleStartInlineEdit(cellRef)}
        className={`flex h-[20px] cursor-cell items-center justify-between gap-1 truncate px-1.5 font-mono text-[11px] select-none ${bgClass} ${colorClass}`}
      >
        <span className="truncate">{getCellDisplayText(resolved, viewMode)}</span>
        {cellGuarded && (
          <Lock className="h-2.5 w-2.5 shrink-0 text-[#B45309]" aria-label="GUARDED" />
        )}
      </div>
    );
  };

  const renderSectionBanner = (
    collapseId: string,
    title: string,
    subtitle?: string,
    onAddRow?: () => void,
    addRowLabel?: string,
  ) => {
    const isCollapsed = collapsedSections.has(collapseId);
    return (
      <div className="flex items-center justify-between border-y border-[#C8C6C4] bg-[#E1ECFA] px-2 py-0.5 text-[11px] font-semibold text-[#2B579A] select-none">
        <button
          type="button"
          onClick={() => toggleSectionCollapsed(collapseId)}
          className="flex items-center gap-1 text-left hover:text-[#1E447E]"
        >
          {isCollapsed ? (
            <ChevronRight className="h-3 w-3 shrink-0" />
          ) : (
            <ChevronDown className="h-3 w-3 shrink-0" />
          )}
          <span>{title}</span>
          {subtitle && (
            <span className="ml-1 font-normal text-[#605E5C]">({subtitle})</span>
          )}
        </button>
        {onAddRow && (
          <button
            type="button"
            onClick={onAddRow}
            className="flex items-center gap-0.5 rounded border border-[#B3D1F2] bg-white px-1.5 py-0 text-[10px] font-medium text-[#2B579A] hover:bg-[#F3F9FF]"
            title={addRowLabel ?? 'Add Row'}
          >
            <Plus className="h-2.5 w-2.5" />
            Row
          </button>
        )}
      </div>
    );
  };

  const containerClassName = isPoppedOut
    ? 'no-print fixed inset-6 z-50 flex flex-col border-2 border-[#2B579A] bg-white shadow-2xl'
    : 'no-print relative flex shrink-0 flex-col border-t-2 border-[#2B579A] bg-white';

  const panelContent = (
    <section
      className={containerClassName}
      style={isPoppedOut ? undefined : { height }}
      aria-label="Visio ShapeSheet Window"
    >
      {/* Drag-to-resize top handle (docked mode only) */}
      {!isPoppedOut && (
        <div
          onMouseDown={handleResizeStart}
          title="Drag to resize ShapeSheet"
          className="absolute -top-[3px] right-0 left-0 z-10 h-[6px] cursor-ns-resize transition-colors hover:bg-[#2B579A]/40"
        />
      )}

      {/* Toolbar Header */}
      <div className="flex h-8 shrink-0 items-center justify-between gap-2 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2">
        {/* Left: Target selector tabs */}
        <div className="flex min-w-0 items-center gap-1 overflow-x-auto">
          {selectedShape && (
            <button
              type="button"
              onClick={() => {
                setTargetTab('shape');
                setInlineEditKey(null);
                setIsFormulaBarDirty(false);
              }}
              className={`shrink-0 rounded-sm border px-2 py-0.5 text-[11px] font-semibold transition-colors ${
                effectiveTarget === 'shape'
                  ? 'border-[#2B579A] bg-white text-[#2B579A]'
                  : 'border-transparent bg-transparent text-[#323130] hover:bg-[#E1DFDD]'
              }`}
            >
              ShapeSheet: {selectedShape.name} (ID {selectedShape.id})
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              setTargetTab('page');
              setInlineEditKey(null);
              setIsFormulaBarDirty(false);
            }}
            className={`shrink-0 rounded-sm border px-2 py-0.5 text-[11px] font-semibold transition-colors ${
              effectiveTarget === 'page'
                ? 'border-[#2B579A] bg-white text-[#2B579A]'
                : 'border-transparent bg-transparent text-[#323130] hover:bg-[#E1DFDD]'
            }`}
          >
            PageSheet: {page.name}
          </button>
          <button
            type="button"
            onClick={() => {
              setTargetTab('document');
              setInlineEditKey(null);
              setIsFormulaBarDirty(false);
            }}
            className={`shrink-0 rounded-sm border px-2 py-0.5 text-[11px] font-semibold transition-colors ${
              effectiveTarget === 'document'
                ? 'border-[#2B579A] bg-white text-[#2B579A]'
                : 'border-transparent bg-transparent text-[#323130] hover:bg-[#E1DFDD]'
            }`}
          >
            DocumentSheet
          </button>
          {effectiveTarget === 'document' && (
            <span className="ml-1 rounded border border-[#D2D0CE] bg-[#FAF9F8] px-1.5 py-0 text-[10px] text-[#605E5C]">
              Read-only
            </span>
          )}
        </div>

        {/* Right: Controls */}
        <div className="flex shrink-0 items-center gap-1.5">
          {/* Legend chip */}
          <div className="hidden items-center gap-2 rounded border border-[#E1DFDD] bg-white px-2 py-0.5 text-[10px] sm:flex">
            <span className="font-mono font-semibold text-[#0000FF]">Local</span>
            <span className="text-[#C8C6C4]">|</span>
            <span className="font-mono font-semibold text-black">Inherited</span>
          </div>

          {/* Formulas / Values Toggle */}
          <div
            className="flex overflow-hidden rounded-sm border border-[#C8C6C4] bg-white"
            role="group"
            aria-label="View mode"
          >
            <button
              type="button"
              onClick={() => setViewMode('formulas')}
              className={`px-2 py-0.5 text-[11px] font-medium transition-colors ${
                viewMode === 'formulas'
                  ? 'bg-[#2B579A] text-white'
                  : 'text-[#323130] hover:bg-[#EDEBE9]'
              }`}
            >
              Formulas
            </button>
            <button
              type="button"
              onClick={() => setViewMode('values')}
              className={`border-l border-[#C8C6C4] px-2 py-0.5 text-[11px] font-medium transition-colors ${
                viewMode === 'values'
                  ? 'bg-[#2B579A] text-white'
                  : 'text-[#323130] hover:bg-[#EDEBE9]'
              }`}
            >
              Values
            </button>
          </div>

          {/* Sections Filter Popover */}
          <div className="relative" ref={filterMenuRef}>
            <button
              type="button"
              onClick={() => setShowSectionFilter((v) => !v)}
              className={`flex items-center gap-1 rounded-sm border px-2 py-0.5 text-[11px] font-medium ${
                showSectionFilter
                  ? 'border-[#2B579A] bg-[#E1ECFA] text-[#2B579A]'
                  : 'border-[#C8C6C4] bg-white text-[#323130] hover:bg-[#EDEBE9]'
              }`}
            >
              <Filter className="h-3 w-3" />
              Sections...
            </button>

            {showSectionFilter && (
              <div className="absolute right-0 z-40 mt-1 w-56 rounded-sm border border-[#C8C6C4] bg-white p-2 shadow-lg">
                <div className="mb-1.5 flex items-center justify-between border-b border-[#EDEBE9] pb-1">
                  <span className="text-[11px] font-semibold text-[#2B579A]">Visible Sections</span>
                  <div className="flex gap-1.5 text-[10px]">
                    <button
                      type="button"
                      onClick={() => setEnabledSections(new Set(SECTION_FILTERS.map((s) => s.id)))}
                      className="text-[#2B579A] hover:underline"
                    >
                      All
                    </button>
                    <span className="text-[#C8C6C4]">/</span>
                    <button
                      type="button"
                      onClick={() => setEnabledSections(new Set())}
                      className="text-[#605E5C] hover:underline"
                    >
                      None
                    </button>
                  </div>
                </div>
                <div className="max-h-60 space-y-0.5 overflow-y-auto pr-0.5">
                  {SECTION_FILTERS.map((sec) => {
                    const checked = enabledSections.has(sec.id);
                    return (
                      <label
                        key={sec.id}
                        className="flex cursor-pointer items-center gap-2 rounded px-1 py-0.5 text-[11px] text-[#323130] hover:bg-[#F3F2F1]"
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSectionFilter(sec.id)}
                          className="h-3 w-3 accent-[#2B579A]"
                        />
                        <span className="flex-1 truncate">{sec.label}</span>
                        {sec.scope === 'page' && (
                          <span className="text-[9px] text-[#8A8886]">Page</span>
                        )}
                      </label>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {/* + Row Action */}
          <div className="relative" ref={addRowMenuRef}>
            {effectiveTarget === 'shape' && selectedShape ? (
              <>
                <button
                  type="button"
                  onClick={() => setShowAddRowMenu((v) => !v)}
                  className="flex items-center gap-1 rounded-sm border border-[#C8C6C4] bg-white px-2 py-0.5 text-[11px] font-medium text-[#2B579A] hover:bg-[#E1ECFA]"
                >
                  <Plus className="h-3 w-3" />
                  Row
                </button>
                {showAddRowMenu && (
                  <div className="absolute right-0 z-40 mt-1 w-48 rounded-sm border border-[#C8C6C4] bg-white py-1 shadow-lg">
                    {ADDABLE_SHAPE_SECTIONS.map((opt) => (
                      <button
                        key={opt.section}
                        type="button"
                        onClick={() => handleAddShapeSectionRow(opt.section)}
                        className="flex w-full items-center gap-2 px-2.5 py-1 text-left text-[11px] text-[#323130] hover:bg-[#E1ECFA] hover:text-[#2B579A]"
                      >
                        <Plus className="h-3 w-3 text-[#2B579A]" />
                        {opt.label}
                      </button>
                    ))}
                  </div>
                )}
              </>
            ) : effectiveTarget === 'page' ? (
              <button
                type="button"
                onClick={handleAddLayerRow}
                className="flex items-center gap-1 rounded-sm border border-[#C8C6C4] bg-white px-2 py-0.5 text-[11px] font-medium text-[#2B579A] hover:bg-[#E1ECFA]"
                title="Add Layer row to PageSheet"
              >
                <Plus className="h-3 w-3" />
                Row
              </button>
            ) : (
              <button
                type="button"
                disabled
                className="flex cursor-not-allowed items-center gap-1 rounded-sm border border-[#E1DFDD] bg-[#FAF9F8] px-2 py-0.5 text-[11px] text-[#A19F9D]"
                title="DocumentSheet has no tabular row additions"
              >
                <Plus className="h-3 w-3" />
                Row
              </button>
            )}
          </div>

          {/* Pop-out / Expand toggle */}
          <button
            type="button"
            onClick={() => setIsPoppedOut((v) => !v)}
            className="rounded-sm p-1 text-[#323130] hover:bg-[#E1DFDD]"
            title={isPoppedOut ? 'Dock ShapeSheet to bottom' : 'Pop out / Expand ShapeSheet'}
            aria-label={isPoppedOut ? 'Dock ShapeSheet' : 'Expand ShapeSheet'}
          >
            {isPoppedOut ? (
              <Minimize2 className="h-3.5 w-3.5" />
            ) : (
              <Maximize2 className="h-3.5 w-3.5" />
            )}
          </button>

          {/* Close */}
          <button
            type="button"
            onClick={() => toggleViewOption('showShapeSheet')}
            className="rounded-sm p-1 text-[#323130] hover:bg-[#E81123] hover:text-white"
            title="Close ShapeSheet"
            aria-label="Close ShapeSheet"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>

      {/* Visio Formula Bar (fx) */}
      <div className="flex h-7 shrink-0 items-center gap-1.5 border-b border-[#D2D0CE] bg-[#FAF9F8] px-2">
        {/* Active Cell Reference */}
        <div
          className="flex h-5 max-w-[230px] min-w-[130px] items-center truncate rounded-sm border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] font-semibold text-[#2B579A]"
          title={activeCell?.label ?? 'No cell selected'}
        >
          {activeCell?.label ?? '—'}
        </div>

        {/* Origin pill */}
        {activeCell && (
          <span
            className={`shrink-0 rounded-sm border px-1.5 py-0 text-[10px] font-medium ${getOriginBadgeClass(
              activeCell.origin,
            )}`}
          >
            {activeCell.origin === 'local'
              ? 'Local'
              : activeCell.origin === 'master'
                ? 'Master'
                : activeCell.origin === 'style'
                  ? 'Style'
                  : 'Default'}
          </span>
        )}

        {/* GUARD() indicator */}
        {draftIsGuarded && (
          <span
            className="flex shrink-0 items-center gap-0.5 rounded-sm border border-[#F59E0B] bg-[#FEF3C7] px-1.5 py-0 font-mono text-[10px] font-semibold text-[#92400E]"
            title="This formula is protected with GUARD()"
          >
            <Lock className="h-2.5 w-2.5" />
            GUARD()
          </span>
        )}

        {/* Cancel / Accept buttons */}
        <div className="flex shrink-0 items-center gap-0.5">
          <button
            type="button"
            disabled={!activeCell || activeCell.readOnly || !isFormulaBarDirty}
            onClick={handleCancelFormulaBar}
            className="flex h-5 w-5 items-center justify-center rounded-sm border border-transparent text-[#A4262C] hover:border-[#C8C6C4] hover:bg-[#FDE7E9] disabled:cursor-not-allowed disabled:text-[#C8C6C4] disabled:hover:border-transparent disabled:hover:bg-transparent"
            title="Cancel edit (Escape)"
            aria-label="Cancel formula edit"
          >
            <X className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            disabled={!activeCell || activeCell.readOnly}
            onClick={handleAcceptFormulaBar}
            className="flex h-5 w-5 items-center justify-center rounded-sm border border-transparent text-[#107C10] hover:border-[#C8C6C4] hover:bg-[#DFF6DD] disabled:cursor-not-allowed disabled:text-[#C8C6C4] disabled:hover:border-transparent disabled:hover:bg-transparent"
            title="Accept formula (Enter)"
            aria-label="Accept formula edit"
          >
            <Check className="h-3.5 w-3.5" />
          </button>
        </div>

        {/* fx label */}
        <span className="shrink-0 font-serif text-[12px] font-semibold italic text-[#2B579A] select-none">
          fx
        </span>

        {/* Formula input */}
        <input
          ref={formulaInputRef}
          type="text"
          disabled={!activeCell || activeCell.readOnly}
          value={formulaDraft}
          onChange={(e) => {
            setFormulaDraft(e.target.value);
            setIsFormulaBarDirty(true);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              handleAcceptFormulaBar();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              handleCancelFormulaBar();
            }
          }}
          placeholder={
            activeCell?.readOnly
              ? 'Read-only cell'
              : 'Enter formula (e.g. Width*0.5, GUARD(2 in), RGB(43,87,154))'
          }
          className={`h-5 min-w-0 flex-1 rounded-sm border px-1.5 font-mono text-[11px] outline-none disabled:bg-[#F3F2F1] disabled:text-[#605E5C] ${
            livePreview?.isError
              ? 'border-[#A4262C] bg-[#FFF8F8] text-[#A4262C]'
              : 'border-[#C8C6C4] bg-white text-black focus:border-[#2B579A]'
          }`}
        />

        {/* Live Evaluation Preview */}
        {livePreview && (
          <div
            className={`flex h-5 max-w-[190px] shrink-0 items-center truncate rounded-sm border px-1.5 font-mono text-[11px] ${
              livePreview.isError
                ? 'border-[#A4262C] bg-[#FDE7E9] font-semibold text-[#A4262C]'
                : 'border-[#D2D0CE] bg-[#F3F2F1] text-[#323130]'
            }`}
            title={
              livePreview.isError
                ? `Formula evaluation error: ${livePreview.text}`
                : `Live preview: ${livePreview.text}`
            }
          >
            {livePreview.isError ? livePreview.text : `= ${livePreview.text}`}
          </div>
        )}
      </div>

      {/* Spreadsheet Grid Body */}
      <div className="flex-1 overflow-auto bg-white">
        {effectiveTarget === 'shape' && selectedShape && (
          <div className="min-w-max pb-4">
            {/* Singleton Sections */}
            {SHAPE_SINGLETON_GROUPS.map((group) => {
              if (!enabledSections.has(group.id)) return null;
              const cellNames = getSingletonCellsForShape(doc, selectedShape, group);
              if (cellNames.length === 0) return null;
              const collapseId = `sg:${group.id}`;
              const isCollapsed = collapsedSections.has(collapseId);

              return (
                <div key={group.id} className="mb-1">
                  {renderSectionBanner(collapseId, group.title, `${cellNames.length} cells`)}
                  {!isCollapsed && (
                    <table className="w-full border-collapse text-left font-mono text-[11px]">
                      <thead>
                        <tr className="bg-[#F3F2F1]">
                          {cellNames.map((cellName) => (
                            <th
                              key={cellName}
                              className="min-w-[88px] border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]"
                            >
                              {cellName}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        <tr>
                          {cellNames.map((cellName) => {
                            const resolved = resolveShapeCell(doc, selectedShape, cellName);
                            const key = `shape:s:${cellName}`;
                            const cellRef = activeCellMap.get(key);
                            return (
                              <td
                                key={cellName}
                                className="min-w-[88px] max-w-[180px] border border-[#D2D0CE] p-0"
                              >
                                {cellRef ? renderCellContent(cellRef, resolved) : null}
                              </td>
                            );
                          })}
                        </tr>
                      </tbody>
                    </table>
                  )}
                </div>
              );
            })}

            {/* Tabular Sections */}
            {shapeTabularEntries.map(([sectionKey, eff]) => {
              const collapseId = `sec:${sectionKey}`;
              const isCollapsed = collapsedSections.has(collapseId);
              const columns = getRowColumns(eff.section);
              const displayName =
                eff.section.name === 'Geometry'
                  ? `Geometry ${(eff.section.index ?? 0) + 1}`
                  : eff.section.name;
              const addableName: AddableShapeSection | undefined =
                eff.section.name === 'Property' ||
                eff.section.name === 'User' ||
                eff.section.name === 'Connection' ||
                eff.section.name === 'Control' ||
                eff.section.name === 'Geometry'
                  ? eff.section.name
                  : undefined;

              return (
                <div key={sectionKey} className="mb-1">
                  {renderSectionBanner(
                    collapseId,
                    displayName,
                    `${eff.rows.length} row${eff.rows.length === 1 ? '' : 's'}`,
                    addableName ? () => handleAddShapeSectionRow(addableName) : undefined,
                    `Add row to ${displayName}`,
                  )}
                  {!isCollapsed && (
                    <table className="w-full border-collapse text-left font-mono text-[11px]">
                      <thead>
                        <tr className="bg-[#F3F2F1]">
                          <th className="w-28 border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]">
                            Row
                          </th>
                          {columns.map((col) => (
                            <th
                              key={col}
                              className="min-w-[92px] border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]"
                            >
                              {col}
                            </th>
                          ))}
                          <th className="w-8 border border-[#D2D0CE] px-1 py-0.5 text-center font-semibold text-[#605E5C]">
                            Del
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {eff.rows.length === 0 ? (
                          <tr>
                            <td
                              colSpan={columns.length + 2}
                              className="border border-[#EDEBE9] px-2 py-1 text-center text-[11px] italic text-[#8A8886]"
                            >
                              No rows in {displayName}.
                            </td>
                          </tr>
                        ) : (
                          eff.rows.map(({ row, origin: rowOrigin }, idx) => {
                            const rowKey = getRowKey(eff.section, row, idx);
                            const rowHeaderLabel =
                              row.name ?? row.type ?? `${eff.section.name}.${row.index ?? idx + 1}`;
                            return (
                              <tr key={`${sectionKey}-${String(rowKey)}-${idx}`}>
                                <td
                                  className={`border border-[#D2D0CE] bg-[#F3F2F1] px-1.5 py-0.5 font-semibold ${
                                    rowOrigin === 'local' ? 'text-[#2B579A]' : 'text-[#323130]'
                                  }`}
                                  title={
                                    row.type
                                      ? `${rowHeaderLabel} (${row.type}) — ${rowOrigin}`
                                      : `${rowHeaderLabel} — ${rowOrigin}`
                                  }
                                >
                                  <div className="flex items-center justify-between gap-1 truncate">
                                    <span className="truncate">{rowHeaderLabel}</span>
                                    {row.type && row.type !== 'Row' && row.name && (
                                      <span className="text-[9px] font-normal text-[#605E5C]">
                                        {row.type}
                                      </span>
                                    )}
                                  </div>
                                </td>
                                {columns.map((colName) => {
                                  const resolved =
                                    resolveShapeCell(doc, selectedShape, colName, sectionKey, rowKey) ??
                                    (row.cells[colName]
                                      ? {
                                          cell: row.cells[colName],
                                          origin: rowOrigin,
                                          isLocal: rowOrigin === 'local',
                                          isInherited: rowOrigin !== 'local',
                                        }
                                      : undefined);
                                  const key = `shape:sec:${sectionKey}:r:${String(rowKey)}:c:${colName}`;
                                  const cellRef = activeCellMap.get(key);
                                  return (
                                    <td
                                      key={colName}
                                      className="min-w-[92px] max-w-[200px] border border-[#D2D0CE] p-0"
                                    >
                                      {cellRef ? renderCellContent(cellRef, resolved) : null}
                                    </td>
                                  );
                                })}
                                <td className="border border-[#D2D0CE] bg-[#FAF9F8] p-0 text-center">
                                  <button
                                    type="button"
                                    onClick={() =>
                                      handleDeleteRow(sectionKey, eff.section.name, rowKey)
                                    }
                                    className="inline-flex h-[20px] w-full items-center justify-center text-[#8A8886] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                                    title={`Delete row ${rowHeaderLabel}`}
                                    aria-label={`Delete row ${rowHeaderLabel}`}
                                  >
                                    <Trash2 className="h-3 w-3" />
                                  </button>
                                </td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  )}
                </div>
              );
            })}

            {/* Empty state when all sections filtered out */}
            {SHAPE_SINGLETON_GROUPS.every((g) => !enabledSections.has(g.id)) &&
              shapeTabularEntries.length === 0 && (
                <div className="p-6 text-center text-[12px] text-[#605E5C]">
                  No sections selected. Use <strong>Sections...</strong> to choose ShapeSheet sections.
                </div>
              )}
          </div>
        )}

        {effectiveTarget === 'page' && (
          <div className="min-w-max pb-4">
            {PAGE_SINGLETON_GROUPS.map((group) => {
              const cellNames = getSingletonCellsForPage(page, group.id, group.cells);
              const collapseId = `pg:${group.id}`;
              const isCollapsed = collapsedSections.has(collapseId);
              return (
                <div key={group.id} className="mb-1">
                  {renderSectionBanner(collapseId, group.title, `${cellNames.length} cells`)}
                  {!isCollapsed && (
                    <table className="w-full border-collapse text-left font-mono text-[11px]">
                      <thead>
                        <tr className="bg-[#F3F2F1]">
                          {cellNames.map((cellName) => (
                            <th
                              key={cellName}
                              className="min-w-[96px] border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]"
                            >
                              {cellName}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        <tr>
                          {cellNames.map((cellName) => {
                            const resolved = resolvePageCell(page, cellName);
                            const key = `page:s:${cellName}`;
                            const cellRef = activeCellMap.get(key);
                            return (
                              <td
                                key={cellName}
                                className="min-w-[96px] max-w-[180px] border border-[#D2D0CE] p-0"
                              >
                                {cellRef ? renderCellContent(cellRef, resolved) : null}
                              </td>
                            );
                          })}
                        </tr>
                      </tbody>
                    </table>
                  )}
                </div>
              );
            })}

            {/* Layer Tabular Section */}
            {enabledSections.has('layer') && (() => {
              const layerRows = page.sheet.sections.Layer?.rows ?? [];
              const layerCols = TABULAR_COLUMNS.Layer;
              const isCollapsed = collapsedSections.has('pg:layer');
              return (
                <div className="mb-1">
                  {renderSectionBanner(
                    'pg:layer',
                    'Layers',
                    `${layerRows.length} row${layerRows.length === 1 ? '' : 's'}`,
                    handleAddLayerRow,
                    'Add Layer',
                  )}
                  {!isCollapsed && (
                    <table className="w-full border-collapse text-left font-mono text-[11px]">
                      <thead>
                        <tr className="bg-[#F3F2F1]">
                          <th className="w-20 border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]">
                            Layer #
                          </th>
                          {layerCols.map((col) => (
                            <th
                              key={col}
                              className="min-w-[84px] border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]"
                            >
                              {col}
                            </th>
                          ))}
                          <th className="w-8 border border-[#D2D0CE] px-1 py-0.5 text-center font-semibold text-[#605E5C]">
                            Del
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {layerRows.length === 0 ? (
                          <tr>
                            <td
                              colSpan={layerCols.length + 2}
                              className="border border-[#EDEBE9] px-2 py-1 text-center text-[11px] italic text-[#8A8886]"
                            >
                              No layers defined on this page. Click + Row to add one.
                            </td>
                          </tr>
                        ) : (
                          layerRows.map((row, idx) => {
                            const layerIdx = row.index ?? idx;
                            return (
                              <tr key={`layer-${layerIdx}`}>
                                <td className="border border-[#D2D0CE] bg-[#F3F2F1] px-1.5 py-0.5 font-semibold text-[#2B579A]">
                                  {layerIdx}
                                </td>
                                {layerCols.map((colName) => {
                                  const resolved = resolveAnyLayerCell(row, colName);
                                  const key = `page:layer:${layerIdx}:c:${colName}`;
                                  const cellRef = activeCellMap.get(key);
                                  return (
                                    <td
                                      key={colName}
                                      className="min-w-[84px] max-w-[160px] border border-[#D2D0CE] p-0"
                                    >
                                      {cellRef ? renderCellContent(cellRef, resolved) : null}
                                    </td>
                                  );
                                })}
                                <td className="border border-[#D2D0CE] bg-[#FAF9F8] p-0 text-center">
                                  <button
                                    type="button"
                                    onClick={() => handleDeleteRow('Layer', 'Layer', layerIdx)}
                                    className="inline-flex h-[20px] w-full items-center justify-center text-[#8A8886] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                                    title={`Delete layer ${row.cells.Name?.value || layerIdx}`}
                                    aria-label={`Delete layer ${row.cells.Name?.value || layerIdx}`}
                                  >
                                    <Trash2 className="h-3 w-3" />
                                  </button>
                                </td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  )}
                </div>
              );
            })()}
          </div>
        )}

        {effectiveTarget === 'document' && (
          <div className="min-w-max pb-4">
            {renderSectionBanner('doc:props', 'Document Properties', 'read-only')}
            {!collapsedSections.has('doc:props') && (
              <table className="w-full border-collapse text-left font-mono text-[11px]">
                <thead>
                  <tr className="bg-[#F3F2F1]">
                    {getDocumentCells(doc).map((cellName) => (
                      <th
                        key={cellName}
                        className="min-w-[100px] border border-[#D2D0CE] px-1.5 py-0.5 font-semibold text-[#323130]"
                      >
                        {cellName}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    {getDocumentCells(doc).map((cellName) => {
                      const resolved = resolveDocumentCell(doc, cellName);
                      const key = `doc:s:${cellName}`;
                      const cellRef = activeCellMap.get(key);
                      return (
                        <td
                          key={cellName}
                          className="min-w-[100px] max-w-[180px] border border-[#D2D0CE] p-0"
                        >
                          {cellRef ? renderCellContent(cellRef, resolved) : null}
                        </td>
                      );
                    })}
                  </tr>
                </tbody>
              </table>
            )}
          </div>
        )}
      </div>
    </section>
  );

  if (isPoppedOut) {
    return (
      <>
        <div
          className="no-print fixed inset-0 z-40 bg-black/25"
          onClick={() => setIsPoppedOut(false)}
          aria-hidden="true"
        />
        {panelContent}
      </>
    );
  }

  return panelContent;
}
