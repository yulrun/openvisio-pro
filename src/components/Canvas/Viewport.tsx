import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type DragEvent,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react';
import {
  ClipboardPaste,
  Copy,
  CopyPlus,
  Database,
  FileSpreadsheet,
  FlipHorizontal2,
  FlipVertical2,
  Group,
  Layers,
  Lock,
  Paintbrush,
  RotateCcw,
  RotateCw,
  Scissors,
  SlidersHorizontal,
  Table2,
  Trash2,
  Ungroup,
} from 'lucide-react';
import {
  getDimensionKind,
  isDimensionShape,
  readDimensionOffset,
} from '@/core/document/dimensions';
import {
  createCell,
  createConnectorShape,
  createShape,
  getNextShapeId,
} from '@/core/document/factory';
import { computePrintTiles } from '@/core/formats/print/tiling';
import {
  snapPoint,
  type ConnectionPointInPage,
  type DynamicGuide,
  type GlueTarget,
  type GuideLine,
} from '@/core/geometry/snapGlue';
import { SpatialIndex } from '@/core/geometry/spatialIndex';
import {
  applyMatrix,
  findShapeChain,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
  pageToShapeLocal,
  type Point2D,
  type Rect2D,
} from '@/core/geometry/transforms';
import {
  adjustOrthogonalSegment,
  buildRoutedConnectorSvgPath,
  routeConnector,
  type RouteStyle,
} from '@/core/routing/connectorRouter';
import { resolveEffectiveSections, resolveShapeCell } from '@/core/shapesheet/inheritance';
import {
  collectShapeActionGroups,
  type ShapeActionGroup,
} from '@/core/shapesheet/shapeActions';
import { detectPageRulerSpec } from '@/core/units/drawingScale';
import {
  computeDynamicGrid,
  SCREEN_DPI,
  screenToVisio,
  visioToScreen,
} from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VRow, VSection, VShape } from '@/types/visio';
import {
  ContextMenu,
  type ContextMenuItem,
} from '@/components/Canvas/ContextMenu';
import {
  InlineTextEditor,
  SelectionOverlay,
  type ResizeHandleId,
} from '@/components/Canvas/SelectionOverlay';
import {
  computeConnectorTextAnchor,
  computePageConnectorRoutes,
  getConnectorEndpoints,
  getInheritedShapeConnectionPointsInPage,
  getResolvedNumber,
  getShapeLayerState,
  getShapeRouteStyle,
  isConnectorShape,
  ShapeRenderer,
} from '@/components/Canvas/ShapeRenderer';

const PASTEBOARD_PAD = 40;
const SUPPORTED_DROP_EXT = new Set([
  '.vsdx',
  '.vssx',
  '.vstx',
  '.vsdm',
  '.vssm',
  '.vstm',
  '.vsd',
  '.vss',
  '.vst',
]);
const EMPTY_GUIDES: GuideLine[] = [];

type InteractionState =
  | {
      kind: 'pan';
      startClientX: number;
      startClientY: number;
      startScrollLeft: number;
      startScrollTop: number;
    }
  | {
      kind: 'move';
      mergeKey: string;
      startVisio: Point2D;
      startClientX: number;
      startClientY: number;
      originPin: Point2D;
      lastDx: number;
      lastDy: number;
      moved: boolean;
      ctrlDrag: boolean;
      primaryId: number;
      excludeIds: Set<number>;
    }
  | {
      kind: 'resize';
      mergeKey: string;
      shapeId: number;
      handle: ResizeHandleId;
      startVisio: Point2D;
      origPinX: number;
      origPinY: number;
      origW: number;
      origH: number;
      origAngle: number;
      startedTx: boolean;
    }
  | {
      kind: 'rotate';
      mergeKey: string;
      shapeId: number;
      center: Point2D;
      startedTx: boolean;
    }
  | {
      kind: 'connectorEndpoint';
      mergeKey: string;
      shapeId: number;
      endpoint: 'begin' | 'end';
      startedTx: boolean;
    }
  | {
      kind: 'connectorSegment';
      mergeKey: string;
      shapeId: number;
      segmentIndex: number;
      orientation: 'horizontal' | 'vertical';
      startWaypoints: Point2D[];
      startedTx: boolean;
    }
  | {
      kind: 'control';
      mergeKey: string;
      shapeId: number;
      rowKey: string | number;
      startedTx: boolean;
    }
  | {
      kind: 'textPin';
      mergeKey: string;
      shapeId: number;
      startClient: Point2D;
      dragOffsetLocal: Point2D;
      controlRowKey?: string | number;
      startedTx: boolean;
    }
  | {
      kind: 'moveConnectionPoint';
      mergeKey: string;
      shapeId: number;
      rowKey: string | number;
      rowIndex: number;
      rowName?: string;
      startedTx: boolean;
    }
  | {
      kind: 'marquee';
      startVisio: Point2D;
      additive: boolean;
    }
  | {
      kind: 'drawConnector';
      begin: Point2D;
      beginGlue: GlueTarget | null;
      current: Point2D;
      currentGlue: GlueTarget | null;
    }
  | {
      kind: 'drawShape';
      tool: 'rectangle' | 'ellipse' | 'line' | 'arc' | 'text';
      start: Point2D;
      current: Point2D;
      startGlue?: GlueTarget | null;
      currentGlue?: GlueTarget | null;
    }
  | {
      kind: 'drawFreeform';
      points: Point2D[];
    }
  | {
      kind: 'guideNew';
      orientation: 'horizontal' | 'vertical';
      position: number;
    }
  | {
      kind: 'guideMove';
      guideId: number;
      orientation: 'horizontal' | 'vertical';
      position: number;
    };

interface RulerMetrics {
  originScreenX: number;
  originScreenY: number;
  width: number;
  height: number;
}

function chooseNiceStep(pxPerUnit: number): number {
  const candidates = [0.1, 0.25, 0.5, 1, 2, 5, 10, 20, 25, 50, 100, 250, 500];
  for (const step of candidates) {
    if (step * pxPerUnit >= 46) return step;
  }
  return 1000;
}

function isEditableElement(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName;
  return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || target.isContentEditable;
}

function hasMasterPayload(dt: DataTransfer): boolean {
  return Array.from(dt.types).includes('application/x-openvisio-master');
}

function hasFilePayload(dt: DataTransfer): boolean {
  return Array.from(dt.types).includes('Files');
}

function groupContainsId(group: VShape, ids: ReadonlySet<number>): boolean {
  if (ids.has(group.id)) return true;
  for (const child of group.shapes) {
    if (groupContainsId(child, ids)) return true;
  }
  return false;
}

function snapConnectionPointLocal(
  chain: readonly VShape[],
  visioPt: Point2D,
  allShapes: readonly VShape[],
  gridSpacing: number,
  doc: VDocument,
  threshold = 0.12,
): Point2D | null {
  const target = chain[chain.length - 1];
  const params = getShapeTransformParams(target, doc);
  const gridSnapped = snapPoint(visioPt, allShapes, {
    snapGrid: true,
    gridSpacing,
    snapGuides: false,
    snapConnectionPoints: false,
    snapAlignmentBox: false,
    snapDynamicGuides: false,
    threshold,
  });
  const localRaw = pageToShapeLocal(visioPt, chain, doc);
  const localGrid = pageToShapeLocal(gridSnapped.point, chain, doc);
  if (!localRaw || !localGrid) return null;

  let outX = localGrid.x;
  let outY = localGrid.y;

  const xCandidates = [0, params.width * 0.5, params.width];
  let bestDx = threshold;
  for (const cx of xCandidates) {
    const d = Math.abs(localRaw.x - cx);
    if (d <= bestDx) {
      bestDx = d;
      outX = cx;
    }
  }

  const yCandidates = [0, params.height * 0.5, params.height];
  let bestDy = threshold;
  for (const cy of yCandidates) {
    const d = Math.abs(localRaw.y - cy);
    if (d <= bestDy) {
      bestDy = d;
      outY = cy;
    }
  }

  return {
    x: Number(outX.toFixed(4)),
    y: Number(outY.toFixed(4)),
  };
}

function findInheritedConnectionGlueTarget(
  doc: ReturnType<typeof useEditorStore.getState>['doc'],
  point: Point2D,
  shapes: readonly VShape[],
  threshold: number,
  excludeShapeIds?: ReadonlySet<number>,
): GlueTarget | null {
  let bestDist = threshold;
  let bestTarget: GlueTarget | null = null;

  const visit = (list: readonly VShape[], ancestors: readonly VShape[]): void => {
    for (const shape of list) {
      if (shape.type === 'Guide' || excludeShapeIds?.has(shape.id)) continue;
      const chain = ancestors.length === 0 ? [shape] : [...ancestors, shape];
      const cps = getInheritedShapeConnectionPointsInPage(doc, chain);
      for (const cp of cps) {
        const dist = Math.hypot(cp.point.x - point.x, cp.point.y - point.y);
        if (dist <= bestDist) {
          bestDist = dist;
          bestTarget = {
            shapeId: shape.id,
            toPart: cp.toPart,
            toCell: cp.cellName,
            point: cp.point,
            kind: 'connectionPoint',
          };
        }
      }
      if (shape.shapes.length > 0) {
        visit(shape.shapes, chain);
      }
    }
  };

  visit(shapes, []);
  return bestTarget;
}

function rectsIntersect(a: Rect2D, b: Rect2D): boolean {
  const aMinX = Math.min(a.x, a.x + a.width);
  const aMaxX = Math.max(a.x, a.x + a.width);
  const aMinY = Math.min(a.y, a.y + a.height);
  const aMaxY = Math.max(a.y, a.y + a.height);
  const bMinX = Math.min(b.x, b.x + b.width);
  const bMaxX = Math.max(b.x, b.x + b.width);
  const bMinY = Math.min(b.y, b.y + b.height);
  const bMaxY = Math.max(b.y, b.y + b.height);
  return aMinX <= bMaxX && aMaxX >= bMinX && aMinY <= bMaxY && aMaxY >= bMinY;
}

function getPrimaryGeometrySection(doc: VDocument, shape: VShape): VSection | undefined {
  const effSections = resolveEffectiveSections(doc, shape);
  return (
    effSections['Geometry:0']?.section ??
    effSections.Geometry0?.section ??
    Object.values(effSections).find(
      (entry) =>
        entry.section.name === 'Geometry' &&
        (entry.section.index === 0 || entry.section.index === undefined),
    )?.section
  );
}

function isShapeHollow(doc: VDocument, shape: VShape): boolean {
  if (
    isConnectorShape(shape) ||
    isDimensionShape(shape) ||
    shape.type === 'Foreign' ||
    Boolean(shape.foreignData)
  ) {
    return false;
  }
  const fillPattern = getResolvedNumber(doc, shape, 'FillPattern', 1);
  if (fillPattern === 0) return true;

  const rawTrans = getResolvedNumber(doc, shape, 'FillForegndTrans', 0);
  const normTrans = rawTrans > 1 ? rawTrans / 100 : rawTrans;
  if (normTrans >= 0.99) return true;

  const geom0 = getPrimaryGeometrySection(doc, shape);
  if (geom0) {
    const noFillCell = geom0.cells.NoFill;
    if (noFillCell) {
      const noFillNum =
        typeof noFillCell.numericValue === 'number' && Number.isFinite(noFillCell.numericValue)
          ? noFillCell.numericValue
          : Number(noFillCell.value);
      if (noFillNum === 1 || noFillCell.value.trim().toLowerCase() === 'true') {
        return true;
      }
    }
  }
  return false;
}

function distPointToSegment(pt: Point2D, a: Point2D, b: Point2D): number {
  const abx = b.x - a.x;
  const aby = b.y - a.y;
  const lenSq = abx * abx + aby * aby;
  if (lenSq <= 1e-12) {
    return Math.hypot(pt.x - a.x, pt.y - a.y);
  }
  const t = Math.max(0, Math.min(1, ((pt.x - a.x) * abx + (pt.y - a.y) * aby) / lenSq));
  return Math.hypot(pt.x - (a.x + t * abx), pt.y - (a.y + t * aby));
}

function isPointNearShapeBorder(
  visioPt: Point2D,
  chain: readonly VShape[],
  doc: VDocument,
  tol: number,
): boolean {
  const shape = chain[chain.length - 1];
  const mat = getShapeLocalToPageMatrix(chain, doc);
  const params = getShapeTransformParams(shape, doc);

  const readCoord = (cell: { numericValue?: number; value: string } | undefined): number | null => {
    if (!cell) return null;
    if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
      return cell.numericValue;
    }
    const n = Number(cell.value);
    return Number.isFinite(n) ? n : null;
  };

  // Try checking simple MoveTo/LineTo (and RelMoveTo/RelLineTo) geometry segments first
  const geom0 = getPrimaryGeometrySection(doc, shape);
  if (geom0 && geom0.rows.length > 0) {
    const noShowCell = geom0.cells.NoShow;
    const noShow =
      noShowCell &&
      (noShowCell.numericValue === 1 || noShowCell.value.trim().toLowerCase() === 'true');
    if (!noShow) {
      const activeRows = geom0.rows
        .filter((r) => !r.del)
        .slice()
        .sort((a, b) => (a.index ?? 0) - (b.index ?? 0));

      let allSimple = activeRows.length > 0;
      let hasSegment = false;
      let lastPt: Point2D | null = null;
      let minSegDist = Infinity;

      for (const row of activeRows) {
        const rowType = (row.type ?? '').trim();
        const isMove = rowType === 'MoveTo' || rowType === 'RelMoveTo';
        const isLine = rowType === 'LineTo' || rowType === 'RelLineTo';
        if (!isMove && !isLine) {
          allSimple = false;
          break;
        }
        const rx = readCoord(row.cells.X);
        const ry = readCoord(row.cells.Y);
        if (rx === null || ry === null) {
          allSimple = false;
          break;
        }
        const isRel = rowType === 'RelMoveTo' || rowType === 'RelLineTo';
        const pagePt = applyMatrix(mat, {
          x: isRel ? rx * params.width : rx,
          y: isRel ? ry * params.height : ry,
        });
        if (isLine && lastPt) {
          hasSegment = true;
          minSegDist = Math.min(minSegDist, distPointToSegment(visioPt, lastPt, pagePt));
        }
        lastPt = pagePt;
      }

      if (allSimple && hasSegment) {
        return minSegDist <= tol;
      }
    }
  }

  // Fallback: distance to transformed bounding-box perimeter
  const c0 = applyMatrix(mat, { x: 0, y: 0 });
  const c1 = applyMatrix(mat, { x: params.width, y: 0 });
  const c2 = applyMatrix(mat, { x: params.width, y: params.height });
  const c3 = applyMatrix(mat, { x: 0, y: params.height });

  return (
    distPointToSegment(visioPt, c0, c1) <= tol ||
    distPointToSegment(visioPt, c1, c2) <= tol ||
    distPointToSegment(visioPt, c2, c3) <= tol ||
    distPointToSegment(visioPt, c3, c0) <= tol
  );
}

function collectSubtreeIds(shape: VShape, out: Set<number>): void {
  out.add(shape.id);
  for (const child of shape.shapes) {
    collectSubtreeIds(child, out);
  }
}

export function Viewport() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const selectedConnectionPoint = useEditorStore((s) => s.selectedConnectionPoint);
  const editingTextShapeId = useEditorStore((s) => s.editingTextShapeId);
  const activeTool = useEditorStore((s) => s.activeTool);
  const zoom = useEditorStore((s) => s.zoom);
  const showRulers = useEditorStore((s) => s.showRulers);
  const showGrid = useEditorStore((s) => s.showGrid);
  const scaleGridWithDrawing = useEditorStore((s) => s.scaleGridWithDrawing);
  const showGuides = useEditorStore((s) => s.showGuides);
  const showPageBreaks = useEditorStore((s) => s.showPageBreaks);
  const showPageMargins = useEditorStore((s) => s.showPageMargins);
  const showConnectionPoints = useEditorStore((s) => s.showConnectionPoints);
  const snapOptions = useEditorStore((s) => s.snapOptions);
  const connectorStyle = useEditorStore((s) => s.connectorStyle);
  const guidesByPage = useEditorStore((s) => s.guidesByPage);
  const stencils = useEditorStore((s) => s.stencils);
  const clipboard = useEditorStore((s) => s.clipboard);
  const formatPainterStyle = useEditorStore((s) => s.formatPainterStyle);

  const selectShapes = useEditorStore((s) => s.selectShapes);
  const selectAllShapes = useEditorStore((s) => s.selectAllShapes);
  const clearSelection = useEditorStore((s) => s.clearSelection);
  const setEditingTextShapeId = useEditorStore((s) => s.setEditingTextShapeId);
  const setActiveTextSelection = useEditorStore((s) => s.setActiveTextSelection);
  const setActiveTool = useEditorStore((s) => s.setActiveTool);
  const setActiveInspectorTab = useEditorStore((s) => s.setActiveInspectorTab);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const setZoom = useEditorStore((s) => s.setZoom);
  const scrollRequest = useEditorStore((s) => s.scrollRequest);
  const syncViewportScroll = useEditorStore((s) => s.syncViewportScroll);
  const fitPageToViewport = useEditorStore((s) => s.fitPageToViewport);
  const setConnectorStyle = useEditorStore((s) => s.setConnectorStyle);
  const beginTransaction = useEditorStore((s) => s.beginTransaction);
  const commitTransaction = useEditorStore((s) => s.commitTransaction);
  const moveSelectedShapes = useEditorStore((s) => s.moveSelectedShapes);
  const resizeShape = useEditorStore((s) => s.resizeShape);
  const rotateShape = useEditorStore((s) => s.rotateShape);
  const updateConnectorEndpoint = useEditorStore((s) => s.updateConnectorEndpoint);
  const updateConnectorWaypoints = useEditorStore((s) => s.updateConnectorWaypoints);
  const resetConnectorRoute = useEditorStore((s) => s.resetConnectorRoute);
  const resetConnectorTextPosition = useEditorStore((s) => s.resetConnectorTextPosition);
  const setSelectedTextBackground = useEditorStore((s) => s.setSelectedTextBackground);
  const updateShapeCell = useEditorStore((s) => s.updateShapeCell);
  const updateShapeText = useEditorStore((s) => s.updateShapeText);
  const updateShapeRichText = useEditorStore((s) => s.updateShapeRichText);
  const addShape = useEditorStore((s) => s.addShape);
  const deleteSelectedShapes = useEditorStore((s) => s.deleteSelectedShapes);
  const duplicateSelectedShapes = useEditorStore((s) => s.duplicateSelectedShapes);
  const copySelectedShapes = useEditorStore((s) => s.copySelectedShapes);
  const cutSelectedShapes = useEditorStore((s) => s.cutSelectedShapes);
  const pasteShapes = useEditorStore((s) => s.pasteShapes);
  const startFormatPainter = useEditorStore((s) => s.startFormatPainter);
  const applyFormatPainterToShape = useEditorStore((s) => s.applyFormatPainterToShape);
  const cancelFormatPainter = useEditorStore((s) => s.cancelFormatPainter);
  const reverseSelectedConnectors = useEditorStore((s) => s.reverseSelectedConnectors);
  const reorderSelectedShapes = useEditorStore((s) => s.reorderSelectedShapes);
  const rotateSelectedShapes90 = useEditorStore((s) => s.rotateSelectedShapes90);
  const flipSelectedShapes = useEditorStore((s) => s.flipSelectedShapes);
  const alignSelectedShapes = useEditorStore((s) => s.alignSelectedShapes);
  const applyBooleanOp = useEditorStore((s) => s.applyBooleanOp);
  const groupSelectedShapes = useEditorStore((s) => s.groupSelectedShapes);
  const ungroupSelectedShapes = useEditorStore((s) => s.ungroupSelectedShapes);
  const addSelectedShapeToStencil = useEditorStore((s) => s.addSelectedShapeToStencil);
  const createCustomStencil = useEditorStore((s) => s.createCustomStencil);
  const addConnectionPoint = useEditorStore((s) => s.addConnectionPoint);
  const selectConnectionPoint = useEditorStore((s) => s.selectConnectionPoint);
  const deleteSelectedConnectionPoint = useEditorStore((s) => s.deleteSelectedConnectionPoint);
  const moveConnectionPoint = useEditorStore((s) => s.moveConnectionPoint);
  const addSectionRow = useEditorStore((s) => s.addSectionRow);
  const executeShapeAction = useEditorStore((s) => s.executeShapeAction);
  const dropMaster = useEditorStore((s) => s.dropMaster);
  const openFileBytes = useEditorStore((s) => s.openFileBytes);
  const addGuide = useEditorStore((s) => s.addGuide);
  const moveGuide = useEditorStore((s) => s.moveGuide);
  const deleteGuide = useEditorStore((s) => s.deleteGuide);
  const clearGuidesOnPage = useEditorStore((s) => s.clearGuidesOnPage);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const page = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );
  const pageW = page.sheet.cells.PageWidth?.numericValue ?? 8.5;
  const pageH = page.sheet.cells.PageHeight?.numericValue ?? 11;
  const pageScale = page.sheet.cells.PageScale?.numericValue || 1;
  const drawingScale = page.sheet.cells.DrawingScale?.numericValue || 1;

  const dynamicGrid = useMemo(
    () =>
      computeDynamicGrid(zoom, {
        pageScale,
        drawingScale,
        scaleWithDrawing: scaleGridWithDrawing,
      }),
    [zoom, pageScale, drawingScale, scaleGridWithDrawing],
  );
  const gridSpacingIn = dynamicGrid.minorStepIn;

  const widthPx = pageW * SCREEN_DPI * zoom;
  const heightPx = pageH * SCREEN_DPI * zoom;

  const guides = guidesByPage[page.id] ?? EMPTY_GUIDES;

  const scrollRef = useRef<HTMLDivElement>(null);
  const pageRef = useRef<HTMLDivElement>(null);
  const topRulerRef = useRef<SVGSVGElement>(null);
  const leftRulerRef = useRef<SVGSVGElement>(null);
  const interactionRef = useRef<InteractionState | null>(null);
  const pendingNewTextShapeIdRef = useRef<number | null>(null);
  const cursorRafRef = useRef<number | null>(null);
  const pendingCursorRef = useRef<Point2D | null>(null);
  const zoomAnchorRef = useRef<{
    clientX: number;
    clientY: number;
    pageXIn: number;
    pageYIn: number;
  } | null>(null);

  const [spaceHeld, setSpaceHeld] = useState(false);
  const [cursorVisio, setCursorVisio] = useState<Point2D | null>(null);
  const [isCtrlDuplicating, setIsCtrlDuplicating] = useState(false);
  const [dynamicGuides, setDynamicGuides] = useState<DynamicGuide[]>([]);
  const [activeGlueTarget, setActiveGlueTarget] = useState<GlueTarget | null>(null);
  const [marqueeRect, setMarqueeRect] = useState<Rect2D | null>(null);
  const [connectorPreview, setConnectorPreview] = useState<{
    begin: Point2D;
    end: Point2D;
  } | null>(null);
  const [drawShapePreview, setDrawShapePreview] = useState<{
    tool: 'rectangle' | 'ellipse' | 'line' | 'arc' | 'text';
    start: Point2D;
    current: Point2D;
  } | null>(null);
  const [freeformPreview, setFreeformPreview] = useState<Point2D[] | null>(null);
  const [guidePreview, setGuidePreview] = useState<{
    orientation: 'horizontal' | 'vertical';
    position: number;
  } | null>(null);
  const [selectedGuideId, setSelectedGuideId] = useState<number | null>(null);
  const [isDragOverFile, setIsDragOverFile] = useState(false);
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    items: ContextMenuItem[];
  } | null>(null);
  const [rulerMetrics, setRulerMetrics] = useState<RulerMetrics>({
    originScreenX: PASTEBOARD_PAD,
    originScreenY: PASTEBOARD_PAD,
    width: 1000,
    height: 800,
  });

  const updateActiveGlueTarget = useCallback((next: GlueTarget | null) => {
    setActiveGlueTarget((prev) => {
      if (prev === next) return prev;
      if (!prev || !next) return next;
      if (
        prev.shapeId === next.shapeId &&
        prev.toCell === next.toCell &&
        prev.toPart === next.toPart &&
        prev.kind === next.kind &&
        prev.point.x === next.point.x &&
        prev.point.y === next.point.y
      ) {
        return prev;
      }
      return next;
    });
  }, []);

  const clearDynamicGuides = useCallback(() => {
    setDynamicGuides((prev) => (prev.length === 0 ? prev : []));
  }, []);

  // Spatial R-Tree index for O(log n) hit-testing & marquee queries
  const spatialIndex = useMemo(() => {
    const idx = new SpatialIndex();
    idx.rebuild(page.shapes);
    return idx;
  }, [page.shapes]);

  // Shared routed connector map (exact match between ShapeRenderer and bend handles)
  const connectorRoutes = useMemo(
    () =>
      computePageConnectorRoutes(doc, page, (pt) =>
        visioToScreen(pt.x, pt.y, pageH, zoom),
      ),
    [doc, page, pageH, zoom],
  );

  // Print tiling breaks
  const tilingPlan = useMemo(
    () => (showPageBreaks ? computePrintTiles(page) : null),
    [page, showPageBreaks],
  );

  // Sync top & left ruler origins and Pan & Zoom store metrics with the scrolled page element
  const syncRulers = useCallback(() => {
    const scrollEl = scrollRef.current;
    const pageEl = pageRef.current;
    const topEl = topRulerRef.current;
    const leftEl = leftRulerRef.current;
    if (!pageEl) return;
    const pageRect = pageEl.getBoundingClientRect();
    const topRect = topEl?.getBoundingClientRect();
    const leftRect = leftEl?.getBoundingClientRect();
    const nextOriginX = topRect ? pageRect.left - topRect.left : PASTEBOARD_PAD;
    const nextOriginY = leftRect ? pageRect.bottom - leftRect.top : PASTEBOARD_PAD + heightPx;
    const nextWidth = topRect ? topRect.width : 1000;
    const nextHeight = leftRect ? leftRect.height : 800;
    setRulerMetrics((prev) =>
      Math.abs(prev.originScreenX - nextOriginX) < 0.25 &&
      Math.abs(prev.originScreenY - nextOriginY) < 0.25 &&
      Math.abs(prev.width - nextWidth) < 0.25 &&
      Math.abs(prev.height - nextHeight) < 0.25
        ? prev
        : {
            originScreenX: nextOriginX,
            originScreenY: nextOriginY,
            width: nextWidth,
            height: nextHeight,
          },
    );
    if (scrollEl) {
      syncViewportScroll({
        viewportWidthPx: scrollEl.clientWidth,
        viewportHeightPx: scrollEl.clientHeight,
        pageOriginLeftPx: pageEl.offsetLeft,
        pageOriginTopPx: pageEl.offsetTop,
        scrollLeftPx: scrollEl.scrollLeft,
        scrollTopPx: scrollEl.scrollTop,
        scrollWidthPx: scrollEl.scrollWidth,
        scrollHeightPx: scrollEl.scrollHeight,
      });
    }
  }, [heightPx, syncViewportScroll]);

  useLayoutEffect(() => {
    syncRulers();
  }, [syncRulers, zoom, pageW, pageH, showRulers]);

  useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    const onScroll = () => syncRulers();
    const ro = new ResizeObserver(() => {
      syncRulers();
    });
    el.addEventListener('scroll', onScroll, { passive: true });
    ro.observe(el);
    return () => {
      el.removeEventListener('scroll', onScroll);
      ro.disconnect();
    };
  }, [syncRulers]);

  // Apply programmatic scroll requests from Pan & Zoom pane / Fit Page
  useEffect(() => {
    if (!scrollRequest) return;
    const scrollEl = scrollRef.current;
    if (!scrollEl) return;
    scrollEl.scrollLeft = scrollRequest.left;
    scrollEl.scrollTop = scrollRequest.top;
    syncRulers();
  }, [scrollRequest, syncRulers]);

  // Preserve zoom-to-cursor anchor after React commits the zoomed page dimensions
  useLayoutEffect(() => {
    const anchor = zoomAnchorRef.current;
    const scrollEl = scrollRef.current;
    const pageEl = pageRef.current;
    if (!anchor || !scrollEl || !pageEl) return;
    zoomAnchorRef.current = null;

    const screenPos = visioToScreen(anchor.pageXIn, anchor.pageYIn, pageH, zoom);
    const pageRect = pageEl.getBoundingClientRect();
    const targetClientX = pageRect.left + screenPos.x;
    const targetClientY = pageRect.top + screenPos.y;
    scrollEl.scrollLeft += targetClientX - anchor.clientX;
    scrollEl.scrollTop += targetClientY - anchor.clientY;
    syncRulers();
  }, [zoom, pageH, syncRulers]);

  // Convert viewport client coordinates into Visio page inches (bottom-left Y-up)
  const clientToVisio = useCallback(
    (clientX: number, clientY: number): Point2D => {
      const pageEl = pageRef.current;
      if (!pageEl) return { x: 0, y: 0 };
      const rect = pageEl.getBoundingClientRect();
      return screenToVisio(clientX - rect.left, clientY - rect.top, pageH, zoom);
    },
    [pageH, zoom],
  );

  // Non-passive wheel handler for Ctrl/Cmd + wheel zoom-to-cursor
  useEffect(() => {
    const scrollEl = scrollRef.current;
    if (!scrollEl) return;
    const onWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault();
      const pt = clientToVisio(e.clientX, e.clientY);
      const curZoom = useEditorStore.getState().zoom;
      const factor = e.deltaY < 0 ? 1.12 : 1 / 1.12;
      const nextZoom = Math.min(4, Math.max(0.1, Number((curZoom * factor).toFixed(3))));
      if (nextZoom !== curZoom) {
        zoomAnchorRef.current = {
          clientX: e.clientX,
          clientY: e.clientY,
          pageXIn: pt.x,
          pageYIn: pt.y,
        };
        setZoom(nextZoom);
      }
    };
    scrollEl.addEventListener('wheel', onWheel, { passive: false });
    return () => scrollEl.removeEventListener('wheel', onWheel);
  }, [clientToVisio, setZoom]);

  // Space-pan & Delete/Backspace keyboard handling
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (isEditableElement(e.target)) return;

      if (e.code === 'Space' && !e.repeat) {
        setSpaceHeld(true);
      } else if ((e.key === 'Delete' || e.key === 'Backspace') && editingTextShapeId === null) {
        if (selectedConnectionPoint !== null) {
          e.preventDefault();
          deleteSelectedConnectionPoint();
        } else if (selectedGuideId !== null) {
          e.preventDefault();
          deleteGuide(selectedGuideId);
          setSelectedGuideId(null);
        } else if (selectedShapeIds.length > 0) {
          e.preventDefault();
          deleteSelectedShapes();
        }
      } else if (e.key === 'Escape') {
        if (interactionRef.current) {
          interactionRef.current = null;
          setDynamicGuides([]);
          setActiveGlueTarget(null);
          setMarqueeRect(null);
          setConnectorPreview(null);
          setDrawShapePreview(null);
          setFreeformPreview(null);
          setGuidePreview(null);
          commitTransaction();
        } else if (editingTextShapeId !== null) {
          setActiveTextSelection(null);
          setEditingTextShapeId(null);
        } else if (formatPainterStyle !== null) {
          cancelFormatPainter();
        } else if (activeTool !== 'pointer') {
          setActiveTool('pointer');
        }
      }
    };

    const onKeyUp = (e: KeyboardEvent) => {
      if (e.code === 'Space') {
        setSpaceHeld(false);
      }
    };

    const onWindowBlur = () => setSpaceHeld(false);

    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('keyup', onKeyUp);
    window.addEventListener('blur', onWindowBlur);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('keyup', onKeyUp);
      window.removeEventListener('blur', onWindowBlur);
    };
  }, [
    activeTool,
    cancelFormatPainter,
    commitTransaction,
    deleteGuide,
    deleteSelectedConnectionPoint,
    deleteSelectedShapes,
    editingTextShapeId,
    formatPainterStyle,
    selectedConnectionPoint,
    selectedGuideId,
    selectedShapeIds.length,
    setActiveTool,
    setActiveTextSelection,
    setEditingTextShapeId,
  ]);

  // Identify full shape chain from top-level Group down to deepest hit shape
  const hitTestShapeChain = useCallback(
    (target: EventTarget | null, visioPt: Point2D): VShape[] | null => {
      const isChainSelectable = (chain: readonly VShape[]): boolean => {
        if (chain.length === 0) return false;
        return chain.every((s) => {
          if (s.type === 'Guide') return false;
          const ls = getShapeLayerState(s, page, doc);
          return ls.visible && !ls.locked;
        });
      };

      if (target instanceof Element) {
        const hitEl = target.closest('[data-shape-id]');
        if (hitEl) {
          const rawId = Number(hitEl.getAttribute('data-shape-id'));
          if (Number.isInteger(rawId)) {
            const chain = findShapeChain(page.shapes, rawId);
            if (chain && isChainSelectable(chain)) {
              return chain;
            }
          }
        }
      }

      const tol = Math.max(0.08, 8 / (SCREEN_DPI * zoom));

      // Collect all overlapping non-Guide selectable candidates top-to-bottom
      // (deepest nested children first, higher z-index before lower z-index).
      interface HitCandidate {
        chain: VShape[];
        shape: VShape;
        bbox: Rect2D;
        hollow: boolean;
      }

      const candidates: HitCandidate[] = [];
      const seenIds = new Set<number>();

      const pushCandidate = (chain: VShape[], bbox: Rect2D): void => {
        const shape = chain[chain.length - 1];
        if (seenIds.has(shape.id)) return;
        if (!isChainSelectable(chain)) return;
        seenIds.add(shape.id);
        candidates.push({
          chain,
          shape,
          bbox,
          hollow: isShapeHollow(doc, shape),
        });
      };

      const scanInheritedAll = (shapes: readonly VShape[], ancestors: readonly VShape[]): void => {
        for (let i = shapes.length - 1; i >= 0; i -= 1) {
          const s = shapes[i];
          if (s.type === 'Guide') continue;
          const chain = ancestors.length === 0 ? [s] : [...ancestors, s];
          if (s.shapes.length > 0) {
            scanInheritedAll(s.shapes, chain);
          }
          const bbox = getShapeBoundingBoxInPage(chain, doc);
          if (
            visioPt.x >= bbox.x - tol &&
            visioPt.x <= bbox.x + bbox.width + tol &&
            visioPt.y >= bbox.y - tol &&
            visioPt.y <= bbox.y + bbox.height + tol
          ) {
            pushCandidate(chain, bbox);
          }
        }
      };

      // Check spatial index first for fast direct hits, preserving top-to-bottom ordering
      const spatialHits = spatialIndex.hitTestPoint(visioPt, {
        tolerance: tol,
        includeSubShapes: true,
      });
      const spatialCandidates: HitCandidate[] = [];
      for (const h of spatialHits) {
        const chain = findShapeChain(page.shapes, h.shapeId);
        if (!chain || !isChainSelectable(chain)) continue;
        const shape = chain[chain.length - 1];
        if (seenIds.has(shape.id)) continue;
        seenIds.add(shape.id);
        spatialCandidates.push({
          chain,
          shape,
          bbox: getShapeBoundingBoxInPage(chain, doc),
          hollow: isShapeHollow(doc, shape),
        });
      }
      // Prefer deeper nested shapes on ties, then preserve spatial top-to-bottom zIndex
      spatialCandidates.sort((a, b) => b.chain.length - a.chain.length);

      // Fast path: if the spatial index already produced a top-most direct hit, return it
      const hasAnySpatialHollow = spatialCandidates.some((c) => c.hollow);
      if (!hasAnySpatialHollow) {
        const directSpatial = spatialCandidates.find(
          (c) => !c.hollow || isPointNearShapeBorder(visioPt, c.chain, doc, tol),
        );
        if (directSpatial) return directSpatial.chain;
      }

      // Full top-to-bottom scan covers Master-inherited shapes and exact z-order vs hollow shapes
      seenIds.clear();
      scanInheritedAll(page.shapes, []);

      // Pass 1: top-most direct hit (non-hollow shape, 1-D/dimension/Foreign, or hollow border hit)
      for (const c of candidates) {
        if (!c.hollow || isPointNearShapeBorder(visioPt, c.chain, doc, tol)) {
          return c.chain;
        }
      }

      // Fallback: check distance to routed connector polyline segments (straight, orthogonal, curved)
      const distToSegment = (p: Point2D, a: Point2D, b: Point2D): number => {
        const dx = b.x - a.x;
        const dy = b.y - a.y;
        const lenSq = dx * dx + dy * dy;
        if (lenSq < 1e-9) return Math.hypot(p.x - a.x, p.y - a.y);
        const t = Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / lenSq));
        return Math.hypot(p.x - (a.x + t * dx), p.y - (a.y + t * dy));
      };
      for (const [connId, route] of connectorRoutes) {
        const pts = route.waypoints;
        if (pts.length < 2) continue;
        let hitRoute = false;
        for (let i = 0; i < pts.length - 1; i += 1) {
          if (distToSegment(visioPt, pts[i], pts[i + 1]) <= tol) {
            hitRoute = true;
            break;
          }
        }
        if (hitRoute) {
          const chain = findShapeChain(page.shapes, connId);
          if (chain && isChainSelectable(chain)) {
            return chain;
          }
        }
      }

      // Pass 2: top-most hollow interior hit, ONLY if its bbox does NOT enclose/overlap any other non-Guide shape
      const topHollow = candidates.find((c) => c.hollow);
      if (!topHollow) return null;

      const excludedIds = new Set<number>();
      for (const s of topHollow.chain) {
        excludedIds.add(s.id);
      }
      collectSubtreeIds(topHollow.shape, excludedIds);

      const hasOverlappingOtherShape = (
        shapes: readonly VShape[],
        ancestors: readonly VShape[],
      ): boolean => {
        for (const s of shapes) {
          if (s.type === 'Guide') continue;
          const chain = ancestors.length === 0 ? [s] : [...ancestors, s];
          if (!excludedIds.has(s.id)) {
            const otherBbox = getShapeBoundingBoxInPage(chain, doc);
            if (rectsIntersect(topHollow.bbox, otherBbox)) {
              return true;
            }
          }
          if (s.shapes.length > 0 && hasOverlappingOtherShape(s.shapes, chain)) {
            return true;
          }
        }
        return false;
      };

      return hasOverlappingOtherShape(page.shapes, []) ? null : topHollow.chain;
    },
    [doc, page, spatialIndex, zoom],
  );

  // Global window pointermove / pointerup handler for smooth drags
  useEffect(() => {
    const scheduleCursorUpdate = (pt: Point2D) => {
      pendingCursorRef.current = pt;
      if (cursorRafRef.current !== null) return;
      cursorRafRef.current = window.requestAnimationFrame(() => {
        cursorRafRef.current = null;
        if (pendingCursorRef.current) {
          setCursorVisio(pendingCursorRef.current);
        }
      });
    };

    const onPointerMove = (e: PointerEvent) => {
      const visioPt = clientToVisio(e.clientX, e.clientY);
      const state = interactionRef.current;

      // Throttle ruler crosshair readout to once per display frame so hovering
      // over 500–1,666 shapes never triggers per-pixel React state updates.
      scheduleCursorUpdate(visioPt);
      if (!state) return;

      const curDoc = useEditorStore.getState().doc;
      const curPage = curDoc.pages.find((p) => p.id === useEditorStore.getState().activePageId);
      if (!curPage) return;
      const curGuides = useEditorStore.getState().guidesByPage[curPage.id] ?? EMPTY_GUIDES;
      const curSnap = useEditorStore.getState().snapOptions;

      switch (state.kind) {
        case 'pan': {
          const scrollEl = scrollRef.current;
          if (!scrollEl) return;
          scrollEl.scrollLeft = state.startScrollLeft - (e.clientX - state.startClientX);
          scrollEl.scrollTop = state.startScrollTop - (e.clientY - state.startClientY);
          break;
        }

        case 'move': {
          const distPx = Math.hypot(
            e.clientX - state.startClientX,
            e.clientY - state.startClientY,
          );
          if (!state.moved && distPx < 3) return;
          if (!state.moved) {
            state.moved = true;
            const shouldDuplicate = state.ctrlDrag || e.ctrlKey || e.metaKey;
            if (shouldDuplicate) {
              state.ctrlDrag = true;
              setIsCtrlDuplicating(true);
              beginTransaction('Duplicate Shapes');
              const newIds = duplicateSelectedShapes({ offsetX: 0, offsetY: 0 });
              if (newIds.length > 0) {
                state.excludeIds = new Set(newIds);
              }
            } else {
              beginTransaction('Move Shapes');
            }
          }

          const rawDx = visioPt.x - state.startVisio.x;
          const rawDy = visioPt.y - state.startVisio.y;
          const candidatePin: Point2D = {
            x: state.originPin.x + rawDx,
            y: state.originPin.y + rawDy,
          };

          const snapped = snapPoint(candidatePin, curPage.shapes, {
            ...curSnap,
            guides: curGuides,
            excludeShapeIds: state.excludeIds,
            snapConnectionPoints: false,
            gridSpacing: gridSpacingIn,
          });

          const totalDx = snapped.point.x - state.originPin.x;
          const totalDy = snapped.point.y - state.originPin.y;
          const stepDx = totalDx - state.lastDx;
          const stepDy = totalDy - state.lastDy;

          if (Math.abs(stepDx) > 1e-6 || Math.abs(stepDy) > 1e-6) {
            moveSelectedShapes(stepDx, stepDy, { mergeKey: state.mergeKey });
            state.lastDx = totalDx;
            state.lastDy = totalDy;
          }
          setDynamicGuides(snapped.dynamicGuides);
          break;
        }

        case 'resize': {
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Resize Shape');
          }

          const snapped = snapPoint(visioPt, curPage.shapes, {
            ...curSnap,
            guides: curGuides,
            excludeShapeIds: new Set([state.shapeId]),
            snapConnectionPoints: false,
            snapDynamicGuides: false,
            gridSpacing: gridSpacingIn,
          });

          const chain = findShapeChain(curPage.shapes, state.shapeId);
          const parentChain = chain && chain.length > 1 ? chain.slice(0, -1) : null;
          const startParentPt = parentChain
            ? (pageToShapeLocal(state.startVisio, parentChain, curDoc) ?? state.startVisio)
            : state.startVisio;
          const curParentPt = parentChain
            ? (pageToShapeLocal(snapped.point, parentChain, curDoc) ?? snapped.point)
            : snapped.point;

          const dxPage = curParentPt.x - startParentPt.x;
          const dyPage = curParentPt.y - startParentPt.y;
          const cos = Math.cos(state.origAngle);
          const sin = Math.sin(state.origAngle);
          // Transform parent-frame delta into shape's local rotated frame
          const dxLocal = dxPage * cos + dyPage * sin;
          const dyLocal = -dxPage * sin + dyPage * cos;

          let dW = 0;
          let dH = 0;
          let shiftLocalX = 0;
          let shiftLocalY = 0;

          if (state.handle.includes('e')) {
            dW = dxLocal;
            shiftLocalX = dxLocal * 0.5;
          } else if (state.handle.includes('w')) {
            dW = -dxLocal;
            shiftLocalX = dxLocal * 0.5;
          }

          if (state.handle.includes('n')) {
            dH = dyLocal;
            shiftLocalY = dyLocal * 0.5;
          } else if (state.handle.includes('s')) {
            dH = -dyLocal;
            shiftLocalY = dyLocal * 0.5;
          }

          const rawW = state.origW + dW;
          const rawH = state.origH + dH;
          const nextW = Math.max(0.1, rawW);
          const nextH = Math.max(0.1, rawH);

          // Adjust shift if clamped at min size
          if (rawW < 0.1) {
            const clamped = nextW - state.origW;
            shiftLocalX = state.handle.includes('e') ? clamped * 0.5 : -clamped * 0.5;
          }
          if (rawH < 0.1) {
            const clamped = nextH - state.origH;
            shiftLocalY = state.handle.includes('n') ? clamped * 0.5 : -clamped * 0.5;
          }

          const shiftPageX = shiftLocalX * cos - shiftLocalY * sin;
          const shiftPageY = shiftLocalX * sin + shiftLocalY * cos;

          resizeShape(
            state.shapeId,
            {
              width: nextW,
              height: nextH,
              pinX: state.origPinX + shiftPageX,
              pinY: state.origPinY + shiftPageY,
            },
            { mergeKey: state.mergeKey },
          );
          break;
        }

        case 'rotate': {
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Rotate Shape');
          }
          const chain = findShapeChain(curPage.shapes, state.shapeId);
          const parentChain = chain && chain.length > 1 ? chain.slice(0, -1) : null;
          const refPt = parentChain
            ? (pageToShapeLocal(visioPt, parentChain, curDoc) ?? visioPt)
            : visioPt;
          let angle = Math.atan2(refPt.y - state.center.y, refPt.x - state.center.x) - Math.PI * 0.5;
          if (e.shiftKey) {
            const step = Math.PI / 12; // 15 deg
            angle = Math.round(angle / step) * step;
          }
          rotateShape(state.shapeId, angle, { mergeKey: state.mergeKey });
          break;
        }

        case 'connectorEndpoint': {
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Reconnect Connector');
          }
          const chain = findShapeChain(curPage.shapes, state.shapeId);
          const targetShape = chain ? chain[chain.length - 1] : undefined;
          const isDim = targetShape ? isDimensionShape(targetShape) : false;
          const glueThreshold = Math.max(curSnap.threshold ?? 0.12, 0.2);
          const excludeIds = new Set([state.shapeId]);
          const snapped = snapPoint(visioPt, curPage.shapes, {
            ...curSnap,
            guides: curGuides,
            excludeShapeIds: excludeIds,
            snapConnectionPoints: true,
            snapVertices: isDim,
            gridSpacing: gridSpacingIn,
            threshold: glueThreshold,
          });
          const inheritedGlue =
            curSnap.snapConnectionPoints !== false
              ? findInheritedConnectionGlueTarget(curDoc, visioPt, curPage.shapes, glueThreshold, excludeIds)
              : null;
          const resolvedGlue = snapped.glueTarget ?? inheritedGlue;
          const resolvedPoint = resolvedGlue ? resolvedGlue.point : snapped.point;
          updateActiveGlueTarget(resolvedGlue ?? null);
          if (resolvedGlue) {
            clearDynamicGuides();
          } else {
            setDynamicGuides(snapped.dynamicGuides);
          }
          const endpointPt =
            !resolvedGlue && chain && chain.length > 1
              ? (pageToShapeLocal(resolvedPoint, chain.slice(0, -1), curDoc) ?? resolvedPoint)
              : resolvedPoint;
          updateConnectorEndpoint(
            state.shapeId,
            state.endpoint,
            endpointPt,
            resolvedGlue ?? null,
            { mergeKey: state.mergeKey },
          );
          break;
        }

        case 'connectorSegment': {
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Adjust Connector Route');
          }
          const snapped = snapPoint(visioPt, curPage.shapes, {
            ...curSnap,
            guides: curGuides,
            excludeShapeIds: new Set([state.shapeId]),
            snapConnectionPoints: false,
            snapDynamicGuides: true,
            gridSpacing: gridSpacingIn,
          });
          const targetCoord =
            state.orientation === 'horizontal' ? snapped.point.y : snapped.point.x;
          const nextWaypoints = adjustOrthogonalSegment(
            state.startWaypoints,
            state.segmentIndex,
            targetCoord,
          );
          const chain = findShapeChain(curPage.shapes, state.shapeId);
          const localWaypoints =
            chain && chain.length > 1
              ? nextWaypoints.map(
                  (pt) => pageToShapeLocal(pt, chain.slice(0, -1), curDoc) ?? pt,
                )
              : nextWaypoints;
          setDynamicGuides(snapped.dynamicGuides);
          updateConnectorWaypoints(state.shapeId, localWaypoints, {
            mergeKey: state.mergeKey,
          });
          break;
        }

        case 'control': {
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Move Control Handle');
          }
          const chain = findShapeChain(curPage.shapes, state.shapeId);
          if (!chain) return;
          const targetShape = chain[chain.length - 1];

          if (isDimensionShape(targetShape)) {
            const parentMat =
              chain.length > 1 ? getShapeLocalToPageMatrix(chain.slice(0, -1), curDoc) : null;
            const localEp = getConnectorEndpoints(curDoc, targetShape);
            const begin = parentMat
              ? applyMatrix(parentMat, localEp.begin)
              : localEp.begin;
            const end = parentMat
              ? applyMatrix(parentMat, localEp.end)
              : localEp.end;
            const kind = getDimensionKind(targetShape) ?? 'aligned';
            let offset: number;
            if (kind === 'horizontal' || kind === 'datum') {
              offset = visioPt.y - begin.y;
            } else if (kind === 'vertical') {
              offset = visioPt.x - begin.x;
            } else if (kind === 'angle') {
              offset = Math.hypot(visioPt.x - begin.x, visioPt.y - begin.y);
            } else {
              const dx = end.x - begin.x;
              const dy = end.y - begin.y;
              const len = Math.hypot(dx, dy);
              const nx = len > 1e-6 ? -dy / len : 0;
              const ny = len > 1e-6 ? dx / len : 1;
              offset = (visioPt.x - begin.x) * nx + (visioPt.y - begin.y) * ny;
            }
            updateShapeCell(state.shapeId, 'Y', `${offset.toFixed(4)} in`, {
              sectionKey: 'Control',
              rowKey: state.rowKey,
              unit: 'IN',
              mergeKey: `${state.mergeKey}-y`,
            });
            break;
          }

          const localPt = pageToShapeLocal(visioPt, chain, curDoc);
          if (!localPt) return;
          updateShapeCell(state.shapeId, 'X', `${localPt.x.toFixed(4)} in`, {
            sectionKey: 'Control',
            rowKey: state.rowKey,
            unit: 'IN',
            mergeKey: `${state.mergeKey}-x`,
          });
          updateShapeCell(state.shapeId, 'Y', `${localPt.y.toFixed(4)} in`, {
            sectionKey: 'Control',
            rowKey: state.rowKey,
            unit: 'IN',
            mergeKey: `${state.mergeKey}-y`,
          });
          break;
        }

        case 'textPin': {
          if (
            !state.startedTx &&
            Math.hypot(e.clientX - state.startClient.x, e.clientY - state.startClient.y) < 3
          ) {
            return;
          }
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Move Line Label');
          }
          const chain = findShapeChain(curPage.shapes, state.shapeId);
          if (!chain) return;
          let targetPt = visioPt;
          if (curSnap.snapGrid && !e.altKey) {
            const curState = useEditorStore.getState();
            const curGrid = computeDynamicGrid(curState.zoom, {
              pageScale: curPage.sheet.cells.PageScale?.numericValue || 1,
              drawingScale: curPage.sheet.cells.DrawingScale?.numericValue || 1,
              scaleWithDrawing: curState.scaleGridWithDrawing,
            });
            const step = curGrid.minorStepIn;
            if (step > 0) {
              targetPt = {
                x: Math.round(visioPt.x / step) * step,
                y: Math.round(visioPt.y / step) * step,
              };
            }
          }
          const localPt = pageToShapeLocal(targetPt, chain, curDoc);
          if (!localPt) return;
          const nextX = localPt.x - state.dragOffsetLocal.x;
          const nextY = localPt.y - state.dragOffsetLocal.y;
          const xStr = nextX.toFixed(4);
          const yStr = nextY.toFixed(4);
          if (state.controlRowKey !== undefined) {
            updateShapeCell(state.shapeId, 'X', xStr, {
              sectionKey: 'Control',
              rowKey: state.controlRowKey,
              unit: 'IN',
              formula: `${xStr} in`,
              mergeKey: `${state.mergeKey}-x`,
            });
            updateShapeCell(state.shapeId, 'Y', yStr, {
              sectionKey: 'Control',
              rowKey: state.controlRowKey,
              unit: 'IN',
              formula: `${yStr} in`,
              mergeKey: `${state.mergeKey}-y`,
            });
          } else {
            updateShapeCell(state.shapeId, 'TxtPinX', xStr, {
              unit: 'IN',
              formula: `${xStr} in`,
              mergeKey: `${state.mergeKey}-x`,
            });
            updateShapeCell(state.shapeId, 'TxtPinY', yStr, {
              unit: 'IN',
              formula: `${yStr} in`,
              mergeKey: `${state.mergeKey}-y`,
            });
          }
          break;
        }

        case 'moveConnectionPoint': {
          if (!state.startedTx) {
            state.startedTx = true;
            beginTransaction('Move Connection Point');
          }
          const chain = findShapeChain(curPage.shapes, state.shapeId);
          if (!chain) return;
          const snappedLocal = snapConnectionPointLocal(
            chain,
            visioPt,
            curPage.shapes,
            gridSpacingIn,
            curDoc,
          );
          if (!snappedLocal) return;
          moveConnectionPoint(
            state.shapeId,
            state.rowKey,
            snappedLocal.x,
            snappedLocal.y,
            { mergeKey: state.mergeKey },
          );
          break;
        }

        case 'marquee': {
          setMarqueeRect({
            x: state.startVisio.x,
            y: state.startVisio.y,
            width: visioPt.x - state.startVisio.x,
            height: visioPt.y - state.startVisio.y,
          });
          break;
        }

        case 'drawConnector': {
          const glueThreshold = Math.max(curSnap.threshold ?? 0.12, 0.2);
          const snapped = snapPoint(visioPt, curPage.shapes, {
            ...curSnap,
            guides: curGuides,
            snapConnectionPoints: true,
            gridSpacing: gridSpacingIn,
            threshold: glueThreshold,
          });
          const inheritedGlue =
            curSnap.snapConnectionPoints !== false
              ? findInheritedConnectionGlueTarget(curDoc, visioPt, curPage.shapes, glueThreshold)
              : null;
          const resolvedGlue = snapped.glueTarget ?? inheritedGlue;
          const resolvedPoint = resolvedGlue ? resolvedGlue.point : snapped.point;
          state.current = resolvedPoint;
          state.currentGlue = resolvedGlue ?? null;
          updateActiveGlueTarget(resolvedGlue ?? null);
          setConnectorPreview({ begin: state.begin, end: resolvedPoint });
          break;
        }

        case 'drawShape': {
          if (state.tool === 'line') {
            const glueThreshold = Math.max(curSnap.threshold ?? 0.12, 0.2);
            const snapped = snapPoint(visioPt, curPage.shapes, {
              ...curSnap,
              guides: curGuides,
              snapConnectionPoints: true,
              gridSpacing: gridSpacingIn,
              threshold: glueThreshold,
            });
            const inheritedGlue =
              curSnap.snapConnectionPoints !== false
                ? findInheritedConnectionGlueTarget(curDoc, visioPt, curPage.shapes, glueThreshold)
                : null;
            const resolvedGlue = snapped.glueTarget ?? inheritedGlue;
            const resolvedPoint = resolvedGlue ? resolvedGlue.point : snapped.point;
            state.current = resolvedPoint;
            state.currentGlue = resolvedGlue ?? null;
            updateActiveGlueTarget(resolvedGlue ?? null);
            setDrawShapePreview({ tool: state.tool, start: state.start, current: resolvedPoint });
          } else {
            const snapped = snapPoint(visioPt, curPage.shapes, {
              ...curSnap,
              guides: curGuides,
              snapConnectionPoints: false,
              gridSpacing: gridSpacingIn,
            });
            state.current = snapped.point;
            setDrawShapePreview({ tool: state.tool, start: state.start, current: snapped.point });
          }
          break;
        }

        case 'drawFreeform': {
          const last = state.points[state.points.length - 1];
          if (!last || Math.hypot(visioPt.x - last.x, visioPt.y - last.y) >= 0.04) {
            state.points.push(visioPt);
            setFreeformPreview([...state.points]);
          }
          break;
        }

        case 'guideNew': {
          const pos = state.orientation === 'horizontal' ? visioPt.y : visioPt.x;
          state.position = pos;
          setGuidePreview({ orientation: state.orientation, position: pos });
          break;
        }

        case 'guideMove': {
          const pos = state.orientation === 'horizontal' ? visioPt.y : visioPt.x;
          state.position = pos;
          moveGuide(state.guideId, pos);
          break;
        }
      }
    };

    const onPointerUp = (e: PointerEvent) => {
      const state = interactionRef.current;
      if (!state) return;
      interactionRef.current = null;

      clearDynamicGuides();
      updateActiveGlueTarget(null);

      const curDoc = useEditorStore.getState().doc;
      const curPage = curDoc.pages.find((p) => p.id === useEditorStore.getState().activePageId);

      switch (state.kind) {
        case 'move':
          setIsCtrlDuplicating(false);
          commitTransaction();
          break;
        case 'resize':
        case 'rotate':
        case 'connectorEndpoint':
        case 'connectorSegment':
        case 'control':
        case 'moveConnectionPoint':
          commitTransaction();
          break;

        case 'textPin':
          if (state.startedTx) {
            commitTransaction();
          }
          break;

        case 'marquee': {
          if (marqueeRect && curPage) {
            const rect: Rect2D = {
              x: state.startVisio.x,
              y: state.startVisio.y,
              width: clientToVisio(e.clientX, e.clientY).x - state.startVisio.x,
              height: clientToVisio(e.clientX, e.clientY).y - state.startVisio.y,
            };
            if (Math.abs(rect.width) > 0.02 || Math.abs(rect.height) > 0.02) {
              const ids = curPage.shapes
                .filter((s) => {
                  if (s.type === 'Guide') return false;
                  const ls = getShapeLayerState(s, curPage, curDoc);
                  if (!ls.visible || ls.locked) return false;
                  const bbox = getShapeBoundingBoxInPage([s], curDoc);
                  return rectsIntersect(rect, bbox);
                })
                .map((s) => s.id);
              if (state.additive) {
                selectShapes([...useEditorStore.getState().selectedShapeIds, ...ids]);
              } else {
                selectShapes(ids);
              }
            }
          }
          setMarqueeRect(null);
          break;
        }

        case 'drawConnector': {
          setConnectorPreview(null);
          if (curPage && Math.hypot(state.current.x - state.begin.x, state.current.y - state.begin.y) > 0.08) {
            const id = getNextShapeId(curPage);
            const routeCode =
              connectorStyle === 'straight' ? 1 : connectorStyle === 'curved' ? 2 : 16;
            const connector = createConnectorShape({
              id,
              name: `Dynamic connector.${id}`,
              beginX: state.begin.x,
              beginY: state.begin.y,
              endX: state.current.x,
              endY: state.current.y,
              lineColor: '#2B579A',
              lineWeightPt: 1,
              endArrow: 4,
              routeStyle: routeCode,
            });

            beginTransaction('Add Connector');
            addShape(connector);
            if (state.beginGlue) {
              updateConnectorEndpoint(id, 'begin', state.begin, state.beginGlue);
            }
            if (state.currentGlue) {
              updateConnectorEndpoint(id, 'end', state.current, state.currentGlue);
            }
            commitTransaction();
            setActiveTool('pointer');
          }
          break;
        }

        case 'drawShape': {
          setDrawShapePreview(null);
          if (!curPage) break;
          const id = getNextShapeId(curPage);
          const dx = state.current.x - state.start.x;
          const dy = state.current.y - state.start.y;
          const dist = Math.hypot(dx, dy);

          if (state.tool === 'text') {
            if (Math.abs(dx) < 0.15 && Math.abs(dy) < 0.15) break;
            const w = Math.max(0.4, Math.abs(dx));
            const h = Math.max(0.25, Math.abs(dy));
            const pinX = (state.start.x + state.current.x) * 0.5;
            const pinY = (state.start.y + state.current.y) * 0.5;
            const textBox = createShape({
              id,
              name: `Text.${id}`,
              pinX,
              pinY,
              width: w,
              height: h,
              text: '',
              cells: {
                FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
                LinePattern: createCell('LinePattern', 0, { unit: 'NUM' }),
              },
            });
            pendingNewTextShapeIdRef.current = id;
            addShape(textBox);
            setEditingTextShapeId(id);
            setActiveTool('pointer');
            break;
          }

          if (dist < 0.08) break;

          if (state.tool === 'rectangle' || state.tool === 'ellipse') {
            const w = Math.max(0.15, Math.abs(dx));
            const h = Math.max(0.15, Math.abs(dy));
            const pinX = (state.start.x + state.current.x) * 0.5;
            const pinY = (state.start.y + state.current.y) * 0.5;
            const shape = createShape({
              id,
              name: `${state.tool === 'rectangle' ? 'Rectangle' : 'Ellipse'}.${id}`,
              pinX,
              pinY,
              width: w,
              height: h,
              fillForegnd: '#E1ECFA',
              lineColor: '#2B579A',
              lineWeightPt: 1,
              geometry: state.tool === 'rectangle' ? 'rect' : 'ellipse',
            });
            addShape(shape);
            setActiveTool('pointer');
          } else if (state.tool === 'line') {
            // Non-dynamic 1-D straight line connector that snaps & glues to connection points
            const lineShape = createConnectorShape({
              id,
              name: `Line.${id}`,
              beginX: state.start.x,
              beginY: state.start.y,
              endX: state.current.x,
              endY: state.current.y,
              lineColor: '#2B579A',
              lineWeightPt: 1.25,
              beginArrow: 0,
              endArrow: 0,
              routeStyle: 1,
            });
            lineShape.sheet.cells.ShapeRouteStyle = createCell('ShapeRouteStyle', 1, {
              unit: 'NUM',
              formula: '1',
            });
            lineShape.sheet.cells.ConLineRouteExt = createCell('ConLineRouteExt', 0, {
              unit: 'NUM',
              formula: '0',
            });
            beginTransaction('Add Line');
            addShape(lineShape);
            if (state.startGlue) {
              updateConnectorEndpoint(id, 'begin', state.start, state.startGlue);
            }
            if (state.currentGlue) {
              updateConnectorEndpoint(id, 'end', state.current, state.currentGlue);
            }
            commitTransaction();
            setActiveTool('pointer');
          } else if (state.tool === 'arc') {
            const angle = Math.atan2(dy, dx);
            const pinX = (state.start.x + state.current.x) * 0.5;
            const pinY = (state.start.y + state.current.y) * 0.5;
            const sagitta = Math.max(0.2, dist * 0.28);
            const arcSection: VSection = {
              name: 'Geometry',
              index: 0,
              cells: {
                NoFill: createCell('NoFill', 1, { unit: 'BOOL' }),
                NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
                NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
                NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
              },
              rows: [
                {
                  index: 1,
                  type: 'MoveTo',
                  cells: {
                    X: createCell('X', 0, { unit: 'IN', formula: 'Width*0' }),
                    Y: createCell('Y', 0, { unit: 'IN', formula: '0 in' }),
                  },
                },
                {
                  index: 2,
                  type: 'ArcTo',
                  cells: {
                    X: createCell('X', dist, { unit: 'IN', formula: 'Width*1' }),
                    Y: createCell('Y', 0, { unit: 'IN', formula: '0 in' }),
                    A: createCell('A', sagitta, { unit: 'IN', formula: `${sagitta.toFixed(4)} in` }),
                  },
                },
              ],
            };
            const shape = createShape({
              id,
              name: `Arc.${id}`,
              pinX,
              pinY,
              width: dist,
              height: sagitta,
              angle,
              lineColor: '#2B579A',
              lineWeightPt: 1.25,
              geometry: 'none',
              cells: {
                LocPinY: createCell('LocPinY', 0, { unit: 'IN', formula: '0 in' }),
                FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
              },
              sections: { 'Geometry:0': arcSection },
            });
            addShape(shape);
            setActiveTool('pointer');
          }
          break;
        }

        case 'drawFreeform': {
          const pts = state.points;
          setFreeformPreview(null);
          if (!curPage || pts.length < 2) break;
          let minX = Infinity;
          let minY = Infinity;
          let maxX = -Infinity;
          let maxY = -Infinity;
          for (const p of pts) {
            minX = Math.min(minX, p.x);
            minY = Math.min(minY, p.y);
            maxX = Math.max(maxX, p.x);
            maxY = Math.max(maxY, p.y);
          }
          const w = Math.max(0.1, maxX - minX);
          const h = Math.max(0.1, maxY - minY);
          const id = getNextShapeId(curPage);
          const rows = pts.map((p, idx) => ({
            index: idx + 1,
            type: idx === 0 ? 'MoveTo' : 'LineTo',
            cells: {
              X: createCell('X', p.x - minX, { unit: 'IN', formula: `${(p.x - minX).toFixed(4)} in` }),
              Y: createCell('Y', p.y - minY, { unit: 'IN', formula: `${(p.y - minY).toFixed(4)} in` }),
            },
          }));
          const shape = createShape({
            id,
            name: `Freeform.${id}`,
            pinX: minX + w * 0.5,
            pinY: minY + h * 0.5,
            width: w,
            height: h,
            lineColor: '#2B579A',
            lineWeightPt: 1.25,
            geometry: 'none',
            cells: {
              FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
            },
            sections: {
              'Geometry:0': {
                name: 'Geometry',
                index: 0,
                cells: {
                  NoFill: createCell('NoFill', 1, { unit: 'BOOL' }),
                  NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
                  NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
                  NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
                },
                rows,
              },
            },
          });
          addShape(shape);
          setActiveTool('pointer');
          break;
        }

        case 'guideNew': {
          setGuidePreview(null);
          if (state.orientation === 'horizontal') {
            if (state.position >= 0 && state.position <= pageH) {
              addGuide('horizontal', Number(state.position.toFixed(4)));
            }
          } else if (state.position >= 0 && state.position <= pageW) {
            addGuide('vertical', Number(state.position.toFixed(4)));
          }
          break;
        }

        case 'guideMove': {
          // Delete guide if dropped outside ruler edge
          if (state.orientation === 'horizontal' && state.position > pageH) {
            deleteGuide(state.guideId);
            setSelectedGuideId(null);
          } else if (state.orientation === 'vertical' && state.position < 0) {
            deleteGuide(state.guideId);
            setSelectedGuideId(null);
          }
          break;
        }

        case 'pan':
          break;
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      if (cursorRafRef.current !== null) {
        window.cancelAnimationFrame(cursorRafRef.current);
        cursorRafRef.current = null;
      }
    };
  }, [
    addGuide,
    addShape,
    beginTransaction,
    clearDynamicGuides,
    clientToVisio,
    commitTransaction,
    connectorStyle,
    deleteGuide,
    gridSpacingIn,
    marqueeRect,
    moveConnectionPoint,
    moveGuide,
    moveSelectedShapes,
    pageH,
    pageW,
    resizeShape,
    rotateShape,
    selectShapes,
    spatialIndex,
    updateActiveGlueTarget,
    updateConnectorEndpoint,
    updateConnectorWaypoints,
    updateShapeCell,
  ]);

  // -------------------------------------------------------------------------
  // Canvas & Handle Pointer Down Handlers
  // -------------------------------------------------------------------------

  const handlePasteboardPointerDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    // Pan with Space+Drag or Middle-Mouse drag
    if (e.button === 1 || (e.button === 0 && spaceHeld)) {
      const scrollEl = scrollRef.current;
      if (!scrollEl) return;
      e.preventDefault();
      interactionRef.current = {
        kind: 'pan',
        startClientX: e.clientX,
        startClientY: e.clientY,
        startScrollLeft: scrollEl.scrollLeft,
        startScrollTop: scrollEl.scrollTop,
      };
      return;
    }

    if (e.button !== 0) return;

    const visioPt = clientToVisio(e.clientX, e.clientY);
    const hitChain = hitTestShapeChain(e.target, visioPt);
    const hitShape = hitChain ? hitChain[hitChain.length - 1] : null;
    const hitId = hitShape ? hitShape.id : null;

    if (formatPainterStyle !== null) {
      if (hitId !== null) {
        applyFormatPainterToShape(hitId);
      }
      return;
    }

    // Exit inline text edit when clicking elsewhere
    if (editingTextShapeId !== null) {
      if (
        e.target instanceof Element &&
        e.target.closest('[data-text-format-control="true"]')
      ) {
        return;
      }
      if (editingTextShapeId !== hitId) {
        setActiveTextSelection(null);
        setEditingTextShapeId(null);
      }
    }

    setSelectedGuideId(null);
    if (activeTool !== 'connectionPoint' && selectedConnectionPoint !== null) {
      selectConnectionPoint(null);
    }

    // Tool Dispatch
    if (activeTool === 'connector') {
      const glueThreshold = Math.max(snapOptions.threshold ?? 0.12, 0.2);
      const snapped = snapPoint(visioPt, page.shapes, {
        ...snapOptions,
        guides,
        snapConnectionPoints: true,
        gridSpacing: gridSpacingIn,
        threshold: glueThreshold,
      });
      const inheritedGlue =
        snapOptions.snapConnectionPoints !== false
          ? findInheritedConnectionGlueTarget(doc, visioPt, page.shapes, glueThreshold)
          : null;
      const resolvedGlue = snapped.glueTarget ?? inheritedGlue;
      const resolvedPoint = resolvedGlue ? resolvedGlue.point : snapped.point;
      interactionRef.current = {
        kind: 'drawConnector',
        begin: resolvedPoint,
        beginGlue: resolvedGlue ?? null,
        current: resolvedPoint,
        currentGlue: resolvedGlue ?? null,
      };
      setActiveGlueTarget(resolvedGlue ?? null);
      setConnectorPreview({ begin: resolvedPoint, end: resolvedPoint });
      return;
    }

    if (
      activeTool === 'rectangle' ||
      activeTool === 'ellipse' ||
      activeTool === 'line' ||
      activeTool === 'arc'
    ) {
      if (activeTool === 'line') {
        const glueThreshold = Math.max(snapOptions.threshold ?? 0.12, 0.2);
        const snapped = snapPoint(visioPt, page.shapes, {
          ...snapOptions,
          guides,
          snapConnectionPoints: true,
          gridSpacing: gridSpacingIn,
          threshold: glueThreshold,
        });
        const inheritedGlue =
          snapOptions.snapConnectionPoints !== false
            ? findInheritedConnectionGlueTarget(doc, visioPt, page.shapes, glueThreshold)
            : null;
        const resolvedGlue = snapped.glueTarget ?? inheritedGlue;
        const resolvedPoint = resolvedGlue ? resolvedGlue.point : snapped.point;
        interactionRef.current = {
          kind: 'drawShape',
          tool: 'line',
          start: resolvedPoint,
          current: resolvedPoint,
          startGlue: resolvedGlue ?? null,
          currentGlue: resolvedGlue ?? null,
        };
        setActiveGlueTarget(resolvedGlue ?? null);
        setDrawShapePreview({ tool: 'line', start: resolvedPoint, current: resolvedPoint });
      } else {
        const snapped = snapPoint(visioPt, page.shapes, {
          ...snapOptions,
          guides,
          snapConnectionPoints: false,
          gridSpacing: gridSpacingIn,
        });
        interactionRef.current = {
          kind: 'drawShape',
          tool: activeTool,
          start: snapped.point,
          current: snapped.point,
        };
        setDrawShapePreview({ tool: activeTool, start: snapped.point, current: snapped.point });
      }
      return;
    }

    if (activeTool === 'freeform') {
      interactionRef.current = { kind: 'drawFreeform', points: [visioPt] };
      setFreeformPreview([visioPt]);
      return;
    }

    if (activeTool === 'text' || activeTool === 'textBlock') {
      if (hitId !== null) {
        selectShapes([hitId]);
        setEditingTextShapeId(hitId);
        setActiveTool('pointer');
      } else {
        const snapped = snapPoint(visioPt, page.shapes, {
          ...snapOptions,
          guides,
          snapConnectionPoints: false,
          gridSpacing: gridSpacingIn,
        });
        interactionRef.current = {
          kind: 'drawShape',
          tool: 'text',
          start: snapped.point,
          current: snapped.point,
        };
        setDrawShapePreview({ tool: 'text', start: snapped.point, current: snapped.point });
      }
      return;
    }

    if (activeTool === 'connectionPoint') {
      if (hitChain && hitShape) {
        const snappedLocal = snapConnectionPointLocal(
          hitChain,
          visioPt,
          page.shapes,
          gridSpacingIn,
          doc,
        );
        if (snappedLocal) {
          const effSections = resolveEffectiveSections(doc, hitShape);
          const existing =
            effSections.Connection?.section ??
            Object.values(effSections).find((entry) => entry.section.name === 'Connection')?.section;
          const maxIndex = existing
            ? existing.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0)
            : 0;
          const nextIndex = maxIndex + 1;
          addConnectionPoint(hitShape.id, snappedLocal.x, snappedLocal.y);
          selectConnectionPoint({
            shapeId: hitShape.id,
            rowIndex: nextIndex,
            rowName: `Row_${nextIndex}`,
          });
          setStatusMessage('Added connection point.');
          setActiveTool('pointer');
        }
      } else {
        selectConnectionPoint(null);
      }
      return;
    }

    // Pointer Tool (with Visio 2-click Group sub-shape selection)
    if (hitChain && hitShape) {
      let targetChain = hitChain;
      let targetShape = hitShape;

      if (hitChain.length > 1) {
        const topGroup = hitChain[0];
        const selSet = new Set(selectedShapeIds);
        const groupActive = groupContainsId(topGroup, selSet);
        const isCtrlModifier = e.ctrlKey || e.metaKey;
        const alreadySelectedIdx = isCtrlModifier
          ? hitChain.findIndex((s) => selSet.has(s.id))
          : -1;
        if (alreadySelectedIdx >= 0) {
          // Ctrl/Cmd-drag duplication supercedes 2-click drill-down when an ancestor/member is already selected
          targetChain = hitChain.slice(0, alreadySelectedIdx + 1);
          targetShape = hitChain[alreadySelectedIdx];
        } else if (!groupActive) {
          // First click: select top-level Group
          targetChain = [topGroup];
          targetShape = topGroup;
        }
        // Second click (without Ctrl/Cmd): select deepest member
      }

      const targetId = targetShape.id;
      let nextSel = selectedShapeIds;
      if (e.shiftKey) {
        nextSel = selectedShapeIds.includes(targetId)
          ? selectedShapeIds.filter((id) => id !== targetId)
          : [...selectedShapeIds, targetId];
        selectShapes(nextSel);
      } else if (!selectedShapeIds.includes(targetId)) {
        nextSel = [targetId];
        selectShapes(nextSel);
      }

      if (!isConnectorShape(targetShape, doc) && !isDimensionShape(targetShape)) {
        const params = getShapeTransformParams(targetShape, doc);
        const parentMat =
          targetChain.length > 1
            ? getShapeLocalToPageMatrix(targetChain.slice(0, -1), doc)
            : null;
        const originPin = parentMat
          ? applyMatrix(parentMat, { x: params.pinX, y: params.pinY })
          : { x: params.pinX, y: params.pinY };
        const excludeIds = new Set(nextSel);
        if (targetChain.length > 1) {
          for (let i = 0; i < targetChain.length - 1; i += 1) {
            excludeIds.add(targetChain[i].id);
          }
        }
        interactionRef.current = {
          kind: 'move',
          mergeKey: `move-${Date.now()}`,
          startVisio: visioPt,
          startClientX: e.clientX,
          startClientY: e.clientY,
          originPin,
          lastDx: 0,
          lastDy: 0,
          moved: false,
          ctrlDrag: e.ctrlKey || e.metaKey,
          primaryId: targetId,
          excludeIds,
        };
      }
    } else {
      if (!e.shiftKey) {
        clearSelection();
      }
      interactionRef.current = {
        kind: 'marquee',
        startVisio: visioPt,
        additive: e.shiftKey,
      };
    }
  };

  const handleDoubleClick = (e: React.MouseEvent<HTMLDivElement>) => {
    const visioPt = clientToVisio(e.clientX, e.clientY);
    const hitChain = hitTestShapeChain(e.target, visioPt);
    if (hitChain && hitChain.length > 0) {
      const targetShape = hitChain[hitChain.length - 1];
      if (!isDimensionShape(targetShape)) {
        selectShapes([targetShape.id]);
        setEditingTextShapeId(targetShape.id);
      }
    }
  };

  const ensureShapeSheetOpen = useCallback(() => {
    if (!useEditorStore.getState().showShapeSheet) {
      toggleViewOption('showShapeSheet');
    }
  }, [toggleViewOption]);

  const handleStartResizeHandle = useCallback(
    (
      e: ReactPointerEvent<SVGElement>,
      shapeId: number,
      handle: ResizeHandleId,
    ) => {
      const chain = findShapeChain(page.shapes, shapeId);
      const shape = chain ? chain[chain.length - 1] : undefined;
      if (!shape) return;
      const params = getShapeTransformParams(shape, doc);
      interactionRef.current = {
        kind: 'resize',
        mergeKey: `resize-${shapeId}-${Date.now()}`,
        shapeId,
        handle,
        startVisio: clientToVisio(e.clientX, e.clientY),
        origPinX: params.pinX,
        origPinY: params.pinY,
        origW: params.width,
        origH: params.height,
        origAngle: params.angle,
        startedTx: false,
      };
    },
    [clientToVisio, doc, page.shapes],
  );

  const handleStartRotateHandle = useCallback(
    (_e: ReactPointerEvent<SVGElement>, shapeId: number) => {
      const chain = findShapeChain(page.shapes, shapeId);
      const shape = chain ? chain[chain.length - 1] : undefined;
      if (!shape) return;
      const params = getShapeTransformParams(shape, doc);
      interactionRef.current = {
        kind: 'rotate',
        mergeKey: `rotate-${shapeId}-${Date.now()}`,
        shapeId,
        center: { x: params.pinX, y: params.pinY },
        startedTx: false,
      };
    },
    [doc, page.shapes],
  );

  const handlePointerDownConnectionPoint = useCallback(
    (
      _e: ReactPointerEvent<SVGGElement>,
      shapeId: number,
      cp: ConnectionPointInPage,
    ) => {
      const rowKey = cp.rowName ?? cp.index;
      selectConnectionPoint({ shapeId, rowIndex: cp.index, rowName: cp.rowName });
      interactionRef.current = {
        kind: 'moveConnectionPoint',
        mergeKey: `cp-move-${shapeId}-${rowKey}-${Date.now()}`,
        shapeId,
        rowKey,
        rowIndex: cp.index,
        rowName: cp.rowName,
        startedTx: false,
      };
    },
    [selectConnectionPoint],
  );

  const handleContextMenuConnectionPoint = useCallback(
    (
      e: ReactMouseEvent<SVGGElement>,
      shapeId: number,
      cp: ConnectionPointInPage,
    ) => {
      e.preventDefault();
      e.stopPropagation();
      selectConnectionPoint({ shapeId, rowIndex: cp.index, rowName: cp.rowName });
      const rowKey = cp.rowName ?? cp.index;
      const chain = findShapeChain(page.shapes, shapeId);
      const shape = chain ? chain[chain.length - 1] : undefined;

      setContextMenu({
        x: e.clientX,
        y: e.clientY,
        items: [
          {
            id: 'cp-delete',
            label: 'Delete Connection Point',
            danger: true,
            icon: <Trash2 size={12} />,
            onSelect: () => deleteSelectedConnectionPoint(),
          },
          {
            id: 'cp-snap-midpoint',
            label: 'Snap to Nearest Edge Midpoint',
            disabled: !chain || !shape,
            onSelect: () => {
              if (!chain || !shape) return;
              const params = getShapeTransformParams(shape, doc);
              const curLocal = pageToShapeLocal(cp.point, chain, doc) ?? {
                x: params.width * 0.5,
                y: params.height * 0.5,
              };
              const midpoints: Point2D[] = [
                { x: params.width * 0.5, y: params.height }, // Top
                { x: params.width * 0.5, y: 0 }, // Bottom
                { x: 0, y: params.height * 0.5 }, // Left
                { x: params.width, y: params.height * 0.5 }, // Right
              ];
              let best = midpoints[0];
              let bestDist = Infinity;
              for (const m of midpoints) {
                const d = Math.hypot(m.x - curLocal.x, m.y - curLocal.y);
                if (d < bestDist) {
                  bestDist = d;
                  best = m;
                }
              }
              moveConnectionPoint(shapeId, rowKey, best.x, best.y);
            },
          },
          { id: 'cp-sep-1', separator: true },
          {
            id: 'cp-shapesheet',
            label: 'Show ShapeSheet',
            shortcut: 'Shift+F2',
            icon: <Table2 size={12} />,
            onSelect: ensureShapeSheetOpen,
          },
        ],
      });
    },
    [deleteSelectedConnectionPoint, doc, ensureShapeSheetOpen, moveConnectionPoint, page.shapes, selectConnectionPoint],
  );

  const handleStartConnectorHandle = useCallback(
    (
      _e: ReactPointerEvent<SVGElement>,
      shapeId: number,
      endpoint: 'begin' | 'end',
    ) => {
      interactionRef.current = {
        kind: 'connectorEndpoint',
        mergeKey: `conn-ep-${shapeId}-${endpoint}-${Date.now()}`,
        shapeId,
        endpoint,
        startedTx: false,
      };
    },
    [],
  );

  const handleStartConnectorSegment = useCallback(
    (
      _e: ReactPointerEvent<SVGElement>,
      shapeId: number,
      segmentIndex: number,
      orientation: 'horizontal' | 'vertical',
      waypoints: Point2D[],
    ) => {
      interactionRef.current = {
        kind: 'connectorSegment',
        mergeKey: `conn-seg-${shapeId}-${segmentIndex}-${Date.now()}`,
        shapeId,
        segmentIndex,
        orientation,
        startWaypoints: waypoints.map((pt) => ({ x: pt.x, y: pt.y })),
        startedTx: false,
      };
    },
    [],
  );

  const handleStartControlHandle = useCallback(
    (
      _e: ReactPointerEvent<SVGElement>,
      shapeId: number,
      rowIndex: number,
      rowName: string | undefined,
    ) => {
      interactionRef.current = {
        kind: 'control',
        mergeKey: `ctl-${shapeId}-${Date.now()}`,
        shapeId,
        rowKey: rowName ?? rowIndex,
        startedTx: false,
      };
    },
    [],
  );

  const handleStartConnectorTextDrag = useCallback(
    (
      e: ReactPointerEvent<SVGElement>,
      shapeId: number,
      mode: 'handle' | 'label',
    ) => {
      const curDoc = useEditorStore.getState().doc;
      const curPage = curDoc.pages.find((p) => p.id === useEditorStore.getState().activePageId);
      if (!curPage) return;
      const chain = findShapeChain(curPage.shapes, shapeId);
      if (!chain) return;
      const shape = chain[chain.length - 1];
      const anchor = computeConnectorTextAnchor(curDoc, shape, chain, connectorRoutes.get(shapeId));

      let controlRowKey: string | number | undefined;
      const txFormula = resolveShapeCell(curDoc, shape, 'TxtPinX')?.cell.formula ?? '';
      const namedCtlMatch = txFormula.match(/Controls\.([A-Za-z0-9_]+)\.X/i);
      const indexedCtlMatch = txFormula.match(/Controls\.X(\d+)/i);
      if (namedCtlMatch) {
        controlRowKey = namedCtlMatch[1];
      } else if (indexedCtlMatch) {
        controlRowKey = Number(indexedCtlMatch[1]);
      }

      let dragOffsetLocal: Point2D = { x: 0, y: 0 };
      if (mode === 'label') {
        const clickLocal = pageToShapeLocal(clientToVisio(e.clientX, e.clientY), chain, curDoc);
        const pinLocal = pageToShapeLocal(anchor.pinPage, chain, curDoc);
        if (clickLocal && pinLocal) {
          dragOffsetLocal = {
            x: clickLocal.x - pinLocal.x,
            y: clickLocal.y - pinLocal.y,
          };
        }
      }

      interactionRef.current = {
        kind: 'textPin',
        mergeKey: `txt-pin-${shapeId}-${Date.now()}`,
        shapeId,
        startClient: { x: e.clientX, y: e.clientY },
        dragOffsetLocal,
        controlRowKey,
        startedTx: false,
      };
    },
    [clientToVisio, connectorRoutes],
  );

  // -------------------------------------------------------------------------
  // Context Menus (Guide, Connector, 2-D Shape/Group, Empty Page)
  // -------------------------------------------------------------------------

  const ensureInspectorTab = (tab: 'shapeDetails') => {
    if (!useEditorStore.getState().showInspectorPane) {
      toggleViewOption('showInspectorPane');
    }
    setActiveInspectorTab(tab);
  };

  const handleGuideContextMenu = (e: ReactMouseEvent<SVGElement>, guideId: number) => {
    e.preventDefault();
    e.stopPropagation();
    setSelectedGuideId(guideId);
    setContextMenu({
      x: e.clientX,
      y: e.clientY,
      items: [
        {
          id: 'guide-delete',
          label: 'Delete Guide',
          danger: true,
          icon: <Trash2 size={12} />,
          onSelect: () => {
            deleteGuide(guideId);
            setSelectedGuideId(null);
          },
        },
        {
          id: 'guide-clear-all',
          label: 'Clear All Guides on Page',
          onSelect: () => {
            clearGuidesOnPage();
            setSelectedGuideId(null);
          },
        },
      ],
    });
  };

  const buildOrderSubmenu = (): ContextMenuItem[] => [
    {
      id: 'order-front',
      label: 'Bring to Front',
      onSelect: () => reorderSelectedShapes('front'),
    },
    {
      id: 'order-forward',
      label: 'Bring Forward',
      onSelect: () => reorderSelectedShapes('forward'),
    },
    {
      id: 'order-backward',
      label: 'Send Backward',
      onSelect: () => reorderSelectedShapes('backward'),
    },
    {
      id: 'order-back',
      label: 'Send to Back',
      onSelect: () => reorderSelectedShapes('back'),
    },
  ];

  const applyConnectorRouteStyle = (shapeId: number, style: RouteStyle) => {
    const routeCode = style === 'straight' ? '1' : style === 'curved' ? '2' : '16';
    const extCode = style === 'curved' ? '2' : '0';
    beginTransaction('Change Connector Style');
    updateShapeCell(shapeId, 'ShapeRouteStyle', routeCode, { unit: 'NUM', formula: routeCode });
    updateShapeCell(shapeId, 'ConLineRouteExt', extCode, { unit: 'NUM', formula: extCode });
    commitTransaction();
    setConnectorStyle(style);
  };

  const handleCanvasContextMenu = (e: ReactMouseEvent<HTMLElement>) => {
    e.preventDefault();
    // On macOS, Control + Left-Click / Control + Drag triggers `contextmenu` with ctrlKey=true and button!==2.
    // Suppress it so Control-Drag Duplication never pops up the right-click menu.
    if (
      (e.ctrlKey && e.button !== 2) ||
      (interactionRef.current?.kind === 'move' && interactionRef.current.ctrlDrag)
    ) {
      return;
    }
    const rawPt = clientToVisio(e.clientX, e.clientY);

    const hitChain = hitTestShapeChain(e.target, rawPt);
    let hitShape: VShape | null = null;
    if (hitChain && hitChain.length > 0) {
      for (let i = hitChain.length - 1; i >= 0; i -= 1) {
        if (selectedShapeIds.includes(hitChain[i].id)) {
          hitShape = hitChain[i];
          break;
        }
      }
      if (!hitShape) {
        hitShape = hitChain[0];
      }
    }

    // 0. Dimensioning Shape Context Menu
    if (hitShape && isDimensionShape(hitShape)) {
      const targetDim = hitShape;
      if (!selectedShapeIds.includes(targetDim.id)) {
        selectShapes([targetDim.id]);
      }

      const readDimProp = (rowName: string, fallback: string): string => {
        const resolved = resolveShapeCell(doc, targetDim, 'Value', 'Property', rowName);
        if (!resolved || resolved.origin === 'default') return fallback;
        return resolved.cell.value;
      };

      const setDimProp = (rowName: string, label: string, typeCode: number, rawVal: string, isStr: boolean) => {
        const propSec = targetDim.sheet.sections.Property;
        const exists = propSec?.rows.some((r) => !r.del && r.name === rowName);
        const unit = isStr ? 'STR' : 'NUM';
        const formula = isStr ? `"${rawVal}"` : rawVal;
        if (exists) {
          updateShapeCell(targetDim.id, 'Value', rawVal, {
            sectionKey: 'Property',
            rowKey: rowName,
            unit,
            formula,
          });
        } else {
          const nextIndex = propSec
            ? propSec.rows.reduce((m, r) => Math.max(m, r.index ?? 0), 0) + 1
            : 1;
          const row: VRow = {
            index: nextIndex,
            name: rowName,
            type: 'Row',
            cells: {
              Label: createCell('Label', label, { unit: 'STR' }),
              Type: createCell('Type', typeCode, { unit: 'NUM' }),
              Value: createCell('Value', isStr ? rawVal : Number(rawVal), {
                unit,
                formula,
              }),
            },
          };
          addSectionRow(targetDim.id, 'Property', row);
        }
      };

      const curUnits = readDimProp('Units', 'in').trim().toLowerCase();
      const curPrecision = readDimProp('Precision', '2').trim();
      const curShowUnitsRaw = readDimProp('ShowUnits', '1').trim().toLowerCase();
      const curShowUnits = curShowUnitsRaw !== '0' && curShowUnitsRaw !== 'false';
      const curOffset = readDimensionOffset(targetDim);

      setContextMenu({
        x: e.clientX,
        y: e.clientY,
        items: [
          { id: 'cut', label: 'Cut', shortcut: 'Ctrl+X', icon: <Scissors size={12} />, onSelect: cutSelectedShapes },
          { id: 'copy', label: 'Copy', shortcut: 'Ctrl+C', icon: <Copy size={12} />, onSelect: copySelectedShapes },
          {
            id: 'duplicate',
            label: 'Duplicate',
            shortcut: 'Ctrl+D',
            icon: <CopyPlus size={12} />,
            onSelect: duplicateSelectedShapes,
          },
          {
            id: 'delete',
            label: 'Delete',
            shortcut: 'Del',
            danger: true,
            icon: <Trash2 size={12} />,
            onSelect: deleteSelectedShapes,
          },
          { id: 'dim-sep-1', separator: true },
          {
            id: 'dim-units',
            label: 'Units',
            submenu: (['in', 'ft', 'ft-in', 'mm', 'cm', 'm'] as const).map((u) => ({
              id: `dim-u-${u}`,
              label: u,
              checked: curUnits === u,
              onSelect: () => setDimProp('Units', 'Units', 0, u, true),
            })),
          },
          {
            id: 'dim-precision',
            label: 'Precision',
            submenu: [
              { id: 'dim-p-0', label: '0', value: '0' },
              { id: 'dim-p-1', label: '0.0', value: '1' },
              { id: 'dim-p-2', label: '0.00', value: '2' },
              { id: 'dim-p-3', label: '0.000', value: '3' },
            ].map((p) => ({
              id: p.id,
              label: p.label,
              checked: curPrecision === p.value,
              onSelect: () => setDimProp('Precision', 'Precision', 2, p.value, false),
            })),
          },
          {
            id: 'dim-show-units',
            label: 'Show Unit Suffix',
            checked: curShowUnits,
            onSelect: () =>
              setDimProp('ShowUnits', 'Show Units', 3, curShowUnits ? '0' : '1', false),
          },
          {
            id: 'dim-flip',
            label: 'Flip Side',
            onSelect: () => {
              const flipped = -curOffset;
              const ctlSec = targetDim.sheet.sections.Control;
              const hasRow1 = ctlSec?.rows.some(
                (r) => !r.del && (r.name === 'Row_1' || r.index === 1),
              );
              if (hasRow1) {
                updateShapeCell(targetDim.id, 'Y', `${flipped.toFixed(4)} in`, {
                  sectionKey: 'Control',
                  rowKey: 'Row_1',
                  unit: 'IN',
                });
              } else {
                addSectionRow(targetDim.id, 'Control', {
                  index: 1,
                  name: 'Row_1',
                  type: 'Control',
                  cells: {
                    X: createCell('X', 0, { unit: 'IN', formula: '0 in' }),
                    Y: createCell('Y', flipped, {
                      unit: 'IN',
                      formula: `${flipped.toFixed(4)} in`,
                    }),
                  },
                });
              }
            },
          },
          { id: 'dim-sep-2', separator: true },
          {
            id: 'format-shape',
            label: 'Format Shape...',
            icon: <SlidersHorizontal size={12} />,
            onSelect: () => ensureInspectorTab('shapeDetails'),
          },
          {
            id: 'shape-data',
            label: 'Shape Data...',
            icon: <Database size={12} />,
            onSelect: () => ensureInspectorTab('shapeDetails'),
          },
          {
            id: 'show-shapesheet',
            label: 'Show ShapeSheet',
            shortcut: 'Shift+F2',
            icon: <Table2 size={12} />,
            onSelect: ensureShapeSheetOpen,
          },
          {
            id: 'protection',
            label: 'Protection...',
            icon: <Lock size={12} />,
            onSelect: () => setDialogOpen('protection', true),
          },
          {
            id: 'layers',
            label: 'Layers...',
            icon: <Layers size={12} />,
            onSelect: () => setDialogOpen('layers', true),
          },
        ],
      });
      return;
    }

    // 1. Connector Context Menu
    if (hitShape && isConnectorShape(hitShape, doc)) {
      const targetConnector = hitShape;
      if (!selectedShapeIds.includes(targetConnector.id)) {
        selectShapes([targetConnector.id]);
      }
      const currentStyle = getShapeRouteStyle(doc, targetConnector, connectorStyle);
      const endArrowCell = resolveShapeCell(doc, targetConnector, 'EndArrow')?.cell;
      const endArrowVal = endArrowCell?.numericValue ?? Number(endArrowCell?.value ?? 0);
      const hasEndArrow = Number.isFinite(endArrowVal) && endArrowVal !== 0;
      const hasCustomRoute = Boolean(
        targetConnector.sheet.sections.User?.rows.some(
          (r) => !r.del && r.name === 'RouteWaypoints' && r.cells.Value?.value,
        ),
      );
      const normPinFormula = (cell: { formula?: string } | undefined): string =>
        (cell?.formula ?? '').replace(/\s+/g, '').toLowerCase();
      const hasCustomTextPos =
        (targetConnector.sheet.cells.TxtPinX !== undefined &&
          normPinFormula(targetConnector.sheet.cells.TxtPinX) !== 'width*0.5') ||
        (targetConnector.sheet.cells.TxtPinY !== undefined &&
          normPinFormula(targetConnector.sheet.cells.TxtPinY) !== 'height*0.5');
      const currentRounding = getResolvedNumber(doc, targetConnector, 'Rounding', 0);
      const currentJumpCode = Math.round(
        getResolvedNumber(doc, targetConnector, 'ConLineJumpCode', 0),
      );
      const currentJumpStyle = Math.round(
        getResolvedNumber(doc, targetConnector, 'ConLineJumpStyle', 0),
      );
      const jumpsDisabled = currentJumpCode === 1;
      const jumpsAsGap = !jumpsDisabled && currentJumpStyle === 2;
      const jumpsAsArc = !jumpsDisabled && currentJumpStyle !== 2;

      const setConnectorRounding = (radiusIn: number) => {
        const val = `${radiusIn} in`;
        updateShapeCell(targetConnector.id, 'Rounding', val, {
          unit: 'IN',
          formula: val,
        });
      };

      const setConnectorJumpMode = (mode: 'arc' | 'gap' | 'none') => {
        beginTransaction('Change Line Jumps');
        if (mode === 'none') {
          updateShapeCell(targetConnector.id, 'ConLineJumpCode', '1', {
            unit: 'NUM',
            formula: '1',
          });
        } else {
          const styleVal = mode === 'gap' ? '2' : '0';
          updateShapeCell(targetConnector.id, 'ConLineJumpCode', '0', {
            unit: 'NUM',
            formula: '0',
          });
          updateShapeCell(targetConnector.id, 'ConLineJumpStyle', styleVal, {
            unit: 'NUM',
            formula: styleVal,
          });
        }
        commitTransaction();
      };

      setContextMenu({
        x: e.clientX,
        y: e.clientY,
        items: [
          { id: 'cut', label: 'Cut', shortcut: 'Ctrl+X', icon: <Scissors size={12} />, onSelect: cutSelectedShapes },
          { id: 'copy', label: 'Copy', shortcut: 'Ctrl+C', icon: <Copy size={12} />, onSelect: copySelectedShapes },
          {
            id: 'duplicate',
            label: 'Duplicate',
            shortcut: 'Ctrl+D',
            icon: <CopyPlus size={12} />,
            onSelect: duplicateSelectedShapes,
          },
          {
            id: 'delete',
            label: 'Delete',
            shortcut: 'Del',
            danger: true,
            icon: <Trash2 size={12} />,
            onSelect: deleteSelectedShapes,
          },
          { id: 'sep-1', separator: true },
          {
            id: 'edit-text',
            label: 'Edit Text',
            shortcut: 'F2',
            onSelect: () => setEditingTextShapeId(targetConnector.id),
          },
          {
            id: 'connector-style',
            label: 'Connector Style',
            submenu: [
              {
                id: 'style-orthogonal',
                label: 'Orthogonal / Right-Angle',
                checked: currentStyle === 'orthogonal',
                onSelect: () => applyConnectorRouteStyle(targetConnector.id, 'orthogonal'),
              },
              {
                id: 'style-straight',
                label: 'Straight',
                checked: currentStyle === 'straight',
                onSelect: () => applyConnectorRouteStyle(targetConnector.id, 'straight'),
              },
              {
                id: 'style-curved',
                label: 'Curved',
                checked: currentStyle === 'curved',
                onSelect: () => applyConnectorRouteStyle(targetConnector.id, 'curved'),
              },
            ],
          },
          {
            id: 'reset-route',
            label: 'Reset Connector Route',
            disabled: !hasCustomRoute,
            onSelect: () => resetConnectorRoute(targetConnector.id),
          },
          {
            id: 'reset-text-position',
            label: 'Reset Text Position',
            disabled: !hasCustomTextPos,
            onSelect: () => resetConnectorTextPosition(targetConnector.id),
          },
          {
            id: 'text-background',
            label: 'Text Background',
            submenu: [
              {
                id: 'text-bg-none',
                label: 'No Fill (Transparent)',
                onSelect: () => setSelectedTextBackground(null),
              },
              {
                id: 'text-bg-white',
                label: 'White Mask',
                onSelect: () => setSelectedTextBackground('#FFFFFF'),
              },
            ],
          },
          {
            id: 'corner-rounding',
            label: 'Corner Rounding',
            submenu: [
              {
                id: 'round-0',
                label: 'None (0")',
                checked: Math.abs(currentRounding - 0) < 0.005,
                onSelect: () => setConnectorRounding(0),
              },
              {
                id: 'round-0.06',
                label: '0.06"',
                checked: Math.abs(currentRounding - 0.06) < 0.005,
                onSelect: () => setConnectorRounding(0.06),
              },
              {
                id: 'round-0.125',
                label: '0.125"',
                checked: Math.abs(currentRounding - 0.125) < 0.005,
                onSelect: () => setConnectorRounding(0.125),
              },
              {
                id: 'round-0.25',
                label: '0.25"',
                checked: Math.abs(currentRounding - 0.25) < 0.005,
                onSelect: () => setConnectorRounding(0.25),
              },
              {
                id: 'round-0.5',
                label: '0.5"',
                checked: Math.abs(currentRounding - 0.5) < 0.005,
                onSelect: () => setConnectorRounding(0.5),
              },
            ],
          },
          {
            id: 'line-jumps',
            label: 'Line Jumps',
            submenu: [
              {
                id: 'jump-arc',
                label: "Arc ('u' bump)",
                checked: jumpsAsArc,
                onSelect: () => setConnectorJumpMode('arc'),
              },
              {
                id: 'jump-gap',
                label: 'Gap',
                checked: jumpsAsGap,
                onSelect: () => setConnectorJumpMode('gap'),
              },
              {
                id: 'jump-none',
                label: 'None',
                checked: jumpsDisabled,
                onSelect: () => setConnectorJumpMode('none'),
              },
            ],
          },
          {
            id: 'reverse-dir',
            label: 'Reverse Direction',
            onSelect: reverseSelectedConnectors,
          },
          {
            id: 'toggle-end-arrow',
            label: 'Toggle End Arrow',
            checked: hasEndArrow,
            onSelect: () => {
              const nextVal = hasEndArrow ? '0' : '4';
              updateShapeCell(targetConnector.id, 'EndArrow', nextVal, {
                unit: 'NUM',
                formula: nextVal,
              });
            },
          },
          { id: 'sep-2', separator: true },
          {
            id: 'format-shape',
            label: 'Format Shape...',
            icon: <SlidersHorizontal size={12} />,
            onSelect: () => ensureInspectorTab('shapeDetails'),
          },
          {
            id: 'show-shapesheet',
            label: 'Show ShapeSheet',
            shortcut: 'Shift+F2',
            icon: <Table2 size={12} />,
            onSelect: ensureShapeSheetOpen,
          },
          {
            id: 'order',
            label: 'Order',
            submenu: buildOrderSubmenu(),
          },
          {
            id: 'protection',
            label: 'Protection...',
            icon: <Lock size={12} />,
            onSelect: () => setDialogOpen('protection', true),
          },
          {
            id: 'layers',
            label: 'Layers...',
            icon: <Layers size={12} />,
            onSelect: () => setDialogOpen('layers', true),
          },
        ],
      });
      return;
    }

    // 2. 2-D Shape / Group Context Menu
    if (hitShape) {
      const targetShape = hitShape;
      const effectiveSelectedIds = selectedShapeIds.includes(targetShape.id)
        ? selectedShapeIds
        : [targetShape.id];
      if (!selectedShapeIds.includes(targetShape.id)) {
        selectShapes(effectiveSelectedIds);
      }
      const isMulti = effectiveSelectedIds.length >= 2;
      const hasGroupSelected = effectiveSelectedIds.some(
        (id) => {
          const c = findShapeChain(page.shapes, id);
          return c && c[c.length - 1]?.type === 'Group';
        },
      );

      const actionGroups = collectShapeActionGroups(doc, targetShape, hitChain ?? undefined);

      const mapActionGroupItems = (group: ShapeActionGroup): ContextMenuItem[] => {
        const result: ContextMenuItem[] = [];
        group.actions.forEach((item, idx) => {
          if (result.length > 0 && item.beginGroup) {
            result.push({ id: `action-sep-${group.ownerShapeId}-${idx}`, separator: true });
          }
          result.push({
            id: `action-${group.ownerShapeId}-${idx}`,
            label: item.label,
            checked: item.checked,
            disabled: item.disabled,
            onSelect: () => executeShapeAction(group.ownerShapeId, item.rowKey),
          });
        });
        return result;
      };

      const actionItems: ContextMenuItem[] =
        actionGroups.length > 0 ? mapActionGroupItems(actionGroups[0]) : [];
      const extraActionSubmenus: ContextMenuItem[] = actionGroups.slice(1).map((group) => ({
        id: `action-group-${group.ownerShapeId}`,
        label: group.ownerShapeName,
        submenu: mapActionGroupItems(group),
      }));
      const leadingActionItems: ContextMenuItem[] = [...actionItems, ...extraActionSubmenus];

      const items: ContextMenuItem[] = [
        ...(leadingActionItems.length > 0
          ? [...leadingActionItems, { id: 'actions-sep', separator: true } satisfies ContextMenuItem]
          : []),
        { id: 'cut', label: 'Cut', shortcut: 'Ctrl+X', icon: <Scissors size={12} />, onSelect: cutSelectedShapes },
        { id: 'copy', label: 'Copy', shortcut: 'Ctrl+C', icon: <Copy size={12} />, onSelect: copySelectedShapes },
        {
          id: 'duplicate',
          label: 'Duplicate',
          shortcut: 'Ctrl+D',
          icon: <CopyPlus size={12} />,
          onSelect: duplicateSelectedShapes,
        },
        {
          id: 'delete',
          label: 'Delete',
          shortcut: 'Del',
          danger: true,
          icon: <Trash2 size={12} />,
          onSelect: deleteSelectedShapes,
        },
        { id: 'sep-1', separator: true },
        {
          id: 'edit-text',
          label: 'Edit Text',
          shortcut: 'F2',
          onSelect: () => setEditingTextShapeId(targetShape.id),
        },
        {
          id: 'format-painter',
          label: 'Format Painter',
          icon: <Paintbrush size={12} />,
          onSelect: startFormatPainter,
        },
        {
          id: 'format-shape',
          label: 'Format Shape...',
          icon: <SlidersHorizontal size={12} />,
          onSelect: () => ensureInspectorTab('shapeDetails'),
        },
        {
          id: 'shape-data',
          label: 'Shape Data...',
          icon: <Database size={12} />,
          onSelect: () => ensureInspectorTab('shapeDetails'),
        },
        {
          id: 'show-shapesheet',
          label: 'Show ShapeSheet',
          shortcut: 'Shift+F2',
          icon: <Table2 size={12} />,
          onSelect: ensureShapeSheetOpen,
        },
        { id: 'sep-2', separator: true },
        {
          id: 'order',
          label: 'Order',
          submenu: buildOrderSubmenu(),
        },
        {
          id: 'rotate-flip',
          label: 'Rotate / Flip',
          submenu: [
            {
              id: 'rotate-cw',
              label: 'Rotate 90° CW',
              icon: <RotateCw size={12} />,
              onSelect: () => rotateSelectedShapes90('cw'),
            },
            {
              id: 'rotate-ccw',
              label: 'Rotate 90° CCW',
              icon: <RotateCcw size={12} />,
              onSelect: () => rotateSelectedShapes90('ccw'),
            },
            {
              id: 'flip-h',
              label: 'Flip Horizontal',
              icon: <FlipHorizontal2 size={12} />,
              onSelect: () => flipSelectedShapes('x'),
            },
            {
              id: 'flip-v',
              label: 'Flip Vertical',
              icon: <FlipVertical2 size={12} />,
              onSelect: () => flipSelectedShapes('y'),
            },
          ],
        },
      ];

      if (isMulti) {
        items.push({
          id: 'align',
          label: 'Align',
          submenu: [
            { id: 'align-left', label: 'Left', onSelect: () => alignSelectedShapes('left') },
            { id: 'align-center', label: 'Center', onSelect: () => alignSelectedShapes('center') },
            { id: 'align-right', label: 'Right', onSelect: () => alignSelectedShapes('right') },
            { id: 'align-top', label: 'Top', onSelect: () => alignSelectedShapes('top') },
            { id: 'align-middle', label: 'Middle', onSelect: () => alignSelectedShapes('middle') },
            { id: 'align-bottom', label: 'Bottom', onSelect: () => alignSelectedShapes('bottom') },
          ],
        });
        items.push({
          id: 'operations',
          label: 'Operations',
          submenu: [
            { id: 'op-union', label: 'Union', onSelect: () => applyBooleanOp('union') },
            { id: 'op-combine', label: 'Combine', onSelect: () => applyBooleanOp('combine') },
            { id: 'op-fragment', label: 'Fragment', onSelect: () => applyBooleanOp('fragment') },
            { id: 'op-intersect', label: 'Intersect', onSelect: () => applyBooleanOp('intersect') },
            { id: 'op-subtract', label: 'Subtract', onSelect: () => applyBooleanOp('subtract') },
          ],
        });
      }

      items.push(
        {
          id: 'group',
          label: 'Group',
          shortcut: 'Ctrl+G',
          icon: <Group size={12} />,
          disabled: !isMulti,
          onSelect: groupSelectedShapes,
        },
        {
          id: 'ungroup',
          label: 'Ungroup',
          shortcut: 'Ctrl+Shift+U',
          icon: <Ungroup size={12} />,
          disabled: !hasGroupSelected,
          onSelect: ungroupSelectedShapes,
        },
        {
          id: 'add-to-stencil',
          label: 'Add to Custom Stencil',
          onSelect: () => {
            const existing = useEditorStore.getState().stencils.find((st) => !st.readOnly);
            const target = existing ?? createCustomStencil('My Shapes');
            addSelectedShapeToStencil(target.id);
          },
        },
        { id: 'sep-3', separator: true },
        {
          id: 'protection',
          label: 'Protection...',
          icon: <Lock size={12} />,
          onSelect: () => setDialogOpen('protection', true),
        },
        {
          id: 'layers',
          label: 'Layers...',
          icon: <Layers size={12} />,
          onSelect: () => setDialogOpen('layers', true),
        },
      );

      setContextMenu({ x: e.clientX, y: e.clientY, items });
      return;
    }

    // 3. Empty Page / Pasteboard Context Menu
    const insertShapeAtCursor = (
      kind: 'rectangle' | 'ellipse' | 'textbox' | 'callout' | 'container',
    ) => {
      const id = getNextShapeId(page);
      if (kind === 'rectangle') {
        addShape(
          createShape({
            id,
            name: `Rectangle.${id}`,
            pinX: rawPt.x,
            pinY: rawPt.y,
            width: 1.5,
            height: 0.9,
            fillForegnd: '#E1ECFA',
            lineColor: '#2B579A',
            lineWeightPt: 1,
            geometry: 'rect',
          }),
        );
      } else if (kind === 'ellipse') {
        addShape(
          createShape({
            id,
            name: `Ellipse.${id}`,
            pinX: rawPt.x,
            pinY: rawPt.y,
            width: 1.4,
            height: 0.9,
            fillForegnd: '#E1ECFA',
            lineColor: '#2B579A',
            lineWeightPt: 1,
            geometry: 'ellipse',
          }),
        );
      } else if (kind === 'textbox') {
        pendingNewTextShapeIdRef.current = id;
        addShape(
          createShape({
            id,
            name: `Text.${id}`,
            pinX: rawPt.x,
            pinY: rawPt.y,
            width: 1.6,
            height: 0.45,
            text: '',
            cells: {
              FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
              LinePattern: createCell('LinePattern', 0, { unit: 'NUM' }),
            },
          }),
        );
        setEditingTextShapeId(id);
      } else if (kind === 'callout') {
        addShape(
          createShape({
            id,
            name: `Callout.${id}`,
            pinX: rawPt.x,
            pinY: rawPt.y,
            width: 1.9,
            height: 0.85,
            fillForegnd: '#FEF3C7',
            lineColor: '#B45309',
            lineWeightPt: 1,
            text: 'Callout note',
          }),
        );
      } else {
        const container = createShape({
          id,
          name: `Container.${id}`,
          pinX: rawPt.x,
          pinY: rawPt.y,
          width: 3.4,
          height: 2.2,
          fillForegnd: '#F8FAFC',
          lineColor: '#64748B',
          lineWeightPt: 1.25,
          text: 'Container',
        });
        container.sheet.cells.FillForegndTrans = createCell('FillForegndTrans', 0.2, { unit: 'NUM' });
        container.sheet.cells.VerticalAlign = createCell('VerticalAlign', 0, { unit: 'NUM' });
        addShape(container);
      }
    };

    setContextMenu({
      x: e.clientX,
      y: e.clientY,
      items: [
        {
          id: 'paste-here',
          label: 'Paste Here',
          shortcut: 'Ctrl+V',
          icon: <ClipboardPaste size={12} />,
          disabled: clipboard.length === 0,
          onSelect: () => pasteShapes(rawPt),
        },
        {
          id: 'select-all',
          label: 'Select All',
          shortcut: 'Ctrl+A',
          onSelect: selectAllShapes,
        },
        { id: 'sep-1', separator: true },
        {
          id: 'insert-shape',
          label: 'Insert Shape Here',
          submenu: [
            { id: 'ins-rect', label: 'Rectangle', onSelect: () => insertShapeAtCursor('rectangle') },
            { id: 'ins-ellipse', label: 'Ellipse', onSelect: () => insertShapeAtCursor('ellipse') },
            { id: 'ins-text', label: 'Text Box', onSelect: () => insertShapeAtCursor('textbox') },
            { id: 'ins-callout', label: 'Callout', onSelect: () => insertShapeAtCursor('callout') },
            { id: 'ins-container', label: 'Container', onSelect: () => insertShapeAtCursor('container') },
          ],
        },
        {
          id: 'add-h-guide',
          label: 'Add Horizontal Guide Here',
          onSelect: () => addGuide('horizontal', Number(rawPt.y.toFixed(4))),
        },
        {
          id: 'add-v-guide',
          label: 'Add Vertical Guide Here',
          onSelect: () => addGuide('vertical', Number(rawPt.x.toFixed(4))),
        },
        { id: 'sep-2', separator: true },
        {
          id: 'view-grid',
          label: 'Show Grid',
          checked: showGrid,
          onSelect: () => toggleViewOption('showGrid'),
        },
        {
          id: 'view-rulers',
          label: 'Show Rulers',
          checked: showRulers,
          onSelect: () => toggleViewOption('showRulers'),
        },
        {
          id: 'view-guides',
          label: 'Show Guides',
          checked: showGuides,
          onSelect: () => toggleViewOption('showGuides'),
        },
        {
          id: 'view-conn-pts',
          label: 'Show Connection Points',
          checked: showConnectionPoints,
          onSelect: () => toggleViewOption('showConnectionPoints'),
        },
        {
          id: 'view-page-breaks',
          label: 'Show Page Breaks',
          checked: showPageBreaks,
          onSelect: () => toggleViewOption('showPageBreaks'),
        },
        {
          id: 'view-page-margins',
          label: 'Show Page Margins',
          checked: showPageMargins,
          onSelect: () => toggleViewOption('showPageMargins'),
        },
        {
          id: 'fit-page',
          label: 'Fit Page',
          shortcut: 'Ctrl+Shift+W',
          onSelect: () => {
            const el = scrollRef.current;
            if (el) {
              fitPageToViewport(el.clientWidth, el.clientHeight);
            }
          },
        },
        {
          id: 'zoom-100',
          label: 'Zoom 100%',
          onSelect: () => setZoom(1),
        },
        { id: 'sep-3', separator: true },
        {
          id: 'page-setup',
          label: 'Page Setup...',
          icon: <FileSpreadsheet size={12} />,
          onSelect: () => setDialogOpen('pageSetup', true),
        },
        {
          id: 'show-pagesheet',
          label: 'Show PageSheet',
          icon: <Table2 size={12} />,
          onSelect: () => {
            clearSelection();
            ensureShapeSheetOpen();
          },
        },
      ],
    });
  };

  // -------------------------------------------------------------------------
  // HTML5 Drag & Drop (Stencils + OS Visio Files)
  // -------------------------------------------------------------------------

  const handleDragOver = (e: DragEvent<HTMLDivElement>) => {
    if (hasMasterPayload(e.dataTransfer) || hasFilePayload(e.dataTransfer)) {
      e.preventDefault();
      e.dataTransfer.dropEffect = 'copy';
      if (hasFilePayload(e.dataTransfer)) {
        setIsDragOverFile(true);
      }
    }
  };

  const handleDragLeave = () => {
    setIsDragOverFile(false);
  };

  const handleDrop = async (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragOverFile(false);

    // 1. Stencil Master drop
    const masterRaw = e.dataTransfer.getData('application/x-openvisio-master');
    if (masterRaw) {
      try {
        const parsed = JSON.parse(masterRaw) as { stencilId?: string; masterId?: number };
        if (typeof parsed.stencilId === 'string' && typeof parsed.masterId === 'number') {
          const master =
            parsed.stencilId === '__document__'
              ? doc.masters[parsed.masterId]
              : stencils
                  .find((s) => s.id === parsed.stencilId)
                  ?.masters.find((m) => m.id === parsed.masterId);
          if (master) {
            const rawPt = clientToVisio(e.clientX, e.clientY);
            const snapped = snapPoint(rawPt, page.shapes, {
              ...snapOptions,
              guides,
              snapConnectionPoints: false,
              gridSpacing: gridSpacingIn,
            });
            dropMaster(master, snapped.point.x, snapped.point.y);
            setStatusMessage(`Dropped "${master.name}".`);
            return;
          }
        }
      } catch {
        setStatusMessage('Failed to drop master shape.');
      }
      return;
    }

    // 2. OS File drop (.vsdx / .vsd / .vssx / etc.)
    const files = Array.from(e.dataTransfer.files);
    if (files.length > 0) {
      const file = files[0];
      const dotIdx = file.name.lastIndexOf('.');
      const ext = dotIdx >= 0 ? file.name.slice(dotIdx).toLowerCase() : '';
      if (!SUPPORTED_DROP_EXT.has(ext)) {
        setStatusMessage(`Unsupported file type "${ext}". Drop a Visio file (.vsdx, .vsd, .vssx, .vstx).`);
        return;
      }
      try {
        const buffer = await file.arrayBuffer();
        await openFileBytes(new Uint8Array(buffer), file.name);
        setStatusMessage(`Opened ${file.name}`);
      } catch {
        setStatusMessage(`Failed to open ${file.name}`);
      }
    }
  };

  // -------------------------------------------------------------------------
  // Ruler Ticks Calculation
  // -------------------------------------------------------------------------

  const scaleFactor = drawingScale / pageScale;
  const rulerSpec = detectPageRulerSpec(page);
  const pxPerScaleUnit =
    SCREEN_DPI * zoom * (rulerSpec.inchesPerUnit / (scaleFactor > 0 ? scaleFactor : 1));
  const tickStep = chooseNiceStep(pxPerScaleUnit);

  const topTicks = useMemo(() => {
    const startVal = Math.floor((-rulerMetrics.originScreenX / pxPerScaleUnit - tickStep) / tickStep) * tickStep;
    const endVal =
      Math.ceil(((rulerMetrics.width - rulerMetrics.originScreenX) / pxPerScaleUnit + tickStep) / tickStep) * tickStep;
    const ticks: Array<{ val: number; x: number }> = [];
    for (let v = startVal; v <= endVal && ticks.length < 200; v += tickStep) {
      ticks.push({
        val: Number(v.toFixed(4)),
        x: rulerMetrics.originScreenX + v * pxPerScaleUnit,
      });
    }
    return ticks;
  }, [rulerMetrics.originScreenX, rulerMetrics.width, pxPerScaleUnit, tickStep]);

  const leftTicks = useMemo(() => {
    const startVal =
      Math.floor(((rulerMetrics.originScreenY - rulerMetrics.height) / pxPerScaleUnit - tickStep) / tickStep) *
      tickStep;
    const endVal = Math.ceil((rulerMetrics.originScreenY / pxPerScaleUnit + tickStep) / tickStep) * tickStep;
    const ticks: Array<{ val: number; y: number }> = [];
    for (let v = startVal; v <= endVal && ticks.length < 200; v += tickStep) {
      ticks.push({
        val: Number(v.toFixed(4)),
        y: rulerMetrics.originScreenY - v * pxPerScaleUnit,
      });
    }
    return ticks;
  }, [rulerMetrics.originScreenY, rulerMetrics.height, pxPerScaleUnit, tickStep]);

  const cursorRulerX =
    cursorVisio !== null ? rulerMetrics.originScreenX + cursorVisio.x * SCREEN_DPI * zoom : null;
  const cursorRulerY =
    cursorVisio !== null ? rulerMetrics.originScreenY - cursorVisio.y * SCREEN_DPI * zoom : null;

  const isConnectorDragging =
    interactionRef.current?.kind === 'drawConnector' ||
    interactionRef.current?.kind === 'connectorEndpoint';

  // Connector Preview Path
  const connectorPreviewPath = useMemo(() => {
    if (!connectorPreview) return null;
    const pts = routeConnector(connectorPreview.begin, connectorPreview.end, {
      style: connectorStyle,
    });
    return buildRoutedConnectorSvgPath(pts, {
      style: connectorStyle,
      mapPoint: (pt) => visioToScreen(pt.x, pt.y, pageH, zoom),
      cornerRadius: 0,
    });
  }, [connectorPreview, connectorStyle, pageH, zoom]);

  const canvasCursor = spaceHeld
    ? 'grab'
    : isCtrlDuplicating || formatPainterStyle !== null
      ? 'copy'
      : activeTool === 'connector' ||
          activeTool === 'rectangle' ||
          activeTool === 'ellipse' ||
          activeTool === 'line' ||
          activeTool === 'arc' ||
          activeTool === 'freeform' ||
          activeTool === 'connectionPoint'
        ? 'crosshair'
        : activeTool === 'text' || activeTool === 'textBlock'
          ? 'text'
          : 'default';

  const unitLabel = rulerSpec.label;

  return (
    <div
      className="relative flex flex-1 flex-col overflow-hidden bg-[#E6E6E6] select-none"
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      {/* File Drag-Over Visual Cue */}
      {isDragOverFile && (
        <div className="pointer-events-none absolute inset-0 z-40 flex items-center justify-center border-2 border-dashed border-[#2B579A] bg-[#2B579A]/10">
          <div className="rounded bg-white px-4 py-2 text-[12px] font-semibold text-[#2B579A] shadow-md">
            Drop Visio file (.vsdx, .vsd, .vssx, .vstx) to open
          </div>
        </div>
      )}

      {/* Top Ruler Strip (20px) */}
      {showRulers && (
        <div className="no-print flex h-5 shrink-0 border-b border-[#C8C6C4] bg-[#F3F2F1]">
          <div
            title="Drawing ruler units"
            className="flex w-5 shrink-0 items-center justify-center border-r border-[#C8C6C4] bg-[#EDEBE9] text-[9px] font-medium text-[#605E5C]"
          >
            {unitLabel}
          </div>
          <svg
            ref={topRulerRef}
            className="h-5 flex-1 cursor-ns-resize bg-[#F3F2F1]"
            onPointerDown={(e) => {
              if (e.button !== 0) return;
              e.stopPropagation();
              const pt = clientToVisio(e.clientX, e.clientY);
              interactionRef.current = {
                kind: 'guideNew',
                orientation: 'horizontal',
                position: pt.y,
              };
              setGuidePreview({ orientation: 'horizontal', position: pt.y });
            }}
          >
            {topTicks.map((t) => (
              <g key={t.val}>
                <line x1={t.x} y1={11} x2={t.x} y2={20} stroke="#8A8886" strokeWidth={0.8} />
                <line
                  x1={t.x + (tickStep * pxPerScaleUnit) / 2}
                  y1={15}
                  x2={t.x + (tickStep * pxPerScaleUnit) / 2}
                  y2={20}
                  stroke="#A19F9D"
                  strokeWidth={0.6}
                />
                <text
                  x={t.x + 2}
                  y={10}
                  fill="#605E5C"
                  fontSize={8.5}
                  fontFamily="Segoe UI, sans-serif"
                >
                  {t.val}
                </text>
              </g>
            ))}
            {cursorRulerX !== null && (
              <line
                x1={cursorRulerX}
                y1={0}
                x2={cursorRulerX}
                y2={20}
                stroke="#2B579A"
                strokeWidth={1}
              />
            )}
          </svg>
        </div>
      )}

      {/* Left Ruler + Scrollable Pasteboard */}
      <div className="flex flex-1 overflow-hidden">
        {showRulers && (
          <svg
            ref={leftRulerRef}
            className="no-print w-5 shrink-0 cursor-ew-resize border-r border-[#C8C6C4] bg-[#F3F2F1]"
            onPointerDown={(e) => {
              if (e.button !== 0) return;
              e.stopPropagation();
              const pt = clientToVisio(e.clientX, e.clientY);
              interactionRef.current = {
                kind: 'guideNew',
                orientation: 'vertical',
                position: pt.x,
              };
              setGuidePreview({ orientation: 'vertical', position: pt.x });
            }}
          >
            {leftTicks.map((t) => (
              <g key={t.val}>
                <line x1={11} y1={t.y} x2={20} y2={t.y} stroke="#8A8886" strokeWidth={0.8} />
                <line
                  x1={15}
                  y1={t.y - (tickStep * pxPerScaleUnit) / 2}
                  x2={20}
                  y2={t.y - (tickStep * pxPerScaleUnit) / 2}
                  stroke="#A19F9D"
                  strokeWidth={0.6}
                />
                <text
                  x={9}
                  y={t.y - 2}
                  fill="#605E5C"
                  fontSize={8.5}
                  fontFamily="Segoe UI, sans-serif"
                  textAnchor="end"
                  transform={`rotate(-90 9 ${t.y - 2})`}
                >
                  {t.val}
                </text>
              </g>
            ))}
            {cursorRulerY !== null && (
              <line
                x1={0}
                y1={cursorRulerY}
                x2={20}
                y2={cursorRulerY}
                stroke="#2B579A"
                strokeWidth={1}
              />
            )}
          </svg>
        )}

        <main
          ref={scrollRef}
          className="relative flex-1 overflow-auto bg-[#E6E6E6]"
          style={{ cursor: canvasCursor }}
          onPointerDown={handlePasteboardPointerDown}
          onDoubleClick={handleDoubleClick}
          onContextMenu={handleCanvasContextMenu}
        >
          <div
            style={{
              minWidth: '100%',
              minHeight: '100%',
              width: widthPx + PASTEBOARD_PAD * 2,
              height: heightPx + PASTEBOARD_PAD * 2,
              display: 'grid',
              placeItems: 'center',
              boxSizing: 'border-box',
              padding: PASTEBOARD_PAD,
            }}
          >
            <div
              ref={pageRef}
              style={{ width: widthPx, height: heightPx }}
              className="relative shrink-0 bg-white shadow-[0_2px_10px_rgba(0,0,0,0.16)]"
            >
            <svg
              width={widthPx}
              height={heightPx}
              viewBox={`0 0 ${widthPx} ${heightPx}`}
              className="block overflow-visible"
            >
              <defs>
                <pattern
                  id={`visio-grid-${page.id}`}
                  width={dynamicGrid.majorStepPx}
                  height={dynamicGrid.majorStepPx}
                  patternUnits="userSpaceOnUse"
                >
                  {Array.from(
                    { length: Math.max(0, dynamicGrid.subdivisionsPerMajor - 1) },
                    (_, i) => {
                      const pos = (i + 1) * dynamicGrid.minorStepPx;
                      return (
                        <path
                          key={`minor-${i}`}
                          d={`M ${pos} 0 L ${pos} ${dynamicGrid.majorStepPx} M 0 ${pos} L ${dynamicGrid.majorStepPx} ${pos}`}
                          fill="none"
                          stroke="#EFEFEF"
                          strokeWidth="0.75"
                        />
                      );
                    },
                  )}
                  <path
                    d={`M ${dynamicGrid.majorStepPx} 0 L 0 0 0 ${dynamicGrid.majorStepPx}`}
                    fill="none"
                    stroke="#D8D6D4"
                    strokeWidth="1"
                  />
                </pattern>
              </defs>

              {/* Grid & Page Margin White Border */}
              {(() => {
                const readMargin = (cell: { numericValue?: number; value?: string } | undefined) => {
                  const v =
                    typeof cell?.numericValue === 'number' && Number.isFinite(cell.numericValue)
                      ? cell.numericValue
                      : cell?.value !== undefined
                        ? Number(cell.value)
                        : 0.25;
                  return Number.isFinite(v) ? Math.max(0, v) : 0.25;
                };
                const mLeftPx = readMargin(page.sheet.cells.PageLeftMargin) * SCREEN_DPI * zoom;
                const mRightPx = readMargin(page.sheet.cells.PageRightMargin) * SCREEN_DPI * zoom;
                const mTopPx = readMargin(page.sheet.cells.PageTopMargin) * SCREEN_DPI * zoom;
                const mBottomPx = readMargin(page.sheet.cells.PageBottomMargin) * SCREEN_DPI * zoom;
                const gridW = widthPx - mLeftPx - mRightPx;
                const gridH = heightPx - mTopPx - mBottomPx;
                const hasVisibleMargin =
                  showPageMargins &&
                  gridW > 4 &&
                  gridH > 4 &&
                  (mLeftPx > 0.5 || mRightPx > 0.5 || mTopPx > 0.5 || mBottomPx > 0.5);
                return (
                  <>
                    {showGrid && (
                      <rect
                        x={hasVisibleMargin ? mLeftPx : 0}
                        y={hasVisibleMargin ? mTopPx : 0}
                        width={hasVisibleMargin ? gridW : widthPx}
                        height={hasVisibleMargin ? gridH : heightPx}
                        fill={`url(#visio-grid-${page.id})`}
                        pointerEvents="none"
                      />
                    )}
                    <rect
                      x={0.5}
                      y={0.5}
                      width={widthPx - 1}
                      height={heightPx - 1}
                      fill="none"
                      stroke="#BDBBB8"
                      strokeWidth={1}
                      pointerEvents="none"
                      className="no-print"
                    />
                    {hasVisibleMargin && (
                      <rect
                        x={mLeftPx + 0.5}
                        y={mTopPx + 0.5}
                        width={gridW - 1}
                        height={gridH - 1}
                        fill="none"
                        stroke="#C8C6C4"
                        strokeWidth={1}
                        pointerEvents="none"
                        className="no-print"
                      />
                    )}
                  </>
                );
              })()}

              {/* Print Tiling Page Breaks */}
              {tilingPlan && (
                <g className="no-print" pointerEvents="none">
                  <rect
                    x={0.5}
                    y={0.5}
                    width={widthPx - 1}
                    height={heightPx - 1}
                    fill="none"
                    stroke="#8A8886"
                    strokeDasharray="6 4"
                    strokeWidth={1}
                  />
                  {tilingPlan.verticalBreaks.map((xb, idx) => {
                    const p = visioToScreen(xb, 0, pageH, zoom);
                    return (
                      <line
                        key={`vb-${idx}`}
                        x1={p.x}
                        y1={0}
                        x2={p.x}
                        y2={heightPx}
                        stroke="#8A8886"
                        strokeDasharray="6 4"
                        strokeWidth={1}
                      />
                    );
                  })}
                  {tilingPlan.horizontalBreaks.map((yb, idx) => {
                    const p = visioToScreen(0, yb, pageH, zoom);
                    return (
                      <line
                        key={`hb-${idx}`}
                        x1={0}
                        y1={p.y}
                        x2={widthPx}
                        y2={p.y}
                        stroke="#8A8886"
                        strokeDasharray="6 4"
                        strokeWidth={1}
                      />
                    );
                  })}
                  {tilingPlan.tiles.length > 1 &&
                    tilingPlan.tiles.map((tile) => {
                      const pos = visioToScreen(
                        tile.contentX + 0.12,
                        tile.contentY + tile.contentHeight - 0.16,
                        pageH,
                        zoom,
                      );
                      return (
                        <text
                          key={`tn-${tile.pageNumber}`}
                          x={pos.x}
                          y={pos.y}
                          fill="#8A8886"
                          fontSize={10}
                          fontFamily="Segoe UI, sans-serif"
                        >
                          {tile.pageNumber}
                        </text>
                      );
                    })}
                </g>
              )}

              {/* Guides (Cyan dashed lines #00A4EF) */}
              {showGuides &&
                guides.map((g) => {
                  const isSel = selectedGuideId === g.id;
                  if (g.orientation === 'horizontal') {
                    const y = visioToScreen(0, g.position, pageH, zoom).y;
                    return (
                      <g key={`guide-${g.id}`} className="no-print">
                        <line
                          x1={-PASTEBOARD_PAD}
                          y1={y}
                          x2={widthPx + PASTEBOARD_PAD}
                          y2={y}
                          stroke={isSel ? '#0078D4' : '#00A4EF'}
                          strokeWidth={isSel ? 1.5 : 1}
                          strokeDasharray="5 3"
                          pointerEvents="none"
                        />
                        <line
                          x1={-PASTEBOARD_PAD}
                          y1={y}
                          x2={widthPx + PASTEBOARD_PAD}
                          y2={y}
                          stroke="transparent"
                          strokeWidth={8}
                          style={{ cursor: 'ns-resize' }}
                          onContextMenu={(e) => handleGuideContextMenu(e, g.id)}
                          onPointerDown={(e) => {
                            if (e.button !== 0) return;
                            e.stopPropagation();
                            setSelectedGuideId(g.id);
                            interactionRef.current = {
                              kind: 'guideMove',
                              guideId: g.id,
                              orientation: 'horizontal',
                              position: g.position,
                            };
                          }}
                        />
                      </g>
                    );
                  }
                  const x = visioToScreen(g.position, 0, pageH, zoom).x;
                  return (
                    <g key={`guide-${g.id}`} className="no-print">
                      <line
                        x1={x}
                        y1={-PASTEBOARD_PAD}
                        x2={x}
                        y2={heightPx + PASTEBOARD_PAD}
                        stroke={isSel ? '#0078D4' : '#00A4EF'}
                        strokeWidth={isSel ? 1.5 : 1}
                        strokeDasharray="5 3"
                        pointerEvents="none"
                      />
                      <line
                        x1={x}
                        y1={-PASTEBOARD_PAD}
                        x2={x}
                        y2={heightPx + PASTEBOARD_PAD}
                        stroke="transparent"
                        strokeWidth={8}
                        style={{ cursor: 'ew-resize' }}
                        onContextMenu={(e) => handleGuideContextMenu(e, g.id)}
                        onPointerDown={(e) => {
                          if (e.button !== 0) return;
                          e.stopPropagation();
                          setSelectedGuideId(g.id);
                          interactionRef.current = {
                            kind: 'guideMove',
                            guideId: g.id,
                            orientation: 'vertical',
                            position: g.position,
                          };
                        }}
                      />
                    </g>
                  );
                })}

              {/* Guide drag-out preview */}
              {guidePreview &&
                (guidePreview.orientation === 'horizontal' ? (
                  <line
                    x1={-PASTEBOARD_PAD}
                    y1={visioToScreen(0, guidePreview.position, pageH, zoom).y}
                    x2={widthPx + PASTEBOARD_PAD}
                    y2={visioToScreen(0, guidePreview.position, pageH, zoom).y}
                    stroke="#00A4EF"
                    strokeWidth={1.2}
                    strokeDasharray="5 3"
                    pointerEvents="none"
                  />
                ) : (
                  <line
                    x1={visioToScreen(guidePreview.position, 0, pageH, zoom).x}
                    y1={-PASTEBOARD_PAD}
                    x2={visioToScreen(guidePreview.position, 0, pageH, zoom).x}
                    y2={heightPx + PASTEBOARD_PAD}
                    stroke="#00A4EF"
                    strokeWidth={1.2}
                    strokeDasharray="5 3"
                    pointerEvents="none"
                  />
                ))}

              {/* Shapes & Background Pages */}
              <ShapeRenderer
                doc={doc}
                page={page}
                zoom={zoom}
                selectedShapeIds={selectedShapeIds}
                editingTextShapeId={editingTextShapeId}
                activeTool={activeTool}
                showConnectionPoints={showConnectionPoints}
                isConnectorDragging={isConnectorDragging}
                activeGlueTarget={activeGlueTarget}
                selectedConnectionPoint={selectedConnectionPoint}
                onPointerDownConnectionPoint={handlePointerDownConnectionPoint}
                onContextMenuConnectionPoint={handleContextMenuConnectionPoint}
              />

              {/* Live Draw Connector Preview */}
              {connectorPreviewPath && (
                <path
                  d={connectorPreviewPath}
                  fill="none"
                  stroke="#2B579A"
                  strokeWidth={1.5}
                  strokeDasharray="4 3"
                  pointerEvents="none"
                />
              )}

              {/* Live Draw Shape Preview */}
              {drawShapePreview &&
                (() => {
                  const p1 = visioToScreen(
                    drawShapePreview.start.x,
                    drawShapePreview.start.y,
                    pageH,
                    zoom,
                  );
                  const p2 = visioToScreen(
                    drawShapePreview.current.x,
                    drawShapePreview.current.y,
                    pageH,
                    zoom,
                  );
                  if (drawShapePreview.tool === 'text') {
                    return (
                      <rect
                        x={Math.min(p1.x, p2.x)}
                        y={Math.min(p1.y, p2.y)}
                        width={Math.abs(p2.x - p1.x)}
                        height={Math.abs(p2.y - p1.y)}
                        fill="rgba(43, 87, 154, 0.06)"
                        stroke="#2B579A"
                        strokeWidth={1.25}
                        strokeDasharray="4 3"
                        pointerEvents="none"
                      />
                    );
                  }
                  if (drawShapePreview.tool === 'rectangle') {
                    return (
                      <rect
                        x={Math.min(p1.x, p2.x)}
                        y={Math.min(p1.y, p2.y)}
                        width={Math.abs(p2.x - p1.x)}
                        height={Math.abs(p2.y - p1.y)}
                        fill="#E1ECFA"
                        fillOpacity={0.55}
                        stroke="#2B579A"
                        strokeWidth={1.2}
                        strokeDasharray="4 2"
                        pointerEvents="none"
                      />
                    );
                  }
                  if (drawShapePreview.tool === 'ellipse') {
                    return (
                      <ellipse
                        cx={(p1.x + p2.x) * 0.5}
                        cy={(p1.y + p2.y) * 0.5}
                        rx={Math.abs(p2.x - p1.x) * 0.5}
                        ry={Math.abs(p2.y - p1.y) * 0.5}
                        fill="#E1ECFA"
                        fillOpacity={0.55}
                        stroke="#2B579A"
                        strokeWidth={1.2}
                        strokeDasharray="4 2"
                        pointerEvents="none"
                      />
                    );
                  }
                  if (drawShapePreview.tool === 'arc') {
                    const mx = (p1.x + p2.x) * 0.5;
                    const my = (p1.y + p2.y) * 0.5;
                    const dx = p2.x - p1.x;
                    const dy = p2.y - p1.y;
                    const dist = Math.hypot(dx, dy) || 1;
                    const cx = mx + (dy / dist) * dist * 0.28;
                    const cy = my - (dx / dist) * dist * 0.28;
                    return (
                      <path
                        d={`M ${p1.x} ${p1.y} Q ${cx} ${cy} ${p2.x} ${p2.y}`}
                        fill="none"
                        stroke="#2B579A"
                        strokeWidth={1.5}
                        strokeDasharray="4 2"
                        pointerEvents="none"
                      />
                    );
                  }
                  return (
                    <line
                      x1={p1.x}
                      y1={p1.y}
                      x2={p2.x}
                      y2={p2.y}
                      stroke="#2B579A"
                      strokeWidth={1.5}
                      strokeDasharray="4 2"
                      pointerEvents="none"
                    />
                  );
                })()}

              {/* Freeform Preview */}
              {freeformPreview && freeformPreview.length > 1 && (
                <polyline
                  points={freeformPreview
                    .map((p) => {
                      const s = visioToScreen(p.x, p.y, pageH, zoom);
                      return `${s.x},${s.y}`;
                    })
                    .join(' ')}
                  fill="none"
                  stroke="#2B579A"
                  strokeWidth={1.5}
                  pointerEvents="none"
                />
              )}

              {/* Selection Box, Resize/Rotate/Control/Connector Handles, Dynamic Guides, Marquee */}
              <SelectionOverlay
                doc={doc}
                page={page}
                zoom={zoom}
                selectedShapeIds={selectedShapeIds}
                dynamicGuides={dynamicGuides}
                activeGlueTarget={activeGlueTarget}
                marqueeRect={marqueeRect}
                connectorRoutes={connectorRoutes}
                onStartResizeHandle={handleStartResizeHandle}
                onStartRotateHandle={handleStartRotateHandle}
                onStartConnectorHandle={handleStartConnectorHandle}
                onStartConnectorSegment={handleStartConnectorSegment}
                onStartControlHandle={handleStartControlHandle}
                onStartConnectorTextDrag={handleStartConnectorTextDrag}
                onDoubleClickShape={(shapeId) => {
                  selectShapes([shapeId]);
                  setEditingTextShapeId(shapeId);
                }}
              />
            </svg>

            {/* Inline HTML Text Editor Overlay */}
            {editingTextShapeId !== null && (
              <InlineTextEditor
                doc={doc}
                page={page}
                shapeId={editingTextShapeId}
                zoom={zoom}
                connectorRoutes={connectorRoutes}
                viewportWidthPx={widthPx}
                viewportHeightPx={heightPx}
                onCommit={(shapeId, text) => {
                  const isEmptyNew =
                    pendingNewTextShapeIdRef.current === shapeId && text.trim().length === 0;
                  if (pendingNewTextShapeIdRef.current === shapeId) {
                    pendingNewTextShapeIdRef.current = null;
                  }
                  if (isEmptyNew) {
                    const st = useEditorStore.getState();
                    if (st.undoLabel?.startsWith('Add Shape')) {
                      st.undo();
                    } else {
                      st.selectShapes([shapeId]);
                      st.deleteSelectedShapes();
                    }
                  } else {
                    updateShapeText(shapeId, text);
                  }
                  setActiveTextSelection(null);
                  setEditingTextShapeId(null);
                }}
                onCommitRuns={(shapeId, runs) => {
                  const plain = runs.map((r) => r.text).join('');
                  const isEmptyNew =
                    pendingNewTextShapeIdRef.current === shapeId && plain.trim().length === 0;
                  if (pendingNewTextShapeIdRef.current === shapeId) {
                    pendingNewTextShapeIdRef.current = null;
                  }
                  if (isEmptyNew) {
                    const st = useEditorStore.getState();
                    if (st.undoLabel?.startsWith('Add Shape')) {
                      st.undo();
                    } else {
                      st.selectShapes([shapeId]);
                      st.deleteSelectedShapes();
                    }
                  } else {
                    updateShapeRichText(shapeId, runs);
                  }
                  setActiveTextSelection(null);
                  setEditingTextShapeId(null);
                }}
                onCancel={() => {
                  const pendingId = pendingNewTextShapeIdRef.current;
                  if (pendingId !== null && pendingId === editingTextShapeId) {
                    pendingNewTextShapeIdRef.current = null;
                    const st = useEditorStore.getState();
                    if (st.undoLabel?.startsWith('Add Shape')) {
                      st.undo();
                    } else {
                      st.selectShapes([pendingId]);
                      st.deleteSelectedShapes();
                    }
                  }
                  setActiveTextSelection(null);
                  setEditingTextShapeId(null);
                }}
              />
            )}
          </div>
          </div>
        </main>
      </div>

      {contextMenu && (
        <ContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          items={contextMenu.items}
          onClose={() => setContextMenu(null)}
        />
      )}
    </div>
  );
}
