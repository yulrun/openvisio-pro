import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type FocusEvent as ReactFocusEvent,
  type KeyboardEvent,
  type PointerEvent,
} from 'react';
import {
  computeDimensionGeometry,
  isDimensionShape,
} from '@/core/document/dimensions';
import {
  applyMatrix,
  findShapeChain,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
  type Point2D,
  type Rect2D,
} from '@/core/geometry/transforms';
import type { DynamicGuide, GlueTarget } from '@/core/geometry/snapGlue';
import { resolveEffectiveSections } from '@/core/shapesheet/inheritance';
import {
  getCharStyleSummaryAtRange,
  getNormalizedTextRuns,
  getPlainTextFromRuns,
  updateRichTextPreservingRuns,
  type CharFormatPatch,
} from '@/core/shapesheet/richText';
import { SCREEN_DPI, visioToScreen } from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VPage, VShape, VTextRun } from '@/types/visio';
import {
  computeConnectorTextAnchor,
  computeConnectorTextBounds,
  getConnectorEndpoints,
  getResolvedBoolean,
  getResolvedNonDefaultNumber,
  getShapeDisplayText,
  isConnectorShape,
  resolveShapeTextStyle,
  resolveVisioColor,
  resolveVisioFontFamily,
  type ConnectorRouteData,
} from '@/components/Canvas/ShapeRenderer';

export type ResizeHandleId = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

export interface SelectionOverlayProps {
  doc: VDocument;
  page: VPage;
  zoom: number;
  selectedShapeIds: readonly number[];
  dynamicGuides: readonly DynamicGuide[];
  activeGlueTarget: GlueTarget | null;
  marqueeRect: Rect2D | null;
  connectorRoutes?: ReadonlyMap<number, ConnectorRouteData>;
  onStartResizeHandle: (
    e: PointerEvent<SVGElement>,
    shapeId: number,
    handle: ResizeHandleId,
  ) => void;
  onStartRotateHandle: (e: PointerEvent<SVGElement>, shapeId: number) => void;
  onStartConnectorHandle: (
    e: PointerEvent<SVGElement>,
    shapeId: number,
    endpoint: 'begin' | 'end',
  ) => void;
  onStartConnectorSegment?: (
    e: PointerEvent<SVGElement>,
    shapeId: number,
    segmentIndex: number,
    orientation: 'horizontal' | 'vertical',
    waypoints: Point2D[],
  ) => void;
  onStartControlHandle: (
    e: PointerEvent<SVGElement>,
    shapeId: number,
    rowIndex: number,
    rowName: string | undefined,
  ) => void;
  onStartConnectorTextDrag?: (
    e: PointerEvent<SVGElement>,
    shapeId: number,
    mode: 'handle' | 'label',
  ) => void;
  onDoubleClickShape?: (shapeId: number) => void;
}

const RESIZE_CURSORS: Record<ResizeHandleId, string> = {
  nw: 'nwse-resize',
  n: 'ns-resize',
  ne: 'nesw-resize',
  e: 'ew-resize',
  se: 'nwse-resize',
  s: 'ns-resize',
  sw: 'nesw-resize',
  w: 'ew-resize',
};

function getHandleLocalPos(handle: ResizeHandleId, width: number, height: number): Point2D {
  switch (handle) {
    case 'nw':
      return { x: 0, y: height };
    case 'n':
      return { x: width * 0.5, y: height };
    case 'ne':
      return { x: width, y: height };
    case 'e':
      return { x: width, y: height * 0.5 };
    case 'se':
      return { x: width, y: 0 };
    case 's':
      return { x: width * 0.5, y: 0 };
    case 'sw':
      return { x: 0, y: 0 };
    case 'w':
      return { x: 0, y: height * 0.5 };
  }
}

function SelectionOverlayImpl({
  doc,
  page,
  zoom,
  selectedShapeIds,
  dynamicGuides,
  activeGlueTarget,
  marqueeRect,
  connectorRoutes,
  onStartResizeHandle,
  onStartRotateHandle,
  onStartConnectorHandle,
  onStartConnectorSegment,
  onStartControlHandle,
  onStartConnectorTextDrag,
  onDoubleClickShape,
}: SelectionOverlayProps) {
  const pageHeight = page.sheet.cells.PageHeight?.numericValue ?? 11;
  const toScreen = (pt: Point2D) => visioToScreen(pt.x, pt.y, pageHeight, zoom);

  const selectedChains = selectedShapeIds
    .map((id) => findShapeChain(page.shapes, id))
    .filter((chain): chain is VShape[] => chain !== null && chain.length > 0);

  const renderParentGroupOutline = (chain: VShape[]) => {
    if (chain.length <= 1) return null;
    const topGroup = chain[0];
    const gParams = getShapeTransformParams(topGroup, doc);
    const gMat = getShapeLocalToPageMatrix([topGroup], doc);
    const gBL = toScreen(applyMatrix(gMat, { x: 0, y: 0 }));
    const gBR = toScreen(applyMatrix(gMat, { x: gParams.width, y: 0 }));
    const gTR = toScreen(applyMatrix(gMat, { x: gParams.width, y: gParams.height }));
    const gTL = toScreen(applyMatrix(gMat, { x: 0, y: gParams.height }));
    return (
      <polygon
        key={`parent-group-outline-${topGroup.id}`}
        points={`${gBL.x},${gBL.y} ${gBR.x},${gBR.y} ${gTR.x},${gTR.y} ${gTL.x},${gTL.y}`}
        fill="none"
        stroke="#605E5C"
        strokeWidth={1}
        strokeDasharray="3 3"
        pointerEvents="none"
      />
    );
  };

  const renderSingleSelection = (chain: VShape[]) => {
    const shape = chain[chain.length - 1];
    const parentOutline = renderParentGroupOutline(chain);
    const parentMatrix =
      chain.length > 1 ? getShapeLocalToPageMatrix(chain.slice(0, -1), doc) : null;

    // 1-D Dimensioning Shape Handles (Begin / End + Yellow Diamond Offset Handle)
    if (isDimensionShape(shape)) {
      const localEp = getConnectorEndpoints(doc, shape);
      const dimGeom = computeDimensionGeometry(
        doc,
        page,
        shape,
        parentMatrix
          ? {
              begin: applyMatrix(parentMatrix, localEp.begin),
              end: applyMatrix(parentMatrix, localEp.end),
            }
          : undefined,
      );
      const bScreen = toScreen(dimGeom.begin);
      const eScreen = toScreen(dimGeom.end);
      const cScreen = toScreen(dimGeom.controlPoint);
      const beginGlued = page.connects.some(
        (c) => c.fromSheet === shape.id && c.fromCell === 'BeginX',
      );
      const endGlued = page.connects.some(
        (c) => c.fromSheet === shape.id && c.fromCell === 'EndX',
      );
      const beginLocked = getResolvedBoolean(doc, shape, 'LockBegin');
      const endLocked = getResolvedBoolean(doc, shape, 'LockEnd');
      const noCtlHandles = getResolvedBoolean(doc, shape, 'NoCtlHandles');
      const isDatum = dimGeom.kind === 'datum';

      return (
        <g key={`sel-dim-${shape.id}`}>
          {parentOutline}

          {/* Begin Handle: Red square if glued, Green circle if unglued */}
          {!beginLocked &&
            (beginGlued ? (
              <rect
                x={bScreen.x - 5}
                y={bScreen.y - 5}
                width={10}
                height={10}
                fill="#D13438"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'begin');
                }}
              />
            ) : (
              <circle
                cx={bScreen.x}
                cy={bScreen.y}
                r={5}
                fill="#107C10"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'begin');
                }}
              />
            ))}

          {/* End Handle (omitted for datum point dimensions) */}
          {!isDatum &&
            !endLocked &&
            (endGlued ? (
              <rect
                x={eScreen.x - 5}
                y={eScreen.y - 5}
                width={10}
                height={10}
                fill="#D13438"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'end');
                }}
              />
            ) : (
              <circle
                cx={eScreen.x}
                cy={eScreen.y}
                r={5}
                fill="#107C10"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'end');
                }}
              />
            ))}

          {/* Yellow Diamond Offset Control Handle */}
          {!noCtlHandles && (
            <polygon
              points={`${cScreen.x},${cScreen.y - 5.5} ${cScreen.x + 5.5},${cScreen.y} ${cScreen.x},${cScreen.y + 5.5} ${cScreen.x - 5.5},${cScreen.y}`}
              fill="#FFD700"
              stroke="#7A5C00"
              strokeWidth={1.2}
              style={{ cursor: 'pointer' }}
              onPointerDown={(e) => {
                e.stopPropagation();
                onStartControlHandle(e, shape.id, 1, 'Row_1');
              }}
            >
              <title>Drag to adjust dimension offset</title>
            </polygon>
          )}
        </g>
      );
    }

    // 1-D Connector Endpoint Handles
    if (isConnectorShape(shape, doc)) {
      const localEp = getConnectorEndpoints(doc, shape);
      const begin = parentMatrix
        ? applyMatrix(parentMatrix, localEp.begin)
        : localEp.begin;
      const end = parentMatrix
        ? applyMatrix(parentMatrix, localEp.end)
        : localEp.end;
      const bScreen = toScreen(begin);
      const eScreen = toScreen(end);
      const beginGlued = page.connects.some(
        (c) => c.fromSheet === shape.id && c.fromCell === 'BeginX',
      );
      const endGlued = page.connects.some(
        (c) => c.fromSheet === shape.id && c.fromCell === 'EndX',
      );
      const beginLocked = getResolvedBoolean(doc, shape, 'LockBegin');
      const endLocked = getResolvedBoolean(doc, shape, 'LockEnd');
      const lockVtxEdit = getResolvedBoolean(doc, shape, 'LockVtxEdit');
      const route = connectorRoutes?.get(shape.id);
      const canSlideSegments =
        !lockVtxEdit &&
        Boolean(onStartConnectorSegment) &&
        route?.style === 'orthogonal' &&
        route.waypoints.length >= 2;

      const canDragText =
        !getResolvedBoolean(doc, shape, 'LockTextEdit') &&
        !getResolvedBoolean(doc, shape, 'HideText') &&
        getShapeDisplayText(shape, doc).length > 0 &&
        Boolean(onStartConnectorTextDrag);
      const textAnchor = canDragText
        ? computeConnectorTextAnchor(doc, shape, chain, route)
        : null;
      const textBounds =
        textAnchor && canDragText
          ? computeConnectorTextBounds(
              doc,
              shape,
              textAnchor.widthIn,
              textAnchor.heightIn,
              zoom,
              textAnchor.hasExplicitPin,
            )
          : null;
      const textCenterScreen = textAnchor ? toScreen(textAnchor.centerPage) : null;
      const textAngleDeg = textAnchor ? -(textAnchor.angleRad * 180) / Math.PI : 0;

      return (
        <g key={`sel-conn-${shape.id}`} data-shape-id={shape.id}>
          {parentOutline}

          {/* Draggable Connector Text Label Box & Yellow Diamond Handle */}
          {canDragText &&
            textAnchor &&
            textBounds &&
            textCenterScreen &&
            onStartConnectorTextDrag && (() => {
              const boxX = textBounds.x - 2;
              const boxY = textBounds.y - 2;
              const boxW = textBounds.width + 4;
              const boxH = textBounds.height + 4;
              const hx = boxX + boxW * 0.5;
              const hy = boxY + boxH + 6;
              return (
                <g
                  transform={`translate(${textCenterScreen.x.toFixed(2)}, ${textCenterScreen.y.toFixed(2)}) rotate(${textAngleDeg.toFixed(2)})`}
                >
                  <rect
                    data-shape-id={shape.id}
                    x={boxX}
                    y={boxY}
                    width={boxW}
                    height={boxH}
                    rx={2}
                    fill="transparent"
                    stroke="#0078D4"
                    strokeWidth={1}
                    strokeDasharray="3 2"
                    style={{ cursor: 'move' }}
                    onPointerDown={(e) => {
                      if (e.button !== 0) return;
                      e.stopPropagation();
                      onStartConnectorTextDrag(e, shape.id, 'label');
                    }}
                    onDoubleClick={(e) => {
                      e.stopPropagation();
                      onDoubleClickShape?.(shape.id);
                    }}
                  >
                    <title>Drag to move label; double-click to edit text</title>
                  </rect>
                  <polygon
                    points={`${hx},${hy - 5.5} ${hx + 5.5},${hy} ${hx},${hy + 5.5} ${hx - 5.5},${hy}`}
                    fill="#FFD700"
                    stroke="#7A5C00"
                    strokeWidth={1.2}
                    style={{ cursor: 'grab' }}
                    onPointerDown={(e) => {
                      if (e.button !== 0) return;
                      e.stopPropagation();
                      onStartConnectorTextDrag(e, shape.id, 'handle');
                    }}
                  >
                    <title>Drag to move line label</title>
                  </polygon>
                </g>
              );
            })()}

          {/* Draggable Orthogonal Bend Segment Hit-Lines & Midpoint Pill Handles */}
          {canSlideSegments &&
            route &&
            onStartConnectorSegment &&
            route.waypoints.slice(0, -1).map((a, idx) => {
              const b = route.waypoints[idx + 1];
              const isHoriz = Math.abs(b.y - a.y) < 1e-4 && Math.abs(b.x - a.x) >= 1e-4;
              const isVert = Math.abs(b.x - a.x) < 1e-4 && Math.abs(b.y - a.y) >= 1e-4;
              if (!isHoriz && !isVert) return null;

              const sa = toScreen(a);
              const sb = toScreen(b);
              const segLenPx = Math.hypot(sb.x - sa.x, sb.y - sa.y);
              if (segLenPx < 12) return null;

              const orientation: 'horizontal' | 'vertical' = isHoriz ? 'horizontal' : 'vertical';
              const cursor = orientation === 'horizontal' ? 'ns-resize' : 'ew-resize';
              const midX = (sa.x + sb.x) * 0.5;
              const midY = (sa.y + sb.y) * 0.5;
              const pillW = isHoriz ? 12 : 6;
              const pillH = isHoriz ? 6 : 12;

              const handlePointerDown = (e: PointerEvent<SVGElement>) => {
                if (e.button !== 0) return;
                e.stopPropagation();
                onStartConnectorSegment(
                  e,
                  shape.id,
                  idx,
                  orientation,
                  route.waypoints.map((pt) => ({ x: pt.x, y: pt.y })),
                );
              };

              return (
                <g key={`seg-${shape.id}-${idx}`} data-shape-id={shape.id}>
                  <line
                    data-shape-id={shape.id}
                    x1={sa.x}
                    y1={sa.y}
                    x2={sb.x}
                    y2={sb.y}
                    stroke="transparent"
                    strokeWidth={12}
                    strokeLinecap="round"
                    style={{ cursor }}
                    onPointerDown={handlePointerDown}
                    onDoubleClick={(e) => {
                      e.stopPropagation();
                      onDoubleClickShape?.(shape.id);
                    }}
                  />
                  <rect
                    data-shape-id={shape.id}
                    x={midX - pillW * 0.5}
                    y={midY - pillH * 0.5}
                    width={pillW}
                    height={pillH}
                    rx={3}
                    fill="#FFFFFF"
                    stroke="#0078D4"
                    strokeWidth={1.5}
                    style={{ cursor }}
                    onPointerDown={handlePointerDown}
                    onDoubleClick={(e) => {
                      e.stopPropagation();
                      onDoubleClickShape?.(shape.id);
                    }}
                  >
                    <title>Drag to move {orientation} segment; double-click to edit text</title>
                  </rect>
                </g>
              );
            })}

          {/* Begin Handle: Red square if glued, Green circle if unglued */}
          {!beginLocked &&
            (beginGlued ? (
              <rect
                x={bScreen.x - 5}
                y={bScreen.y - 5}
                width={10}
                height={10}
                fill="#D13438"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'begin');
                }}
              />
            ) : (
              <circle
                cx={bScreen.x}
                cy={bScreen.y}
                r={5}
                fill="#107C10"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'begin');
                }}
              />
            ))}

          {/* End Handle: Red square if glued, Green circle if unglued */}
          {!endLocked &&
            (endGlued ? (
              <rect
                x={eScreen.x - 5}
                y={eScreen.y - 5}
                width={10}
                height={10}
                fill="#D13438"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'end');
                }}
              />
            ) : (
              <circle
                cx={eScreen.x}
                cy={eScreen.y}
                r={5}
                fill="#107C10"
                stroke="#FFFFFF"
                strokeWidth={1.25}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => {
                  e.stopPropagation();
                  onStartConnectorHandle(e, shape.id, 'end');
                }}
              />
            ))}
        </g>
      );
    }

    // 2-D Shape Selection Frame + 8 Resize Handles + Rotation Lollipop + Control Diamonds
    const params = getShapeTransformParams(shape, doc);
    const matrix = getShapeLocalToPageMatrix(chain, doc);
    const lockWidth = getResolvedBoolean(doc, shape, 'LockWidth');
    const lockHeight = getResolvedBoolean(doc, shape, 'LockHeight');
    const lockRotate = getResolvedBoolean(doc, shape, 'LockRotate');
    const noObjHandles = getResolvedBoolean(doc, shape, 'NoObjHandles');
    const noCtlHandles = getResolvedBoolean(doc, shape, 'NoCtlHandles');

    const pBL = toScreen(applyMatrix(matrix, { x: 0, y: 0 }));
    const pBR = toScreen(applyMatrix(matrix, { x: params.width, y: 0 }));
    const pTR = toScreen(applyMatrix(matrix, { x: params.width, y: params.height }));
    const pTL = toScreen(applyMatrix(matrix, { x: 0, y: params.height }));

    const topMid = toScreen(applyMatrix(matrix, { x: params.width * 0.5, y: params.height }));
    const centerPage = applyMatrix(matrix, { x: params.width * 0.5, y: params.height * 0.5 });
    const centerScreen = toScreen(centerPage);
    let outX = topMid.x - centerScreen.x;
    let outY = topMid.y - centerScreen.y;
    const outLen = Math.hypot(outX, outY);
    if (outLen > 1e-4) {
      outX /= outLen;
      outY /= outLen;
    } else {
      outX = 0;
      outY = -1;
    }
    const rotHandlePt = { x: topMid.x + outX * 22, y: topMid.y + outY * 22 };

    const handleIds: ResizeHandleId[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

    // Control handles (including Master-inherited Control sections)
    const effectiveSections = !noCtlHandles ? resolveEffectiveSections(doc, shape) : null;
    const controlSection = effectiveSections
      ? (effectiveSections.Control?.section ??
         Object.values(effectiveSections).find((entry) => entry.section.name === 'Control')
           ?.section)
      : undefined;
    const controlRows = controlSection
      ? controlSection.rows.filter((r) => !r.del)
      : [];

    return (
      <g key={`sel-2d-${shape.id}`}>
        {parentOutline}

        {/* Oriented Visio Green dashed bounding box */}
        <polygon
          points={`${pBL.x},${pBL.y} ${pBR.x},${pBR.y} ${pTR.x},${pTR.y} ${pTL.x},${pTL.y}`}
          fill="none"
          stroke="#107C10"
          strokeWidth={1.15}
          strokeDasharray="4 2.5"
          pointerEvents="none"
        />

        {/* Rotation Lollipop Handle */}
        {!noObjHandles && !lockRotate && (
          <g>
            <line
              x1={topMid.x}
              y1={topMid.y}
              x2={rotHandlePt.x}
              y2={rotHandlePt.y}
              stroke="#107C10"
              strokeWidth={1.1}
              pointerEvents="none"
            />
            <circle
              cx={rotHandlePt.x}
              cy={rotHandlePt.y}
              r={5}
              fill="#FFFFFF"
              stroke="#107C10"
              strokeWidth={1.3}
              style={{ cursor: 'grab' }}
              onPointerDown={(e) => {
                e.stopPropagation();
                onStartRotateHandle(e, shape.id);
              }}
            />
            <path
              d={`M ${rotHandlePt.x - 2.3} ${rotHandlePt.y} A 2.3 2.3 0 1 1 ${rotHandlePt.x + 1.8} ${rotHandlePt.y - 1.5}`}
              fill="none"
              stroke="#107C10"
              strokeWidth={1}
              pointerEvents="none"
            />
          </g>
        )}

        {/* 8 Resize Handles */}
        {!noObjHandles &&
          handleIds.map((hid) => {
            const localPos = getHandleLocalPos(hid, params.width, params.height);
            const pt = toScreen(applyMatrix(matrix, localPos));
            const affectsW = hid === 'nw' || hid === 'w' || hid === 'sw' || hid === 'ne' || hid === 'e' || hid === 'se';
            const affectsH = hid === 'nw' || hid === 'n' || hid === 'ne' || hid === 'sw' || hid === 's' || hid === 'se';
            const isDisabled = (affectsW && !affectsH && lockWidth) || (affectsH && !affectsW && lockHeight) || (lockWidth && lockHeight);

            return (
              <rect
                key={hid}
                x={pt.x - 3.75}
                y={pt.y - 3.75}
                width={7.5}
                height={7.5}
                fill={isDisabled ? '#E1DFDD' : '#FFFFFF'}
                stroke={isDisabled ? '#8A8886' : '#107C10'}
                strokeWidth={1.25}
                style={{ cursor: isDisabled ? 'not-allowed' : RESIZE_CURSORS[hid] }}
                onPointerDown={(e) => {
                  if (!isDisabled) {
                    e.stopPropagation();
                    onStartResizeHandle(e, shape.id, hid);
                  }
                }}
              />
            );
          })}

        {/* Yellow Diamond Control Handles */}
        {controlRows.map((row, idx) => {
          const cx = row.cells.X?.numericValue ?? Number(row.cells.X?.value ?? 0);
          const cy = row.cells.Y?.numericValue ?? Number(row.cells.Y?.value ?? 0);
          if (!Number.isFinite(cx) || !Number.isFinite(cy)) return null;
          const pt = toScreen(applyMatrix(matrix, { x: cx, y: cy }));
          const rowIndex = row.index ?? idx + 1;
          return (
            <polygon
              key={`ctl-${row.name ?? rowIndex}`}
              points={`${pt.x},${pt.y - 5.5} ${pt.x + 5.5},${pt.y} ${pt.x},${pt.y + 5.5} ${pt.x - 5.5},${pt.y}`}
              fill="#FFD700"
              stroke="#7A5C00"
              strokeWidth={1.2}
              style={{ cursor: 'pointer' }}
              onPointerDown={(e) => {
                e.stopPropagation();
                onStartControlHandle(e, shape.id, rowIndex, row.name);
              }}
            >
              {row.cells.Tip?.value && <title>{row.cells.Tip.value}</title>}
            </polygon>
          );
        })}
      </g>
    );
  };

  const renderMultiSelection = () => {
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;

    const boxes = selectedChains.map((chain) => {
      const shape = chain[chain.length - 1];
      const bbox = getShapeBoundingBoxInPage(chain, doc);
      minX = Math.min(minX, bbox.x);
      minY = Math.min(minY, bbox.y);
      maxX = Math.max(maxX, bbox.x + bbox.width);
      maxY = Math.max(maxY, bbox.y + bbox.height);
      return { shapeId: shape.id, bbox, chain };
    });

    const renderedParentIds = new Set<number>();
    const parentOutlines = boxes
      .filter(({ chain }) => {
        if (chain.length <= 1) return false;
        const pid = chain[0].id;
        if (renderedParentIds.has(pid)) return false;
        renderedParentIds.add(pid);
        return true;
      })
      .map(({ chain }) => renderParentGroupOutline(chain));

    const pMin = toScreen({ x: minX, y: maxY });
    const pMax = toScreen({ x: maxX, y: minY });

    return (
      <g pointerEvents="none">
        {parentOutlines}
        {boxes.map(({ shapeId, bbox }) => {
          const tl = toScreen({ x: bbox.x, y: bbox.y + bbox.height });
          const br = toScreen({ x: bbox.x + bbox.width, y: bbox.y });
          return (
            <rect
              key={`multi-${shapeId}`}
              x={tl.x - 1}
              y={tl.y - 1}
              width={Math.max(2, br.x - tl.x + 2)}
              height={Math.max(2, br.y - tl.y + 2)}
              fill="none"
              stroke="#0078D4"
              strokeWidth={1}
              strokeOpacity={0.85}
            />
          );
        })}
        <rect
          x={pMin.x - 4}
          y={pMin.y - 4}
          width={Math.max(8, pMax.x - pMin.x + 8)}
          height={Math.max(8, pMax.y - pMin.y + 8)}
          fill="none"
          stroke="#107C10"
          strokeWidth={1.15}
          strokeDasharray="4 2.5"
        />
      </g>
    );
  };

  return (
    <g data-layer="selection-overlay">
      {/* Dynamic Alignment Guides */}
      {dynamicGuides.map((g, idx) => {
        const p1 = toScreen(g.from);
        const p2 = toScreen(g.to);
        return (
          <g key={`dg-${idx}`} pointerEvents="none">
            <line
              x1={p1.x}
              y1={p1.y}
              x2={p2.x}
              y2={p2.y}
              stroke="#E3008C"
              strokeWidth={0.9}
              strokeDasharray="3 2"
            />
            <circle cx={p1.x} cy={p1.y} r={2} fill="#E3008C" />
            <circle cx={p2.x} cy={p2.y} r={2} fill="#E3008C" />
          </g>
        );
      })}

      {/* Active Glue Target Highlight */}
      {activeGlueTarget && (() => {
        const pt = toScreen(activeGlueTarget.point);
        return (
          <g pointerEvents="none">
            <rect
              x={pt.x - 7}
              y={pt.y - 7}
              width={14}
              height={14}
              rx={2}
              fill="#107C10"
              fillOpacity={0.14}
              stroke="#107C10"
              strokeWidth={1.75}
            />
          </g>
        );
      })()}

      {/* Selection Boxes & Handles */}
      {selectedChains.length === 1 && renderSingleSelection(selectedChains[0])}
      {selectedChains.length > 1 && renderMultiSelection()}

      {/* Marquee Selection Box */}
      {marqueeRect && (() => {
        const x1 = Math.min(marqueeRect.x, marqueeRect.x + marqueeRect.width);
        const x2 = Math.max(marqueeRect.x, marqueeRect.x + marqueeRect.width);
        const y1 = Math.min(marqueeRect.y, marqueeRect.y + marqueeRect.height);
        const y2 = Math.max(marqueeRect.y, marqueeRect.y + marqueeRect.height);
        const tl = toScreen({ x: x1, y: y2 });
        const br = toScreen({ x: x2, y: y1 });
        return (
          <rect
            x={tl.x}
            y={tl.y}
            width={Math.max(1, br.x - tl.x)}
            height={Math.max(1, br.y - tl.y)}
            fill="#2B579A"
            fillOpacity={0.1}
            stroke="#2B579A"
            strokeWidth={1}
            pointerEvents="none"
          />
        );
      })()}
    </g>
  );
}

export const SelectionOverlay = memo(SelectionOverlayImpl);

// ---------------------------------------------------------------------------
// Inline HTML Text Editor Overlay (rendered inside page div above <svg>)
// ---------------------------------------------------------------------------

export interface InlineTextEditorProps {
  doc: VDocument;
  page: VPage;
  shapeId: number;
  zoom: number;
  connectorRoutes?: ReadonlyMap<number, ConnectorRouteData>;
  onCommit: (shapeId: number, text: string) => void;
  onCommitRuns?: (shapeId: number, runs: VTextRun[]) => void;
  onCancel: () => void;
  viewportWidthPx?: number;
  viewportHeightPx?: number;
}

const BLOCK_TAGS = new Set(['DIV', 'P', 'LI', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6']);

function isSentinelBr(root: HTMLElement, parent: Node, childIndex: number, childCount: number, emittedEndsWithNewline: boolean): boolean {
  if (parent === root && childIndex === childCount - 1 && emittedEndsWithNewline) {
    return true;
  }
  if (
    parent !== root &&
    parent.nodeType === Node.ELEMENT_NODE &&
    BLOCK_TAGS.has((parent as HTMLElement).tagName) &&
    childCount === 1
  ) {
    return true;
  }
  return false;
}

function readEditablePlainText(root: HTMLElement): string {
  let out = '';
  const walkChildren = (parent: Node) => {
    const children = Array.from(parent.childNodes);
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i];
      if (child.nodeType === Node.TEXT_NODE) {
        out += child.nodeValue ?? '';
      } else if (child.nodeType === Node.ELEMENT_NODE) {
        const el = child as HTMLElement;
        if (el.tagName === 'BR') {
          if (!isSentinelBr(root, parent, i, children.length, out.endsWith('\n'))) {
            out += '\n';
          }
        } else if (BLOCK_TAGS.has(el.tagName)) {
          if (i > 0 || (out.length > 0 && !out.endsWith('\n'))) {
            out += '\n';
          }
          walkChildren(el);
        } else {
          walkChildren(el);
        }
      }
    }
  };
  walkChildren(root);
  return out.replace(/\r\n/g, '\n');
}

function pointToPlainOffset(root: HTMLElement, targetNode: Node, targetOffset: number): number {
  let offset = 0;
  let emittedEndsWithNewline = false;
  let found = false;

  const walk = (parent: Node) => {
    if (found) return;
    const children = Array.from(parent.childNodes);
    for (let i = 0; i < children.length; i += 1) {
      if (found) return;
      if (parent === targetNode && i === targetOffset) {
        found = true;
        return;
      }
      const child = children[i];
      if (child === targetNode && child.nodeType === Node.TEXT_NODE) {
        const len = (child.nodeValue ?? '').length;
        offset += Math.max(0, Math.min(len, targetOffset));
        found = true;
        return;
      }
      if (child.nodeType === Node.TEXT_NODE) {
        const text = child.nodeValue ?? '';
        if (text.length > 0) {
          offset += text.length;
          emittedEndsWithNewline = text.endsWith('\n');
        }
      } else if (child.nodeType === Node.ELEMENT_NODE) {
        const el = child as HTMLElement;
        if (el.tagName === 'BR') {
          if (!isSentinelBr(root, parent, i, children.length, emittedEndsWithNewline)) {
            offset += 1;
            emittedEndsWithNewline = true;
          }
          if (child === targetNode) {
            found = true;
            return;
          }
        } else if (BLOCK_TAGS.has(el.tagName)) {
          if (i > 0 || (offset > 0 && !emittedEndsWithNewline)) {
            offset += 1;
            emittedEndsWithNewline = true;
          }
          walk(el);
        } else {
          walk(el);
        }
      }
    }
    if (!found && parent === targetNode && targetOffset >= children.length) {
      found = true;
    }
  };

  walk(root);
  return offset;
}

function readSelectionOffsets(root: HTMLElement): { start: number; end: number } | null {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || !sel.anchorNode || !sel.focusNode) {
    return null;
  }
  if (!root.contains(sel.anchorNode) || !root.contains(sel.focusNode)) {
    return null;
  }
  const a = pointToPlainOffset(root, sel.anchorNode, sel.anchorOffset);
  const b = pointToPlainOffset(root, sel.focusNode, sel.focusOffset);
  return { start: Math.min(a, b), end: Math.max(a, b) };
}

function resolveDomPosition(
  root: HTMLElement,
  targetOffset: number,
): { node: Node; offset: number } {
  let cursor = 0;
  let emittedEndsWithNewline = false;
  let lastTextNode: Text | null = null;
  let resolved: { node: Node; offset: number } | null = null;

  const walk = (parent: Node) => {
    if (resolved) return;
    const children = Array.from(parent.childNodes);
    for (let i = 0; i < children.length; i += 1) {
      if (resolved) return;
      const child = children[i];
      if (child.nodeType === Node.TEXT_NODE) {
        const textNode = child as Text;
        const text = textNode.nodeValue ?? '';
        const len = text.length;
        if (targetOffset >= cursor && targetOffset <= cursor + len) {
          resolved = { node: textNode, offset: targetOffset - cursor };
          return;
        }
        if (len > 0) {
          cursor += len;
          emittedEndsWithNewline = text.endsWith('\n');
        }
        lastTextNode = textNode;
      } else if (child.nodeType === Node.ELEMENT_NODE) {
        const el = child as HTMLElement;
        if (el.tagName === 'BR') {
          if (!isSentinelBr(root, parent, i, children.length, emittedEndsWithNewline)) {
            if (targetOffset === cursor) {
              resolved = { node: parent, offset: i };
              return;
            }
            cursor += 1;
            emittedEndsWithNewline = true;
          }
        } else if (BLOCK_TAGS.has(el.tagName)) {
          if (i > 0 || (cursor > 0 && !emittedEndsWithNewline)) {
            if (targetOffset === cursor) {
              resolved = { node: parent, offset: i };
              return;
            }
            cursor += 1;
            emittedEndsWithNewline = true;
          }
          walk(el);
        } else {
          walk(el);
        }
      }
    }
  };

  walk(root);
  if (resolved) return resolved;
  if (lastTextNode) {
    const tn = lastTextNode as Text;
    return { node: tn, offset: (tn.nodeValue ?? '').length };
  }
  return { node: root, offset: root.childNodes.length };
}

function restoreSelectionOffsets(root: HTMLElement, start: number, end: number): void {
  const sel = window.getSelection();
  if (!sel) return;
  const maxLen = readEditablePlainText(root).length;
  const s = Math.max(0, Math.min(maxLen, start));
  const e = Math.max(s, Math.min(maxLen, end));
  const startPos = resolveDomPosition(root, s);
  const endPos = resolveDomPosition(root, e);
  try {
    const range = document.createRange();
    range.setStart(startPos.node, startPos.offset);
    range.setEnd(endPos.node, endPos.offset);
    sel.removeAllRanges();
    sel.addRange(range);
  } catch {
    // Ignore stale DOM range errors
  }
}

function resolveRunCss(
  doc: VDocument,
  shape: VShape,
  cp: number,
  zoom: number,
): {
  fontFamily: string;
  fontSizePx: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  color: string;
} {
  const effective = resolveEffectiveSections(doc, shape);
  const charSec =
    effective.Character?.section ??
    Object.values(effective).find((entry) => entry.section.name === 'Character')?.section;
  const activeRows = charSec ? charSec.rows.filter((r) => r.del !== true) : [];
  const row =
    activeRows.find((r) => r.index === cp) ??
    activeRows.find((r) => r.index === 0) ??
    activeRows[0];
  const baseRow = activeRows.find((r) => r.index === 0) ?? activeRows[0];
  const readCell = (name: string) => row?.cells[name] ?? baseRow?.cells[name];

  const fontFamily = resolveVisioFontFamily(doc, readCell('Font'));
  const sizeCell = readCell('Size');
  const sizeInRaw =
    typeof sizeCell?.numericValue === 'number' && Number.isFinite(sizeCell.numericValue)
      ? sizeCell.numericValue
      : Number(sizeCell?.value);
  const sizeIn = Number.isFinite(sizeInRaw) && sizeInRaw > 0 ? sizeInRaw : 11 / 72;
  const fontSizePx = Math.max(8, sizeIn * SCREEN_DPI * zoom);

  const styleCell = readCell('Style');
  const styleBitsRaw =
    typeof styleCell?.numericValue === 'number' && Number.isFinite(styleCell.numericValue)
      ? styleCell.numericValue
      : Number(styleCell?.value);
  const styleBits = Number.isFinite(styleBitsRaw) ? Math.round(styleBitsRaw) : 0;

  const colorCell = readCell('Color');
  const color = resolveVisioColor(colorCell?.value, doc.colors, '#1E293B');

  return {
    fontFamily,
    fontSizePx,
    bold: (styleBits & 1) !== 0,
    italic: (styleBits & 2) !== 0,
    underline: (styleBits & 4) !== 0,
    color,
  };
}

function rebuildEditableDom(
  el: HTMLElement,
  doc: VDocument,
  shape: VShape,
  runs: readonly VTextRun[],
  zoom: number,
): void {
  el.textContent = '';
  for (const run of runs) {
    if (run.text.length === 0) continue;
    const css = resolveRunCss(doc, shape, run.cp ?? 0, zoom);
    const span = document.createElement('span');
    span.style.fontFamily = css.fontFamily;
    span.style.fontSize = `${css.fontSizePx}px`;
    span.style.fontWeight = css.bold ? '700' : '400';
    span.style.fontStyle = css.italic ? 'italic' : 'normal';
    span.style.textDecoration = css.underline ? 'underline' : 'none';
    span.style.color = css.color;
    span.textContent = run.text;
    el.appendChild(span);
  }
}

function computeShapeRichTextSig(doc: VDocument, shape: VShape | undefined): string {
  if (!shape) return '';
  const runs = getNormalizedTextRuns(doc, shape);
  const effective = resolveEffectiveSections(doc, shape);
  const charSec =
    effective.Character?.section ??
    Object.values(effective).find((entry) => entry.section.name === 'Character')?.section;
  const rowsSig = charSec
    ? charSec.rows
        .filter((r) => r.del !== true)
        .map((r, i) => {
          const idx = r.index ?? i;
          const f = r.cells.Font?.value ?? '';
          const s = r.cells.Size?.value ?? '';
          const st = r.cells.Style?.value ?? '';
          const c = r.cells.Color?.value ?? '';
          return `${idx}:${f}:${s}:${st}:${c}`;
        })
        .join('|')
    : '';
  const runsSig = runs
    .map((r) => `${r.cp ?? 0}:${r.pp ?? 0}:${r.text.length}:${r.text}`)
    .join('||');
  return `${rowsSig}##${runsSig}`;
}

export function InlineTextEditor({
  doc,
  page,
  shapeId,
  zoom,
  connectorRoutes,
  onCommit,
  onCommitRuns,
  onCancel,
  viewportWidthPx,
  viewportHeightPx,
}: InlineTextEditorProps) {
  const chain = findShapeChain(page.shapes, shapeId);
  const shape = chain ? chain[chain.length - 1] : undefined;

  const editorRef = useRef<HTMLDivElement>(null);
  const doneRef = useRef(false);
  const isDirtyRef = useRef(false);
  const commitRef = useRef<() => void>(() => {});
  const toolbarInteractingRef = useRef(false);
  const blurTimerRef = useRef<number | null>(null);
  const runsRef = useRef<VTextRun[]>(shape ? getNormalizedTextRuns(doc, shape) : []);
  const selectionRef = useRef<{ start: number; end: number }>({
    start: 0,
    end: shape ? getPlainTextFromRuns(getNormalizedTextRuns(doc, shape)).length : 0,
  });
  const lastAppliedSigRef = useRef<string>('');
  const lastShapeIdRef = useRef<number | null>(null);

  const [selRange, setSelRange] = useState<{ start: number; end: number }>(() => ({
    start: selectionRef.current.start,
    end: selectionRef.current.end,
  }));
  const [sizeInput, setSizeInput] = useState<string>(() => {
    if (!shape) return '11';
    return String(Math.round(getCharStyleSummaryAtRange(doc, shape, 0, 0).sizePt * 10) / 10);
  });

  const externalSig = useMemo(() => computeShapeRichTextSig(doc, shape), [doc, shape]);

  const fontEntries = useMemo(() => {
    const entries = Object.entries(doc.faceNames)
      .map(([idStr, name]) => ({ id: Number(idStr), name: name.trim() }))
      .filter((entry) => Number.isFinite(entry.id) && entry.name.length > 0)
      .sort((a, b) => a.id - b.id);
    if (entries.length === 0) {
      return [{ id: 0, name: 'Calibri' }];
    }
    return entries;
  }, [doc.faceNames]);

  const currentStyle = useMemo(() => {
    if (!shape) {
      return { fontId: 0, sizePt: 11, styleBits: 0, color: '#000000' };
    }
    return getCharStyleSummaryAtRange(doc, shape, selRange.start, selRange.end);
  }, [doc, shape, selRange.start, selRange.end]);

  useEffect(() => {
    setSizeInput(String(Math.round(currentStyle.sizePt * 10) / 10));
  }, [currentStyle.sizePt]);

  // Clear pending blur timer on unmount
  useEffect(() => {
    return () => {
      if (blurTimerRef.current !== null) {
        window.clearTimeout(blurTimerRef.current);
        blurTimerRef.current = null;
      }
    };
  }, []);

  // Build initial editable DOM on mount/shape switch and re-sync when external style/runs change
  useLayoutEffect(() => {
    const el = editorRef.current;
    if (!el || !shape) return;
    const isNewShape = lastShapeIdRef.current !== shapeId;
    if (!isNewShape && lastAppliedSigRef.current === externalSig) {
      return;
    }

    const nextRuns = getNormalizedTextRuns(doc, shape);
    runsRef.current = nextRuns;
    lastAppliedSigRef.current = externalSig;

    rebuildEditableDom(el, doc, shape, nextRuns, zoom);

    if (isNewShape) {
      lastShapeIdRef.current = shapeId;
      doneRef.current = false;
      const totalLen = getPlainTextFromRuns(nextRuns).length;
      const nextSel = { start: 0, end: totalLen };
      selectionRef.current = nextSel;
      setSelRange(nextSel);
      useEditorStore.getState().setActiveTextSelection({
        shapeId,
        start: nextSel.start,
        end: nextSel.end,
      });
      el.focus();
      restoreSelectionOffsets(el, nextSel.start, nextSel.end);
    } else {
      const saved = selectionRef.current;
      const maxLen = getPlainTextFromRuns(nextRuns).length;
      const clamped = {
        start: Math.max(0, Math.min(maxLen, saved.start)),
        end: Math.max(0, Math.min(maxLen, saved.end)),
      };
      selectionRef.current = clamped;
      setSelRange(clamped);
      if (document.activeElement === el) {
        restoreSelectionOffsets(el, clamped.start, clamped.end);
      }
    }
  }, [doc, shape, shapeId, zoom, externalSig]);

  // Track caret / text selection changes inside contentEditable
  const syncSelectionFromDom = useCallback(() => {
    const el = editorRef.current;
    if (!el) return;
    const offsets = readSelectionOffsets(el);
    if (!offsets) return;
    const prev = selectionRef.current;
    if (prev.start === offsets.start && prev.end === offsets.end) return;
    selectionRef.current = offsets;
    setSelRange(offsets);
    useEditorStore.getState().setActiveTextSelection({
      shapeId,
      start: offsets.start,
      end: offsets.end,
    });
  }, [shapeId]);

  useEffect(() => {
    const onSelectionChange = () => {
      syncSelectionFromDom();
    };
    document.addEventListener('selectionchange', onSelectionChange);
    return () => document.removeEventListener('selectionchange', onSelectionChange);
  }, [syncSelectionFromDom]);

  const applyFormatPatch = useCallback(
    (patch: CharFormatPatch, refocusEditor = true) => {
      const el = editorRef.current;
      if (!shape) return;
      const store = useEditorStore.getState();
      const range = selectionRef.current;

      // Flush unsaved plain-text edits before formatting so range indices match live DOM
      if (el) {
        const livePlain = readEditablePlainText(el);
        const docPlain = getPlainTextFromRuns(getNormalizedTextRuns(doc, shape));
        if (livePlain !== docPlain) {
          const mergedRuns = updateRichTextPreservingRuns(runsRef.current, livePlain);
          runsRef.current = mergedRuns;
          store.updateShapeRichText(shapeId, mergedRuns);
        }
      }

      store.formatShapeTextRange(shapeId, range.start, range.end, patch);

      if (refocusEditor && el) {
        requestAnimationFrame(() => {
          const liveEl = editorRef.current;
          if (!liveEl) return;
          liveEl.focus();
          restoreSelectionOffsets(liveEl, selectionRef.current.start, selectionRef.current.end);
        });
      }
    },
    [doc, shape, shapeId],
  );

  if (!chain || !shape) return null;

  const pageWidth = page.sheet.cells.PageWidth?.numericValue ?? 8.5;
  const pageHeight = page.sheet.cells.PageHeight?.numericValue ?? 11;
  const pageWPx = pageWidth * SCREEN_DPI * zoom;
  const pageHPx = pageHeight * SCREEN_DPI * zoom;
  const style = resolveShapeTextStyle(doc, shape, zoom);

  let centerScreen: Point2D;
  let shapeWidthPx: number;
  let shapeHeightPx: number;

  if (isConnectorShape(shape, doc)) {
    const anchor = computeConnectorTextAnchor(doc, shape, chain, connectorRoutes?.get(shape.id));
    centerScreen = visioToScreen(anchor.centerPage.x, anchor.centerPage.y, pageHeight, zoom);
    shapeWidthPx = Math.max(110, anchor.widthIn * SCREEN_DPI * zoom);
    shapeHeightPx = Math.max(28, anchor.heightIn * SCREEN_DPI * zoom);
  } else {
    const params = getShapeTransformParams(shape, doc);
    const matrix = getShapeLocalToPageMatrix(chain, doc);
    const txtW = Math.max(0.5, getResolvedNonDefaultNumber(doc, shape, 'TxtWidth', params.width));
    const txtH = Math.max(0.3, getResolvedNonDefaultNumber(doc, shape, 'TxtHeight', params.height));
    const txtPinX = getResolvedNonDefaultNumber(doc, shape, 'TxtPinX', params.width * 0.5);
    const txtPinY = getResolvedNonDefaultNumber(doc, shape, 'TxtPinY', params.height * 0.5);
    const txtLocPinX = getResolvedNonDefaultNumber(doc, shape, 'TxtLocPinX', txtW * 0.5);
    const txtLocPinY = getResolvedNonDefaultNumber(doc, shape, 'TxtLocPinY', txtH * 0.5);
    const txtAngle = getResolvedNonDefaultNumber(doc, shape, 'TxtAngle', 0);

    const offX = txtW * 0.5 - txtLocPinX;
    const offY = txtH * 0.5 - txtLocPinY;
    const cosA = Math.cos(txtAngle);
    const sinA = Math.sin(txtAngle);
    const localCenterX = txtPinX + offX * cosA - offY * sinA;
    const localCenterY = txtPinY + offX * sinA + offY * cosA;

    const centerPage = applyMatrix(matrix, { x: localCenterX, y: localCenterY });
    centerScreen = visioToScreen(centerPage.x, centerPage.y, pageHeight, zoom);
    shapeWidthPx = Math.max(64, txtW * SCREEN_DPI * zoom);
    shapeHeightPx = Math.max(28, txtH * SCREEN_DPI * zoom);
  }

  const widthPx = Math.max(280, shapeWidthPx);
  const heightPx = Math.max(115, shapeHeightPx);
  const clampW =
    viewportWidthPx !== undefined ? Math.max(widthPx, Math.min(pageWPx, viewportWidthPx)) : pageWPx;
  const clampH =
    viewportHeightPx !== undefined ? Math.max(heightPx, Math.min(pageHPx, viewportHeightPx)) : pageHPx;
  const desiredLeft = centerScreen.x - widthPx * 0.5;
  const desiredTop = centerScreen.y - heightPx * 0.5;
  const boxLeft =
    widthPx + 16 <= clampW
      ? Math.max(8, Math.min(clampW - widthPx - 8, desiredLeft))
      : Math.max(0, desiredLeft);
  const boxTop =
    heightPx + 16 <= clampH
      ? Math.max(8, Math.min(clampH - heightPx - 8, desiredTop))
      : Math.max(0, desiredTop);

  const showBarBelow = boxTop < 44;
  const barTop = showBarBelow ? boxTop + heightPx + 4 : boxTop - 36;
  const barLeft = boxLeft;

  const commit = () => {
    if (doneRef.current) return;
    doneRef.current = true;
    isDirtyRef.current = false;
    if (blurTimerRef.current !== null) {
      window.clearTimeout(blurTimerRef.current);
      blurTimerRef.current = null;
    }
    const el = editorRef.current;
    const livePlain = el ? readEditablePlainText(el) : getPlainTextFromRuns(runsRef.current);
    const finalRuns = updateRichTextPreservingRuns(runsRef.current, livePlain);
    useEditorStore.getState().setActiveTextSelection(null);
    if (onCommitRuns) {
      onCommitRuns(shapeId, finalRuns);
    } else {
      onCommit(shapeId, livePlain);
    }
  };
  commitRef.current = commit;

  useEffect(() => {
    return () => {
      if (!doneRef.current && isDirtyRef.current) {
        commitRef.current();
      }
    };
  }, []);

  const cancel = () => {
    if (doneRef.current) return;
    doneRef.current = true;
    isDirtyRef.current = false;
    if (blurTimerRef.current !== null) {
      window.clearTimeout(blurTimerRef.current);
      blurTimerRef.current = null;
    }
    useEditorStore.getState().setActiveTextSelection(null);
    onCancel();
  };

  const handleInput = () => {
    const el = editorRef.current;
    if (!el) return;
    isDirtyRef.current = true;
    const plain = readEditablePlainText(el);
    runsRef.current = updateRichTextPreservingRuns(runsRef.current, plain);
    syncSelectionFromDom();
  };

  const handleKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      cancel();
    } else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      commit();
    }
  };

  const handleBlur = (e: ReactFocusEvent<HTMLDivElement>) => {
    const next = e.relatedTarget;
    if (next instanceof Element && next.closest('[data-text-format-control="true"]')) {
      return;
    }
    if (toolbarInteractingRef.current) {
      return;
    }
    if (blurTimerRef.current !== null) {
      window.clearTimeout(blurTimerRef.current);
    }
    blurTimerRef.current = window.setTimeout(() => {
      blurTimerRef.current = null;
      const active = document.activeElement;
      if (active instanceof Element && active.closest('[data-text-format-control="true"]')) {
        return;
      }
      if (toolbarInteractingRef.current) {
        return;
      }
      commit();
    }, 0);
  };

  const handleSizeCommit = (raw: string) => {
    const parsed = Number(raw);
    if (!Number.isFinite(parsed)) return;
    const clamped = Math.max(4, Math.min(144, parsed));
    setSizeInput(String(clamped));
    applyFormatPatch({ sizePt: clamped }, false);
  };

  const isBold = (currentStyle.styleBits & 1) !== 0;
  const isItalic = (currentStyle.styleBits & 2) !== 0;
  const isUnderline = (currentStyle.styleBits & 4) !== 0;
  const textAlign =
    style.horzAlign === 0 ? 'left' : style.horzAlign === 2 ? 'right' : 'center';
  const currentFontExists = fontEntries.some((f) => f.id === currentStyle.fontId);
  const selectedFontId = currentFontExists ? currentStyle.fontId : fontEntries[0].id;

  return (
    <>
      {/* Floating Mini-Formatting Bar */}
      <div
        data-text-format-control="true"
        onPointerDown={(e) => {
          e.stopPropagation();
          toolbarInteractingRef.current = true;
        }}
        onPointerUp={() => {
          toolbarInteractingRef.current = false;
        }}
        onClick={(e) => e.stopPropagation()}
        onMouseDown={(e) => {
          const target = e.target;
          if (
            target instanceof HTMLButtonElement ||
            (target instanceof Element && target.closest('button'))
          ) {
            e.preventDefault();
          }
        }}
        style={{
          position: 'absolute',
          left: barLeft,
          top: barTop,
          minWidth: Math.min(widthPx, 280),
          display: 'flex',
          alignItems: 'center',
          gap: '4px',
          padding: '3px 6px',
          backgroundColor: '#FFFFFF',
          border: '1px solid #C8C6C4',
          borderRadius: '4px',
          boxShadow: '0 4px 12px rgba(0, 0, 0, 0.14)',
          zIndex: 41,
          fontSize: '12px',
          color: '#323130',
        }}
      >
        <select
          data-text-format-control="true"
          title="Font family"
          value={selectedFontId}
          onChange={(e) => {
            toolbarInteractingRef.current = false;
            applyFormatPatch({ font: Number(e.target.value) }, true);
          }}
          style={{
            height: '24px',
            maxWidth: '110px',
            fontSize: '11px',
            border: '1px solid #D2D0CE',
            borderRadius: '2px',
            padding: '0 4px',
            backgroundColor: '#FFFFFF',
            color: '#201F1E',
          }}
        >
          {fontEntries.map((entry) => (
            <option key={entry.id} value={entry.id}>
              {entry.name}
            </option>
          ))}
        </select>

        <input
          data-text-format-control="true"
          type="number"
          title="Font size (pt)"
          min={4}
          max={144}
          step={0.5}
          value={sizeInput}
          onChange={(e) => {
            const val = e.target.value;
            setSizeInput(val);
            const parsed = Number(val);
            if (Number.isFinite(parsed) && parsed >= 4 && parsed <= 144) {
              applyFormatPatch({ sizePt: parsed }, false);
            }
          }}
          onKeyDown={(e) => {
            e.stopPropagation();
            if (e.key === 'Enter') {
              e.preventDefault();
              handleSizeCommit(sizeInput);
              editorRef.current?.focus();
              if (editorRef.current) {
                restoreSelectionOffsets(
                  editorRef.current,
                  selectionRef.current.start,
                  selectionRef.current.end,
                );
              }
            }
          }}
          onBlur={() => {
            toolbarInteractingRef.current = false;
          }}
          style={{
            width: '46px',
            height: '24px',
            fontSize: '11px',
            border: '1px solid #D2D0CE',
            borderRadius: '2px',
            padding: '0 4px',
            color: '#201F1E',
            backgroundColor: '#FFFFFF',
          }}
        />

        <button
          data-text-format-control="true"
          type="button"
          title="Bold"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormatPatch({ toggleStyleBit: 1 }, true)}
          style={{
            width: '24px',
            height: '24px',
            display: 'inline-flex',
            alignItems: 'center',
            justifyContent: 'center',
            fontWeight: 700,
            fontSize: '12px',
            borderRadius: '2px',
            border: isBold ? '1px solid #2B579A' : '1px solid transparent',
            backgroundColor: isBold ? '#DCE6F5' : 'transparent',
            color: isBold ? '#1D3E73' : '#323130',
            cursor: 'pointer',
          }}
        >
          B
        </button>

        <button
          data-text-format-control="true"
          type="button"
          title="Italic"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormatPatch({ toggleStyleBit: 2 }, true)}
          style={{
            width: '24px',
            height: '24px',
            display: 'inline-flex',
            alignItems: 'center',
            justifyContent: 'center',
            fontStyle: 'italic',
            fontFamily: 'Georgia, serif',
            fontSize: '12px',
            borderRadius: '2px',
            border: isItalic ? '1px solid #2B579A' : '1px solid transparent',
            backgroundColor: isItalic ? '#DCE6F5' : 'transparent',
            color: isItalic ? '#1D3E73' : '#323130',
            cursor: 'pointer',
          }}
        >
          I
        </button>

        <button
          data-text-format-control="true"
          type="button"
          title="Underline"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => applyFormatPatch({ toggleStyleBit: 4 }, true)}
          style={{
            width: '24px',
            height: '24px',
            display: 'inline-flex',
            alignItems: 'center',
            justifyContent: 'center',
            textDecoration: 'underline',
            fontSize: '12px',
            borderRadius: '2px',
            border: isUnderline ? '1px solid #2B579A' : '1px solid transparent',
            backgroundColor: isUnderline ? '#DCE6F5' : 'transparent',
            color: isUnderline ? '#1D3E73' : '#323130',
            cursor: 'pointer',
          }}
        >
          U
        </button>

        <label
          data-text-format-control="true"
          title="Text color"
          style={{
            width: '24px',
            height: '24px',
            display: 'inline-flex',
            flexDirection: 'column',
            alignItems: 'center',
            justifyContent: 'center',
            borderRadius: '2px',
            border: '1px solid #D2D0CE',
            cursor: 'pointer',
            position: 'relative',
            overflow: 'hidden',
            backgroundColor: '#FFFFFF',
          }}
        >
          <span style={{ fontSize: '11px', fontWeight: 700, lineHeight: 1, color: '#201F1E' }}>
            A
          </span>
          <span
            style={{
              width: '14px',
              height: '3px',
              marginTop: '1px',
              backgroundColor: currentStyle.color || '#000000',
            }}
          />
          <input
            data-text-format-control="true"
            type="color"
            value={/^#[0-9a-fA-F]{6}$/.test(currentStyle.color) ? currentStyle.color : '#000000'}
            onChange={(e) => applyFormatPatch({ color: e.target.value }, false)}
            onBlur={() => {
              toolbarInteractingRef.current = false;
            }}
            style={{
              position: 'absolute',
              inset: 0,
              opacity: 0,
              width: '100%',
              height: '100%',
              cursor: 'pointer',
              border: 'none',
              padding: 0,
            }}
          />
        </label>

        <button
          data-text-format-control="true"
          type="button"
          title="Done editing (Ctrl+Enter)"
          onMouseDown={(e) => e.preventDefault()}
          onClick={commit}
          style={{
            marginLeft: 'auto',
            height: '24px',
            padding: '0 8px',
            fontSize: '11px',
            fontWeight: 600,
            borderRadius: '2px',
            border: '1px solid #2B579A',
            backgroundColor: '#2B579A',
            color: '#FFFFFF',
            cursor: 'pointer',
          }}
        >
          Done
        </button>
      </div>

      {/* Elevated Multi-Run Rich-Text Editing Card */}
      <div
        ref={editorRef}
        contentEditable
        suppressContentEditableWarning
        data-text-format-control="true"
        onInput={handleInput}
        onKeyDown={handleKeyDown}
        onKeyUp={syncSelectionFromDom}
        onMouseUp={syncSelectionFromDom}
        onSelect={syncSelectionFromDom}
        onBlur={handleBlur}
        onPointerDown={(e) => e.stopPropagation()}
        onClick={(e) => e.stopPropagation()}
        className="shadow-[0_6px_24px_rgba(0,0,0,0.18)]"
        style={{
          position: 'absolute',
          left: boxLeft,
          top: boxTop,
          width: widthPx,
          height: heightPx,
          fontFamily: style.fontFamily,
          fontSize: `${style.fontSizePx}px`,
          textAlign,
          color: '#1E293B',
          backgroundColor: '#FFFFFF',
          border: '1.5px solid #2B579A',
          borderRadius: '4px',
          padding: '8px 10px',
          outline: 'none',
          boxSizing: 'border-box',
          zIndex: 40,
          lineHeight: 1.3,
          whiteSpace: 'pre-wrap',
          wordBreak: 'break-word',
          overflowY: 'auto',
          cursor: 'text',
        }}
      />
    </>
  );
}
