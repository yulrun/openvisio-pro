import { memo, useEffect, useRef, useState, type KeyboardEvent, type PointerEvent } from 'react';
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
import { SCREEN_DPI, visioToScreen } from '@/core/units/units';
import type { VDocument, VPage, VShape } from '@/types/visio';
import {
  computeConnectorTextAnchor,
  computeConnectorTextBounds,
  getConnectorEndpoints,
  getResolvedBoolean,
  getResolvedNonDefaultNumber,
  getShapeDisplayText,
  isConnectorShape,
  resolveShapeTextStyle,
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
        <g key={`sel-conn-${shape.id}`}>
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
                <g key={`seg-${shape.id}-${idx}`}>
                  <line
                    x1={sa.x}
                    y1={sa.y}
                    x2={sb.x}
                    y2={sb.y}
                    stroke="transparent"
                    strokeWidth={12}
                    strokeLinecap="round"
                    style={{ cursor }}
                    onPointerDown={handlePointerDown}
                  />
                  <rect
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
                  >
                    <title>Drag to move {orientation} segment</title>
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
  onCancel: () => void;
}

export function InlineTextEditor({
  doc,
  page,
  shapeId,
  zoom,
  connectorRoutes,
  onCommit,
  onCancel,
}: InlineTextEditorProps) {
  const chain = findShapeChain(page.shapes, shapeId);
  const shape = chain ? chain[chain.length - 1] : undefined;
  const [draft, setDraft] = useState<string>(() => (shape ? getShapeDisplayText(shape, doc) : ''));
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const doneRef = useRef(false);

  useEffect(() => {
    const el = textareaRef.current;
    if (el) {
      el.focus();
      el.select();
    }
  }, [shapeId]);

  if (!chain || !shape) return null;

  const pageHeight = page.sheet.cells.PageHeight?.numericValue ?? 11;
  const style = resolveShapeTextStyle(doc, shape, zoom);

  let centerScreen: Point2D;
  let widthPx: number;
  let heightPx: number;
  let angleDeg = 0;

  if (isConnectorShape(shape, doc)) {
    const anchor = computeConnectorTextAnchor(doc, shape, chain, connectorRoutes?.get(shape.id));
    centerScreen = visioToScreen(anchor.centerPage.x, anchor.centerPage.y, pageHeight, zoom);
    angleDeg = -(anchor.angleRad * 180) / Math.PI;
    widthPx = Math.max(110, anchor.widthIn * SCREEN_DPI * zoom);
    heightPx = Math.max(28, anchor.heightIn * SCREEN_DPI * zoom);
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
    const rotAxis = applyMatrix(matrix, { x: localCenterX + 1, y: localCenterY });
    const det = matrix.a * matrix.d - matrix.b * matrix.c;
    const shapeRotRad = Math.atan2(rotAxis.y - centerPage.y, rotAxis.x - centerPage.x);
    let effectiveRad = shapeRotRad + txtAngle;
    if (det < 0 && Math.cos(effectiveRad) < -1e-4) {
      effectiveRad += Math.PI;
    }
    angleDeg = -(effectiveRad * 180) / Math.PI;
    widthPx = Math.max(64, txtW * SCREEN_DPI * zoom);
    heightPx = Math.max(28, txtH * SCREEN_DPI * zoom);
  }

  const commit = () => {
    if (doneRef.current) return;
    doneRef.current = true;
    onCommit(shapeId, draft);
  };

  const cancel = () => {
    if (doneRef.current) return;
    doneRef.current = true;
    onCancel();
  };

  const handleKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      cancel();
    } else if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      commit();
    }
  };

  const textAlign =
    style.horzAlign === 0 ? 'left' : style.horzAlign === 2 ? 'right' : 'center';

  return (
    <textarea
      ref={textareaRef}
      value={draft}
      onChange={(e) => setDraft(e.target.value)}
      onKeyDown={handleKeyDown}
      onBlur={commit}
      onPointerDown={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
      style={{
        position: 'absolute',
        left: centerScreen.x - widthPx * 0.5,
        top: centerScreen.y - heightPx * 0.5,
        width: widthPx,
        height: heightPx,
        transform: angleDeg !== 0 ? `rotate(${angleDeg}deg)` : undefined,
        transformOrigin: 'center center',
        fontFamily: style.fontFamily,
        fontSize: `${style.fontSizePx}px`,
        fontWeight: style.bold ? 700 : 400,
        fontStyle: style.italic ? 'italic' : 'normal',
        textAlign,
        color: '#1E293B',
        backgroundColor: 'rgba(255, 255, 255, 0.94)',
        border: '1.5px solid #2B579A',
        borderRadius: '2px',
        padding: '4px 6px',
        outline: 'none',
        resize: 'none',
        boxSizing: 'border-box',
        zIndex: 30,
        lineHeight: 1.24,
      }}
    />
  );
}
