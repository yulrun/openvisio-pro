import { memo, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import { Maximize2, ZoomIn, ZoomOut } from 'lucide-react';
import { buildShapePaths } from '@/core/geometry/pathBuilder';
import {
  applyMatrix,
  getShapeLocalToPageMatrix,
  type Point2D,
} from '@/core/geometry/transforms';
import { buildRoutedConnectorSvgPath } from '@/core/routing/connectorRouter';
import { resolveShapeCell } from '@/core/shapesheet/inheritance';
import { SCREEN_DPI } from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VPage, VShape } from '@/types/visio';
import {
  getCachedPageSpaceConnectorRoutes,
  type PageSpaceConnectorRoute,
} from '@/components/Canvas/ShapeRenderer';

const ZOOM_PRESETS: ReadonlyArray<number> = [0.5, 0.75, 1, 1.5, 2];
const MINIMAP_MAX_W = 244;
const MINIMAP_MAX_H = 220;

interface MinimapShapeItem {
  id: number;
  key: string;
  d: string;
  fill: string;
  stroke: string;
  strokeWidth: number;
  fillOpacity: number;
  isBackground: boolean;
}

function resolveColor(doc: VDocument, shape: VShape, cellName: string, fallback: string): string {
  const resolved = resolveShapeCell(doc, shape, cellName);
  const raw = resolved?.cell.value?.trim() ?? '';
  if (/^#[0-9a-fA-F]{6}$/.test(raw)) return raw;
  if (/^#[0-9a-fA-F]{3}$/.test(raw)) {
    return `#${raw[1]}${raw[1]}${raw[2]}${raw[2]}${raw[3]}${raw[3]}`;
  }
  const idx = Number(raw);
  if (Number.isInteger(idx) && doc.colors[idx]) return doc.colors[idx];
  return fallback;
}

function readNum(doc: VDocument, shape: VShape, cellName: string, fallback: number): number {
  const resolved = resolveShapeCell(doc, shape, cellName);
  if (!resolved) return fallback;
  if (typeof resolved.cell.numericValue === 'number' && Number.isFinite(resolved.cell.numericValue)) {
    return resolved.cell.numericValue;
  }
  const num = Number(resolved.cell.value);
  return Number.isFinite(num) ? num : fallback;
}

function isConnectorShape(doc: VDocument, shape: VShape): boolean {
  return Math.round(readNum(doc, shape, 'ObjType', 0)) === 2;
}

function collectMinimapPaths(
  doc: VDocument,
  shapes: readonly VShape[],
  parentChain: readonly VShape[],
  connectorRoutes: ReadonlyMap<number, PageSpaceConnectorRoute>,
  pageH: number,
  isBackground: boolean,
  out: MinimapShapeItem[],
): void {
  const mapPageToMinimap = (pagePt: Point2D): Point2D => ({ x: pagePt.x, y: pageH - pagePt.y });

  for (const shape of shapes) {
    if (shape.type === 'Guide') continue;
    const chain = parentChain.length === 0 ? [shape] : [...parentChain, shape];
    const linePattern = readNum(doc, shape, 'LinePattern', 1);
    const lineColor = resolveColor(doc, shape, 'LineColor', '#2B579A');
    const weightIn = readNum(doc, shape, 'LineWeight', 0.75 / 72);
    const roundingIn = Math.max(0, readNum(doc, shape, 'Rounding', 0));

    if (isConnectorShape(doc, shape)) {
      if (linePattern !== 0) {
        const route = connectorRoutes.get(shape.id);
        let d = '';
        if (route) {
          if (
            route.useGeometryPath &&
            route.geometryComplex &&
            route.geometryShape &&
            route.geometryMatrix
          ) {
            const mat = route.geometryMatrix;
            const paths = buildShapePaths(route.geometryShape, {
              mapPoint: (localPt) => mapPageToMinimap(applyMatrix(mat, localPt)),
              curveSamples: 12,
              precision: 3,
              ...(roundingIn > 1e-6 ? { cornerRadius: roundingIn } : {}),
              doc,
            });
            d = paths
              .map((p) => p.d)
              .filter(Boolean)
              .join(' ');
          } else {
            const effectiveStyle =
              route.useGeometryPath && route.style === 'curved' ? 'straight' : route.style;
            d = buildRoutedConnectorSvgPath(route.waypoints, {
              style: effectiveStyle,
              mapPoint: mapPageToMinimap,
              cornerRadius: effectiveStyle === 'curved' ? 0 : roundingIn,
            });
          }
        }

        if (d) {
          out.push({
            id: shape.id,
            key: `${isBackground ? 'bg' : 'fg'}-conn-${shape.id}`,
            d,
            fill: 'none',
            stroke: lineColor,
            strokeWidth: Math.max(0.025, Math.min(0.12, weightIn * 1.2)),
            fillOpacity: isBackground ? 0.45 : 1,
            isBackground,
          });
        }
      }
      if (shape.shapes.length > 0) {
        collectMinimapPaths(doc, shape.shapes, chain, connectorRoutes, pageH, isBackground, out);
      }
      continue;
    }

    const mat = getShapeLocalToPageMatrix(chain, doc);
    const paths = buildShapePaths(shape, {
      mapPoint: (localPt) => mapPageToMinimap(applyMatrix(mat, localPt)),
      curveSamples: 12,
      precision: 3,
      ...(roundingIn > 1e-6 ? { cornerRadius: roundingIn } : {}),
      doc,
    });

    const fillPattern = readNum(doc, shape, 'FillPattern', 1);
    const fillColor = resolveColor(doc, shape, 'FillForegnd', '#E8F1FA');
    const fillTrans = Math.min(1, Math.max(0, readNum(doc, shape, 'FillForegndTrans', 0)));

    for (const p of paths) {
      if (!p.d) continue;
      out.push({
        id: shape.id,
        key: `${isBackground ? 'bg' : 'fg'}-${shape.id}-${p.index}`,
        d: p.d,
        fill: p.noFill || fillPattern === 0 ? 'none' : fillColor,
        stroke: p.noLine || linePattern === 0 ? 'none' : lineColor,
        strokeWidth: Math.max(0.025, Math.min(0.12, weightIn * 1.2)),
        fillOpacity: isBackground ? 0.45 : Math.max(0.05, 1 - fillTrans),
        isBackground,
      });
    }

    if (shape.shapes.length > 0) {
      collectMinimapPaths(doc, shape.shapes, chain, connectorRoutes, pageH, isBackground, out);
    }
  }
}

const MinimapShapesLayer = memo(function MinimapShapesLayer({
  items,
}: {
  items: readonly MinimapShapeItem[];
}) {
  return (
    <g pointerEvents="none">
      {items.map((item) => (
        <path
          key={item.key}
          d={item.d}
          fill={item.fill}
          fillOpacity={item.fillOpacity}
          stroke={item.stroke}
          strokeWidth={item.strokeWidth}
          strokeLinejoin="round"
          strokeLinecap="round"
        />
      ))}
    </g>
  );
});

export function PanZoomPane() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const zoom = useEditorStore((s) => s.zoom);
  const viewportMetrics = useEditorStore((s) => s.viewportMetrics);
  const setZoom = useEditorStore((s) => s.setZoom);
  const requestViewportScroll = useEditorStore((s) => s.requestViewportScroll);
  const fitPageToViewport = useEditorStore((s) => s.fitPageToViewport);

  const svgRef = useRef<SVGSVGElement | null>(null);
  const [dragging, setDragging] = useState(false);

  const page: VPage | undefined = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );

  const backPage: VPage | undefined = useMemo(
    () =>
      page?.backPageId !== undefined
        ? doc.pages.find((p) => p.id === page.backPageId)
        : undefined,
    [doc.pages, page],
  );

  const pageW = Math.max(1, page?.sheet.cells.PageWidth?.numericValue ?? 8.5);
  const pageH = Math.max(1, page?.sheet.cells.PageHeight?.numericValue ?? 11);

  const minimapSize = useMemo(() => {
    const scale = Math.min(MINIMAP_MAX_W / pageW, MINIMAP_MAX_H / pageH);
    return {
      width: Math.max(60, Math.round(pageW * scale)),
      height: Math.max(60, Math.round(pageH * scale)),
    };
  }, [pageW, pageH]);

  // Memoize base minimap SVG geometry strictly on [doc, page, backPage, pageH]
  // so scrolling / zooming / dragging viewport rect never re-renders 500–1,666 shapes.
  const shapeItems = useMemo(() => {
    if (!page) return [];
    const items: MinimapShapeItem[] = [];
    if (backPage) {
      const bgRoutes = getCachedPageSpaceConnectorRoutes(doc, backPage);
      collectMinimapPaths(doc, backPage.shapes, [], bgRoutes, pageH, true, items);
    }
    const fgRoutes = getCachedPageSpaceConnectorRoutes(doc, page);
    collectMinimapPaths(doc, page.shapes, [], fgRoutes, pageH, false, items);
    return items;
  }, [doc, page, backPage, pageH]);

  const fgItemsById = useMemo(() => {
    const map = new Map<number, MinimapShapeItem[]>();
    for (const item of shapeItems) {
      if (item.isBackground) continue;
      const list = map.get(item.id);
      if (list) {
        list.push(item);
      } else {
        map.set(item.id, [item]);
      }
    }
    return map;
  }, [shapeItems]);

  const selectedItems = useMemo(() => {
    if (selectedShapeIds.length === 0) return [];
    const out: MinimapShapeItem[] = [];
    for (const id of selectedShapeIds) {
      const matched = fgItemsById.get(id);
      if (matched) out.push(...matched);
    }
    return out;
  }, [fgItemsById, selectedShapeIds]);

  // Compute exact visible viewport rectangle in page inches (SVG top-left Y-down coords)
  const scalePxPerIn = Math.max(1e-6, SCREEN_DPI * zoom);
  const rawViewX = (viewportMetrics.scrollLeftPx - viewportMetrics.pageOriginLeftPx) / scalePxPerIn;
  const rawViewY = (viewportMetrics.scrollTopPx - viewportMetrics.pageOriginTopPx) / scalePxPerIn;
  const rawViewW = viewportMetrics.viewportWidthPx / scalePxPerIn;
  const rawViewH = viewportMetrics.viewportHeightPx / scalePxPerIn;

  const viewX = Math.max(0, Math.min(pageW, rawViewX));
  const viewY = Math.max(0, Math.min(pageH, rawViewY));
  const viewRight = Math.max(viewX, Math.min(pageW, rawViewX + rawViewW));
  const viewBottom = Math.max(viewY, Math.min(pageH, rawViewY + rawViewH));
  const viewW = Math.max(0, viewRight - viewX);
  const viewH = Math.max(0, viewBottom - viewY);

  const centerPanAtPointer = (clientX: number, clientY: number) => {
    const svgEl = svgRef.current;
    if (!svgEl) return;
    const rect = svgEl.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;

    const normX = Math.max(0, Math.min(1, (clientX - rect.left) / rect.width));
    const normY = Math.max(0, Math.min(1, (clientY - rect.top) / rect.height));
    const targetSvgX = normX * pageW;
    const targetSvgY = normY * pageH;

    const targetScrollLeft =
      viewportMetrics.pageOriginLeftPx +
      targetSvgX * scalePxPerIn -
      viewportMetrics.viewportWidthPx * 0.5;
    const targetScrollTop =
      viewportMetrics.pageOriginTopPx +
      targetSvgY * scalePxPerIn -
      viewportMetrics.viewportHeightPx * 0.5;

    const maxScrollLeft = Math.max(0, viewportMetrics.scrollWidthPx - viewportMetrics.viewportWidthPx);
    const maxScrollTop = Math.max(0, viewportMetrics.scrollHeightPx - viewportMetrics.viewportHeightPx);
    const clampedLeft = Math.max(0, Math.min(maxScrollLeft, targetScrollLeft));
    const clampedTop = Math.max(0, Math.min(maxScrollTop, targetScrollTop));
    requestViewportScroll(clampedLeft, clampedTop);
  };

  const handlePointerDown = (e: ReactPointerEvent<SVGSVGElement>) => {
    e.currentTarget.setPointerCapture(e.pointerId);
    setDragging(true);
    centerPanAtPointer(e.clientX, e.clientY);
  };

  const handlePointerMove = (e: ReactPointerEvent<SVGSVGElement>) => {
    if (!dragging) return;
    centerPanAtPointer(e.clientX, e.clientY);
  };

  const handlePointerUp = (e: ReactPointerEvent<SVGSVGElement>) => {
    if (e.currentTarget.hasPointerCapture(e.pointerId)) {
      e.currentTarget.releasePointerCapture(e.pointerId);
    }
    setDragging(false);
  };

  const zoomPct = Math.round(zoom * 100);

  return (
    <div className="flex h-full flex-col text-[11px]">
      <div className="flex shrink-0 items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5">
        <span className="font-semibold text-[#323130]">Pan &amp; Zoom</span>
        <span className="font-mono text-[10px] font-semibold text-[#2B579A]">{zoomPct}%</span>
      </div>

      <div className="flex flex-1 flex-col gap-3 overflow-y-auto p-2.5">
        {/* Live SVG Minimap */}
        <div className="flex flex-col items-center justify-center rounded-[2px] border border-[#D2D0CE] bg-[#E6E6E6] p-2">
          <svg
            ref={svgRef}
            width={minimapSize.width}
            height={minimapSize.height}
            viewBox={`0 0 ${pageW} ${pageH}`}
            onPointerDown={handlePointerDown}
            onPointerMove={handlePointerMove}
            onPointerUp={handlePointerUp}
            onPointerCancel={handlePointerUp}
            className={`select-none bg-white shadow-[0_1px_4px_rgba(0,0,0,0.2)] ${
              dragging ? 'cursor-grabbing' : 'cursor-crosshair'
            }`}
          >
            {/* Subtle grid border */}
            <rect
              x={0}
              y={0}
              width={pageW}
              height={pageH}
              fill="#FFFFFF"
              stroke="#C8C6C4"
              strokeWidth={0.04}
            />

            <MinimapShapesLayer items={shapeItems} />

            {selectedItems.length > 0 && (
              <g pointerEvents="none">
                {selectedItems.map((item) => (
                  <path
                    key={`sel-${item.key}`}
                    d={item.d}
                    fill="none"
                    stroke="#107C10"
                    strokeWidth={Math.max(item.strokeWidth * 1.65, 0.05)}
                    strokeLinejoin="round"
                    strokeLinecap="round"
                  />
                ))}
              </g>
            )}

            {/* Viewport rectangle */}
            <rect
              x={viewX}
              y={viewY}
              width={viewW}
              height={viewH}
              fill="#2B579A"
              fillOpacity={0.12}
              stroke="#D13438"
              strokeWidth={Math.max(0.06, Math.min(pageW, pageH) * 0.012)}
              strokeDasharray={dragging ? undefined : `${pageW * 0.03} ${pageW * 0.015}`}
            />
          </svg>
          <div className="mt-1.5 text-[10px] text-[#605E5C]">
            Click or drag to pan viewport ({page?.name ?? 'Page-1'})
          </div>
        </div>

        {/* Zoom Slider */}
        <div className="space-y-1.5 border border-[#D2D0CE] bg-white p-2">
          <div className="flex items-center justify-between text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
            <span>Zoom Level</span>
            <span className="font-mono text-[#201F1E]">{zoomPct}%</span>
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => setZoom(Math.max(0.1, Number((zoom - 0.1).toFixed(2))))}
              className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-[#FAF9F8] hover:bg-[#E1ECFA]"
              title="Zoom Out"
            >
              <ZoomOut className="h-3 w-3 text-[#323130]" />
            </button>
            <input
              type="range"
              min={10}
              max={400}
              step={5}
              value={zoomPct}
              onChange={(e) => setZoom(Number(e.target.value) / 100)}
              className="h-1.5 flex-1 cursor-pointer accent-[#2B579A]"
              aria-label="Zoom slider"
            />
            <button
              type="button"
              onClick={() => setZoom(Math.min(4, Number((zoom + 0.1).toFixed(2))))}
              className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-[#FAF9F8] hover:bg-[#E1ECFA]"
              title="Zoom In"
            >
              <ZoomIn className="h-3 w-3 text-[#323130]" />
            </button>
          </div>
        </div>

        {/* Preset Buttons */}
        <div className="space-y-1.5 border border-[#D2D0CE] bg-white p-2">
          <div className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
            Presets
          </div>
          <div className="grid grid-cols-3 gap-1">
            {ZOOM_PRESETS.map((preset) => {
              const pct = Math.round(preset * 100);
              const active = Math.abs(zoom - preset) < 0.01;
              return (
                <button
                  key={preset}
                  type="button"
                  onClick={() => setZoom(preset)}
                  className={`h-6 rounded-[2px] border text-[11px] font-medium transition-colors ${
                    active
                      ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#201F1E] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                  }`}
                >
                  {pct}%
                </button>
              );
            })}
            <button
              type="button"
              onClick={() =>
                fitPageToViewport(viewportMetrics.viewportWidthPx, viewportMetrics.viewportHeightPx)
              }
              className="flex h-6 items-center justify-center gap-1 rounded-[2px] border border-[#2B579A] bg-[#2B579A] text-[11px] font-medium text-white hover:bg-[#1E447E]"
              title="Fit Page to Window"
            >
              <Maximize2 className="h-3 w-3" />
              Fit
            </button>
          </div>
        </div>

        {/* Page Metadata */}
        <div className="grid grid-cols-2 gap-1 rounded-[2px] border border-[#EDEBE9] bg-[#F3F2F1] px-2 py-1.5 text-[10px] text-[#605E5C]">
          <span>
            Width: <strong className="font-mono text-[#201F1E]">{pageW.toFixed(2)} in</strong>
          </span>
          <span>
            Height: <strong className="font-mono text-[#201F1E]">{pageH.toFixed(2)} in</strong>
          </span>
          <span>
            Shapes: <strong className="font-mono text-[#201F1E]">{page?.shapes.length ?? 0}</strong>
          </span>
          <span>
            Selected: <strong className="font-mono text-[#201F1E]">{selectedShapeIds.length}</strong>
          </span>
        </div>
      </div>
    </div>
  );
}
