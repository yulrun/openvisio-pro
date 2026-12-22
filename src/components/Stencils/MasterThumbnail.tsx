import { useMemo } from 'react';
import { VISIO_STANDARD_COLORS } from '@/core/document/factory';
import { buildShapePaths, type BuiltGeometryPath } from '@/core/geometry/pathBuilder';
import {
  applyMatrix,
  getShapeBoundingBoxInPage,
  getShapeLocalToPageMatrix,
  getShapeTransformParams,
  type Point2D,
} from '@/core/geometry/transforms';
import { resolveEffectiveSections, resolveShapeCell } from '@/core/shapesheet/inheritance';
import type { VCell, VDocument, VMaster, VShape } from '@/types/visio';

export interface MasterThumbnailProps {
  master: VMaster;
  size?: number;
  doc?: VDocument;
}

interface FlattenedShapeEntry {
  shape: VShape;
  chain: VShape[];
}

interface RenderedPathItem {
  key: string;
  kind: 'path';
  path: BuiltGeometryPath;
  fill: string;
  fillOpacity: number;
  stroke: string;
  strokeOpacity: number;
  strokeWidth: number;
  strokeDasharray?: string;
}

interface RenderedImageItem {
  key: string;
  kind: 'image';
  href: string;
  x: number;
  y: number;
  width: number;
  height: number;
  transform: string;
}

type RenderedItem = RenderedPathItem | RenderedImageItem;

interface RenderedGeometry {
  viewBox: string;
  items: RenderedItem[];
}

const DEFAULT_FILL = '#E8F1FA';
const DEFAULT_STROKE = '#323130';
const FALLBACK_FILL = '#F3F2F1';
const FALLBACK_STROKE = '#8A8886';

function createLightweightDocForMaster(master: VMaster): VDocument {
  return {
    metadata: {
      title: master.name,
      creator: '',
      createdAt: '',
      modifiedAt: '',
      sourceFormat: 'vssx',
      fileName: '',
    },
    documentSheet: { cells: {}, sections: {} },
    colors: VISIO_STANDARD_COLORS,
    faceNames: {},
    styleSheets: {},
    masters: { [master.id]: master },
    pages: [],
  };
}

function collectShapeEntries(
  shapes: readonly VShape[],
  ancestors: readonly VShape[] = [],
  out: FlattenedShapeEntry[] = [],
): FlattenedShapeEntry[] {
  for (const shape of shapes) {
    if (shape.type === 'Guide') continue;
    const chain = [...ancestors, shape];
    out.push({ shape, chain });
    if (shape.shapes.length > 0) {
      collectShapeEntries(shape.shapes, chain, out);
    }
  }
  return out;
}

function readNumericCell(cell: VCell | undefined, fallback: number): number {
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (!trimmed) return fallback;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function normalizeOpacityFromTrans(rawTrans: number): number {
  if (!Number.isFinite(rawTrans) || rawTrans <= 0) return 1;
  const normalized = rawTrans > 1 ? Math.min(1, rawTrans / 100) : Math.min(1, rawTrans);
  return Math.max(0, 1 - normalized);
}

function readColorCell(
  cell: VCell | undefined,
  colors: Record<number, string>,
  fallback: string,
): string {
  const raw = cell?.value?.trim();
  if (!raw) return fallback;
  const lower = raw.toLowerCase();
  if (lower === 'themed' || lower === 'inh') {
    return fallback;
  }
  if (lower === 'none' || lower === 'transparent') {
    return 'none';
  }
  const rgbMatch = /^RGB\s*\(\s*([-\d.]+)\s*,\s*([-\d.]+)\s*,\s*([-\d.]+)\s*\)$/i.exec(raw);
  if (rgbMatch) {
    return `rgb(${rgbMatch[1]}, ${rgbMatch[2]}, ${rgbMatch[3]})`;
  }
  if (
    /^#[0-9a-f]{3}$/i.test(raw) ||
    /^#[0-9a-f]{6}$/i.test(raw) ||
    /^#[0-9a-f]{8}$/i.test(raw) ||
    lower.startsWith('rgb(') ||
    lower.startsWith('rgba(')
  ) {
    return raw;
  }
  if (/^\d+$/.test(raw)) {
    const idx = Number(raw);
    const entry = colors[idx] ?? VISIO_STANDARD_COLORS[idx];
    if (entry && entry.toLowerCase() !== 'themed') {
      return entry;
    }
  }
  return fallback;
}

function getLineDasharray(linePattern: number): string | undefined {
  switch (Math.round(linePattern)) {
    case 2:
      return '4 2';
    case 3:
      return '1.5 2';
    case 4:
      return '4 2 1.5 2';
    case 5:
      return '4 2 1.5 2 1.5 2';
    case 6:
      return '7 2.5';
    case 9:
      return '2.5 1.8';
    default:
      return undefined;
  }
}

interface Bounds {
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
}

function expandBounds(bounds: Bounds, x: number, y: number): void {
  if (!Number.isFinite(x) || !Number.isFinite(y)) return;
  if (x < bounds.minX) bounds.minX = x;
  if (y < bounds.minY) bounds.minY = y;
  if (x > bounds.maxX) bounds.maxX = x;
  if (y > bounds.maxY) bounds.maxY = y;
}

function expandBoundsFromSvgPath(bounds: Bounds, d: string): boolean {
  const tokens = d.match(/[MLCQAZmlcqaz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g);
  if (!tokens) return false;

  let i = 0;
  let activeCmd = '';
  let hasArc = false;

  const readNum = (): number => {
    const n = Number(tokens[i++]);
    return Number.isFinite(n) ? n : Number.NaN;
  };

  while (i < tokens.length) {
    const tok = tokens[i];
    if (/^[MLCQAZmlcqaz]$/.test(tok)) {
      activeCmd = tok.toUpperCase();
      i += 1;
      continue;
    }

    switch (activeCmd) {
      case 'M': {
        expandBounds(bounds, readNum(), readNum());
        activeCmd = 'L';
        break;
      }
      case 'L': {
        expandBounds(bounds, readNum(), readNum());
        break;
      }
      case 'C': {
        expandBounds(bounds, readNum(), readNum());
        expandBounds(bounds, readNum(), readNum());
        expandBounds(bounds, readNum(), readNum());
        break;
      }
      case 'Q': {
        expandBounds(bounds, readNum(), readNum());
        expandBounds(bounds, readNum(), readNum());
        break;
      }
      case 'A': {
        hasArc = true;
        // Skip rx, ry, x-axis-rotation, large-arc-flag, sweep-flag
        readNum();
        readNum();
        readNum();
        readNum();
        readNum();
        expandBounds(bounds, readNum(), readNum());
        break;
      }
      default:
        i += 1;
        break;
    }
  }

  return hasArc;
}

function hasInfiniteLineRow(doc: VDocument, shape: VShape): boolean {
  const sections = resolveEffectiveSections(doc, shape);
  for (const entry of Object.values(sections)) {
    if (entry.section.name !== 'Geometry') continue;
    for (const row of entry.section.rows) {
      if (!row.del && row.type === 'InfiniteLine') {
        return true;
      }
    }
  }
  return false;
}

export function MasterThumbnail({ master, size = 36, doc }: MasterThumbnailProps) {
  const rendered = useMemo<RenderedGeometry | null>(() => {
    if (master.iconDataUrl) {
      return null;
    }

    const entries = collectShapeEntries(master.shapes);
    if (entries.length === 0) {
      return null;
    }

    const effectiveDoc = doc ?? createLightweightDocForMaster(master);
    const colors = effectiveDoc.colors ?? VISIO_STANDARD_COLORS;

    interface DrawableShapePrep {
      shape: VShape;
      chain: VShape[];
      matrix: ReturnType<typeof getShapeLocalToPageMatrix>;
      fillPattern: number;
      linePattern: number;
      fillColor: string;
      fillOpacity: number;
      lineColor: string;
      strokeOpacity: number;
      strokeWidth: number;
      strokeDasharray?: string;
      cornerRadius: number;
      hasVisibleGeom: boolean;
      hasImage: boolean;
    }

    const bounds: Bounds = {
      minX: Number.POSITIVE_INFINITY,
      minY: Number.POSITIVE_INFINITY,
      maxX: Number.NEGATIVE_INFINITY,
      maxY: Number.NEGATIVE_INFINITY,
    };

    const prepped: DrawableShapePrep[] = [];

    for (const { shape, chain } of entries) {
      const fillPattern = Math.round(
        readNumericCell(resolveShapeCell(effectiveDoc, shape, 'FillPattern')?.cell, 1),
      );
      const linePattern = Math.round(
        readNumericCell(resolveShapeCell(effectiveDoc, shape, 'LinePattern')?.cell, 1),
      );
      const fillColor =
        fillPattern === 0
          ? 'none'
          : readColorCell(
              resolveShapeCell(effectiveDoc, shape, 'FillForegnd')?.cell,
              colors,
              DEFAULT_FILL,
            );
      const lineColor =
        linePattern === 0
          ? 'none'
          : readColorCell(
              resolveShapeCell(effectiveDoc, shape, 'LineColor')?.cell,
              colors,
              DEFAULT_STROKE,
            );
      const fillOpacity =
        fillPattern === 0
          ? 0
          : normalizeOpacityFromTrans(
              readNumericCell(resolveShapeCell(effectiveDoc, shape, 'FillForegndTrans')?.cell, 0),
            );
      const strokeOpacity =
        linePattern === 0
          ? 0
          : normalizeOpacityFromTrans(
              readNumericCell(resolveShapeCell(effectiveDoc, shape, 'LineColorTrans')?.cell, 0),
            );
      const lineWeightPt =
        readNumericCell(resolveShapeCell(effectiveDoc, shape, 'LineWeight')?.cell, 1 / 72) * 72;
      const strokeWidth = Math.min(Math.max(lineWeightPt * 0.9, 0.75), 2.2);
      const strokeDasharray = getLineDasharray(linePattern);
      const cornerRadius = Math.max(
        0,
        readNumericCell(resolveShapeCell(effectiveDoc, shape, 'Rounding')?.cell, 0),
      );

      const matrix = getShapeLocalToPageMatrix(chain, effectiveDoc);
      const skipInfBounds = hasInfiniteLineRow(effectiveDoc, shape);

      let hasVisibleGeom = false;
      const pagePaths = buildShapePaths(shape, {
        mapPoint: (pt: Point2D) => applyMatrix(matrix, pt),
        cornerRadius,
        doc: effectiveDoc,
      });

      for (const path of pagePaths) {
        if (!path.d.trim()) continue;
        const pFill = path.noFill || !path.closed ? 'none' : fillColor;
        const pStroke = path.noLine ? 'none' : lineColor;
        if (pFill === 'none' && pStroke === 'none') continue;
        hasVisibleGeom = true;

        if (!skipInfBounds) {
          const hasArc = expandBoundsFromSvgPath(bounds, path.d);
          if (hasArc) {
            const box = getShapeBoundingBoxInPage(chain, effectiveDoc);
            if (box.width > 1e-6 || box.height > 1e-6) {
              expandBounds(bounds, box.x, box.y);
              expandBounds(bounds, box.x + box.width, box.y + box.height);
            }
          }
        }
      }

      const params = getShapeTransformParams(shape, effectiveDoc);
      const hasImage = Boolean(
        shape.foreignData?.dataUrl && params.width > 1e-6 && params.height > 1e-6,
      );
      if (hasImage) {
        const box = getShapeBoundingBoxInPage(chain, effectiveDoc);
        expandBounds(bounds, box.x, box.y);
        expandBounds(bounds, box.x + box.width, box.y + box.height);
      }

      if (hasVisibleGeom || hasImage) {
        prepped.push({
          shape,
          chain,
          matrix,
          fillPattern,
          linePattern,
          fillColor,
          fillOpacity,
          lineColor,
          strokeOpacity,
          strokeWidth,
          strokeDasharray,
          cornerRadius,
          hasVisibleGeom,
          hasImage,
        });
      }
    }

    if (
      prepped.length === 0 ||
      !Number.isFinite(bounds.minX) ||
      !Number.isFinite(bounds.minY) ||
      !Number.isFinite(bounds.maxX) ||
      !Number.isFinite(bounds.maxY)
    ) {
      return null;
    }

    const spanX = Math.max(bounds.maxX - bounds.minX, 0);
    const spanY = Math.max(bounds.maxY - bounds.minY, 0);
    const maxSpan = Math.max(spanX, spanY);
    if (maxSpan <= 1e-6) {
      return null;
    }

    const items: RenderedItem[] = [];

    for (const p of prepped) {
      const mapPoint = (pt: Point2D): Point2D => {
        const pagePt = applyMatrix(p.matrix, pt);
        return {
          x: pagePt.x - bounds.minX,
          y: bounds.maxY - pagePt.y,
        };
      };

      if (p.hasVisibleGeom) {
        const paths = buildShapePaths(p.shape, {
          mapPoint,
          cornerRadius: p.cornerRadius,
          doc: effectiveDoc,
        });
        for (const path of paths) {
          if (!path.d.trim()) continue;
          const fill = path.noFill || !path.closed ? 'none' : p.fillColor;
          const stroke = path.noLine ? 'none' : p.lineColor;
          if (fill === 'none' && stroke === 'none') continue;
          items.push({
            key: `${p.shape.id}-p-${path.index}`,
            kind: 'path',
            path,
            fill,
            fillOpacity: fill === 'none' ? 0 : p.fillOpacity,
            stroke,
            strokeOpacity: stroke === 'none' ? 0 : p.strokeOpacity,
            strokeWidth: p.strokeWidth,
            strokeDasharray: p.strokeDasharray,
          });
        }
      }

      if (p.hasImage && p.shape.foreignData?.dataUrl) {
        const params = getShapeTransformParams(p.shape, effectiveDoc);
        const imgOrigin = mapPoint({ x: 0, y: params.height });
        const imgUnitX = mapPoint({ x: 1, y: params.height });
        const imgUnitY = mapPoint({ x: 0, y: params.height - 1 });
        const a = imgUnitX.x - imgOrigin.x;
        const b = imgUnitX.y - imgOrigin.y;
        const c = imgUnitY.x - imgOrigin.x;
        const d = imgUnitY.y - imgOrigin.y;
        items.push({
          key: `${p.shape.id}-img`,
          kind: 'image',
          href: p.shape.foreignData.dataUrl,
          x: 0,
          y: 0,
          width: params.width,
          height: params.height,
          transform: `matrix(${a.toFixed(5)},${b.toFixed(5)},${c.toFixed(5)},${d.toFixed(5)},${imgOrigin.x.toFixed(5)},${imgOrigin.y.toFixed(5)})`,
        });
      }
    }

    if (items.length === 0) {
      return null;
    }

    const pad = maxSpan * 0.1;
    const vbWidth = Math.max(spanX, maxSpan * 0.15) + pad * 2;
    const vbHeight = Math.max(spanY, maxSpan * 0.15) + pad * 2;
    const vbX = (spanX - vbWidth) * 0.5;
    const vbY = (spanY - vbHeight) * 0.5;

    return {
      viewBox: `${vbX.toFixed(4)} ${vbY.toFixed(4)} ${vbWidth.toFixed(4)} ${vbHeight.toFixed(4)}`,
      items,
    };
  }, [doc, master]);

  if (master.iconDataUrl) {
    return (
      <img
        src={master.iconDataUrl}
        alt={master.name}
        width={size}
        height={size}
        draggable={false}
        className="pointer-events-none shrink-0 select-none object-contain"
        style={{ width: size, height: size }}
      />
    );
  }

  if (!rendered) {
    return (
      <svg
        width={size}
        height={size}
        viewBox="0 0 36 36"
        role="img"
        aria-label={master.name}
        className="pointer-events-none shrink-0 select-none"
      >
        <rect
          x="5"
          y="9"
          width="26"
          height="18"
          rx="1.5"
          fill={FALLBACK_FILL}
          stroke={FALLBACK_STROKE}
          strokeWidth="1.25"
          strokeDasharray="3 2"
        />
      </svg>
    );
  }

  return (
    <svg
      width={size}
      height={size}
      viewBox={rendered.viewBox}
      preserveAspectRatio="xMidYMid meet"
      role="img"
      aria-label={master.name}
      className="pointer-events-none shrink-0 select-none overflow-hidden"
    >
      {rendered.items.map((item) =>
        item.kind === 'image' ? (
          <image
            key={item.key}
            href={item.href}
            x={item.x}
            y={item.y}
            width={item.width}
            height={item.height}
            preserveAspectRatio="none"
            transform={item.transform}
          />
        ) : (
          <path
            key={item.key}
            d={item.path.d}
            fill={item.fill}
            fillOpacity={item.fillOpacity}
            stroke={item.stroke}
            strokeOpacity={item.strokeOpacity}
            strokeWidth={item.strokeWidth}
            strokeDasharray={item.strokeDasharray}
            strokeLinejoin="round"
            strokeLinecap="round"
            vectorEffect="non-scaling-stroke"
          />
        ),
      )}
    </svg>
  );
}
