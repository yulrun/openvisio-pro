/**
 * Print Tiling & Page-Break Calculation Engine.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP.
 */

import type { VCell, VPage } from '@/types/visio';

/** Supported standard print paper sizes. */
export type PaperSizeId = 'letter' | 'legal' | 'tabloid' | 'a4' | 'a3' | 'archD' | 'archE';

/** Standard paper size table (portrait dimensions in inches). */
export const PAPER_SIZES: Record<PaperSizeId, { name: string; widthIn: number; heightIn: number }> = {
  letter: { name: 'Letter', widthIn: 8.5, heightIn: 11 },
  legal: { name: 'Legal', widthIn: 8.5, heightIn: 14 },
  tabloid: { name: 'Tabloid', widthIn: 11, heightIn: 17 },
  a4: { name: 'A4', widthIn: 8.27, heightIn: 11.69 },
  a3: { name: 'A3', widthIn: 11.69, heightIn: 16.54 },
  archD: { name: 'Arch D', widthIn: 24, heightIn: 36 },
  archE: { name: 'Arch E', widthIn: 36, heightIn: 48 },
};

/** Single printed tile mapped onto Visio page coordinates (bottom-left Y-up inches). */
export interface PrintTile {
  /** Zero-based row index from top of drawing (0 = topmost row). */
  row: number;
  /** Zero-based column index from left of drawing (0 = leftmost column). */
  col: number;
  /** 1-based print sheet sequence number (row-major, top-left to bottom-right). */
  pageNumber: number;
  /** Left edge of the full printable tile rectangle in Visio page inches. */
  x: number;
  /** Bottom edge of the full printable tile rectangle in Visio page inches (Y-up). */
  y: number;
  /** Width of the full printable tile rectangle in Visio page inches. */
  width: number;
  /** Height of the full printable tile rectangle in Visio page inches. */
  height: number;
  /** Left edge of the clipped drawing content intersecting this tile (Visio page inches). */
  contentX: number;
  /** Bottom edge of the clipped drawing content intersecting this tile (Visio page inches). */
  contentY: number;
  /** Width of the clipped drawing content intersecting this tile (Visio page inches). */
  contentWidth: number;
  /** Height of the clipped drawing content intersecting this tile (Visio page inches). */
  contentHeight: number;
}

/** Optional overrides passed to `computePrintTiles` (otherwise read from `page.sheet.cells`). */
export interface PrintTilingOptions {
  paperSize?: PaperSizeId;
  paperWidthIn?: number;
  paperHeightIn?: number;
  orientation?: 'portrait' | 'landscape';
  marginLeftIn?: number;
  marginRightIn?: number;
  marginTopIn?: number;
  marginBottomIn?: number;
  fitToPages?: boolean;
  fitAcross?: number;
  fitDown?: number;
  scale?: number;
}

/** Complete print tiling layout plan including tile grid and dashed page-break lines. */
export interface PrintTilingPlan {
  pageWidth: number;
  pageHeight: number;
  paperWidth: number;
  paperHeight: number;
  printableWidth: number;
  printableHeight: number;
  scale: number;
  cols: number;
  rows: number;
  tiles: PrintTile[];
  /** X coordinates (in Visio page inches) of internal vertical page-break lines. */
  verticalBreaks: number[];
  /** Y coordinates (in Visio page inches, Y-up) of internal horizontal page-break lines. */
  horizontalBreaks: number[];
}

const GRID_EPS = 1e-9;
const MIN_PRINTABLE_IN = 0.01;

/** Map Windows/Visio DEVMODE `PaperKind` numeric IDs to `PaperSizeId`. */
const PAPER_KIND_MAP: Record<number, PaperSizeId> = {
  1: 'letter',  // DMPAPER_LETTER
  3: 'tabloid', // DMPAPER_TABLOID
  4: 'tabloid', // DMPAPER_LEDGER (17x11 Tabloid Landscape)
  5: 'legal',   // DMPAPER_LEGAL
  8: 'a3',      // DMPAPER_A3
  9: 'a4',      // DMPAPER_A4
  25: 'archD',  // Visio/Windows D-sheet
  26: 'archE',  // Visio/Windows E-sheet
  66: 'archD',  // DMPAPER_D_SHEET / Arch D variant
  67: 'archE',  // DMPAPER_E_SHEET / Arch E variant
};

/** Resolve the Windows/Visio DEVMODE `PaperKind` ID for a paper size and orientation. */
export function resolvePaperKindForSize(
  paperSize: PaperSizeId,
  orientation: 'portrait' | 'landscape',
): number {
  switch (paperSize) {
    case 'letter':
      return 1;
    case 'tabloid':
      return orientation === 'landscape' ? 4 : 3;
    case 'legal':
      return 5;
    case 'a3':
      return 8;
    case 'a4':
      return 9;
    case 'archD':
      return 25;
    case 'archE':
      return 26;
  }
}

function readNumericCell(cells: Record<string, VCell>, name: string, fallback: number): number {
  const cell = cells[name];
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }
  return fallback;
}

function readBooleanCell(cells: Record<string, VCell>, name: string, fallback = false): boolean {
  const cell = cells[name];
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return cell.numericValue !== 0;
  }
  const normalized = cell.value?.trim().toLowerCase() ?? '';
  if (normalized === '1' || normalized === 'true') return true;
  if (normalized === '0' || normalized === 'false' || normalized === '') return false;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) && parsed !== 0;
}

function roundIn(value: number): number {
  const normalized = Object.is(value, -0) ? 0 : value;
  return Number(normalized.toFixed(6));
}

/**
 * Compute the print tiling layout and page-break positions for a Visio page.
 *
 * Defaults are read from `page.sheet.cells` (`PageWidth`, `PageHeight`, `PaperKind`,
 * `PrintPageOrientation`, `PageLeftMargin`/`PageRightMargin`/`PageTopMargin`/`PageBottomMargin`,
 * `PrintFitOnPages`, `PrintPagesAcross`, `PrintPagesDown`, `ScaleX`) and may be selectively
 * overridden via `overrides`.
 */
export function computePrintTiles(
  page: VPage,
  overrides?: PrintTilingOptions,
): PrintTilingPlan {
  const cells = page.sheet.cells;

  const rawPageWidth = readNumericCell(cells, 'PageWidth', PAPER_SIZES.letter.widthIn);
  const rawPageHeight = readNumericCell(cells, 'PageHeight', PAPER_SIZES.letter.heightIn);
  const pageWidth = rawPageWidth > 0 ? rawPageWidth : PAPER_SIZES.letter.widthIn;
  const pageHeight = rawPageHeight > 0 ? rawPageHeight : PAPER_SIZES.letter.heightIn;

  // Resolve base paper size
  const paperKindNum = Math.round(readNumericCell(cells, 'PaperKind', 1));
  const defaultPaperId: PaperSizeId = PAPER_KIND_MAP[paperKindNum] ?? 'letter';
  const paperId: PaperSizeId = overrides?.paperSize ?? defaultPaperId;
  const spec = PAPER_SIZES[paperId];

  const hasCustomDims =
    overrides?.paperWidthIn !== undefined || overrides?.paperHeightIn !== undefined;
  let paperWidth =
    overrides?.paperWidthIn !== undefined && overrides.paperWidthIn > 0
      ? overrides.paperWidthIn
      : spec.widthIn;
  let paperHeight =
    overrides?.paperHeightIn !== undefined && overrides.paperHeightIn > 0
      ? overrides.paperHeightIn
      : spec.heightIn;

  // Apply orientation (1 = Portrait, 2 = Landscape in Visio)
  const cellOrientation =
    Math.round(readNumericCell(cells, 'PrintPageOrientation', 1)) === 2
      ? 'landscape'
      : 'portrait';

  const orientation =
    overrides?.orientation ?? (hasCustomDims ? undefined : cellOrientation);

  if (orientation === 'portrait') {
    const short = Math.min(paperWidth, paperHeight);
    const long = Math.max(paperWidth, paperHeight);
    paperWidth = short;
    paperHeight = long;
  } else if (orientation === 'landscape') {
    const short = Math.min(paperWidth, paperHeight);
    const long = Math.max(paperWidth, paperHeight);
    paperWidth = long;
    paperHeight = short;
  }

  // Margins (in inches)
  const marginLeft = Math.max(
    0,
    overrides?.marginLeftIn ?? readNumericCell(cells, 'PageLeftMargin', 0.25),
  );
  const marginRight = Math.max(
    0,
    overrides?.marginRightIn ?? readNumericCell(cells, 'PageRightMargin', 0.25),
  );
  const marginTop = Math.max(
    0,
    overrides?.marginTopIn ?? readNumericCell(cells, 'PageTopMargin', 0.25),
  );
  const marginBottom = Math.max(
    0,
    overrides?.marginBottomIn ?? readNumericCell(cells, 'PageBottomMargin', 0.25),
  );

  const printableWidth = Math.max(MIN_PRINTABLE_IN, paperWidth - marginLeft - marginRight);
  const printableHeight = Math.max(MIN_PRINTABLE_IN, paperHeight - marginTop - marginBottom);

  // Scale & grid count
  const fitToPages = overrides?.fitToPages ?? readBooleanCell(cells, 'PrintFitOnPages', false);

  let scale: number;
  let cols: number;
  let rows: number;

  if (fitToPages) {
    cols = Math.max(
      1,
      Math.round(overrides?.fitAcross ?? readNumericCell(cells, 'PrintPagesAcross', 1)),
    );
    rows = Math.max(
      1,
      Math.round(overrides?.fitDown ?? readNumericCell(cells, 'PrintPagesDown', 1)),
    );
    scale = Math.min(
      (cols * printableWidth) / pageWidth,
      (rows * printableHeight) / pageHeight,
    );
  } else {
    const rawScale = overrides?.scale ?? readNumericCell(cells, 'ScaleX', 1);
    scale = Number.isFinite(rawScale) && rawScale > 0 ? rawScale : 1;
    // When the drawing page already fits on a single physical paper sheet at 1:1
    // (margins lie inside the sheet bounds), keep it on 1 sheet instead of spilling
    // onto phantom extra tiles due to margin subtraction.
    if (
      Math.abs(scale - 1) <= 1e-4 &&
      pageWidth <= paperWidth + 0.02 &&
      pageHeight <= paperHeight + 0.02
    ) {
      cols = 1;
      rows = 1;
    } else {
      const spanX = printableWidth / scale;
      const spanY = printableHeight / scale;
      cols = Math.max(1, Math.ceil((pageWidth - GRID_EPS) / spanX));
      rows = Math.max(1, Math.ceil((pageHeight - GRID_EPS) / spanY));
    }
  }

  const fitsSingleSheetAtOneToOne =
    !fitToPages && cols === 1 && rows === 1 && Math.abs(scale - 1) <= 1e-4;
  const tileSpanX = fitsSingleSheetAtOneToOne
    ? Math.max(printableWidth, pageWidth)
    : printableWidth / scale;
  const tileSpanY = fitsSingleSheetAtOneToOne
    ? Math.max(printableHeight, pageHeight)
    : printableHeight / scale;

  const tiles: PrintTile[] = [];
  for (let row = 0; row < rows; row += 1) {
    for (let col = 0; col < cols; col += 1) {
      const x = col * tileSpanX;
      const y = pageHeight - (row + 1) * tileSpanY;

      const contentX = Math.max(0, x);
      const contentY = Math.max(0, y);
      const contentRight = Math.min(pageWidth, x + tileSpanX);
      const contentTop = Math.min(pageHeight, y + tileSpanY);

      tiles.push({
        row,
        col,
        pageNumber: row * cols + col + 1,
        x: roundIn(x),
        y: roundIn(y),
        width: roundIn(tileSpanX),
        height: roundIn(tileSpanY),
        contentX: roundIn(contentX),
        contentY: roundIn(contentY),
        contentWidth: roundIn(Math.max(0, contentRight - contentX)),
        contentHeight: roundIn(Math.max(0, contentTop - contentY)),
      });
    }
  }

  const verticalBreaks: number[] = [];
  for (let col = 1; col < cols; col += 1) {
    verticalBreaks.push(roundIn(col * tileSpanX));
  }

  const horizontalBreaks: number[] = [];
  for (let row = 1; row < rows; row += 1) {
    horizontalBreaks.push(roundIn(pageHeight - row * tileSpanY));
  }

  return {
    pageWidth: roundIn(pageWidth),
    pageHeight: roundIn(pageHeight),
    paperWidth: roundIn(paperWidth),
    paperHeight: roundIn(paperHeight),
    printableWidth: roundIn(printableWidth),
    printableHeight: roundIn(printableHeight),
    scale,
    cols,
    rows,
    tiles,
    verticalBreaks,
    horizontalBreaks,
  };
}
