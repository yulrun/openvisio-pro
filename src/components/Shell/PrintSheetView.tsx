import { useEffect, useLayoutEffect, useState } from 'react';
import { flushSync } from 'react-dom';
import { renderPageToSvgString } from '@/core/formats/print/pdfExport';
import { computePrintTiles, type PrintTilingPlan } from '@/core/formats/print/tiling';
import { resolvePageCell } from '@/core/shapesheet/inheritance';
import { useEditorStore } from '@/store/useEditorStore';
import type { VPage } from '@/types/visio';

const PRINT_STYLE_ID = 'openvisio-print-page-style';
const PREPARE_PRINT_EVENT = 'openvisio:prepare-print';
const PRINT_DPI = 96;

interface PrintSnapshot {
  svg: string;
  layout: PrintTilingPlan;
  marginLeft: number;
  marginTop: number;
  pageWidth: number;
  pageHeight: number;
}

function readPageMarginIn(page: VPage, cellName: string, fallback = 0.25): number {
  const cell = resolvePageCell(page, cellName)?.cell;
  if (!cell) return fallback;
  if (typeof cell.numericValue === 'number' && Number.isFinite(cell.numericValue)) {
    return Math.max(0, cell.numericValue);
  }
  const trimmed = cell.value?.trim();
  if (trimmed) {
    const parsed = Number(trimmed);
    if (Number.isFinite(parsed)) {
      return Math.max(0, parsed);
    }
  }
  return fallback;
}

function upsertPrintPageStyle(paperWidth: number, paperHeight: number): void {
  if (typeof document === 'undefined' || !document.head) return;
  let styleEl = document.getElementById(PRINT_STYLE_ID) as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = PRINT_STYLE_ID;
    document.head.appendChild(styleEl);
  }
  const nextCss = `@page {\n  size: ${paperWidth}in ${paperHeight}in;\n  margin: 0;\n}\n`;
  if (styleEl.textContent !== nextCss) {
    styleEl.textContent = nextCss;
  }
}

export function triggerBrowserPrint(): void {
  if (typeof window === 'undefined') return;
  window.dispatchEvent(new CustomEvent(PREPARE_PRINT_EVENT));
  window.print();
}

export function PrintSheetView() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const activePage = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];

  const [snapshot, setSnapshot] = useState<PrintSnapshot | null>(null);

  const activeLayout = activePage ? computePrintTiles(activePage) : null;
  const paperWidth = activeLayout?.paperWidth ?? 8.5;
  const paperHeight = activeLayout?.paperHeight ?? 11;

  useEffect(() => {
    upsertPrintPageStyle(paperWidth, paperHeight);
  }, [paperWidth, paperHeight]);

  useEffect(() => {
    return () => {
      const styleEl = document.getElementById(PRINT_STYLE_ID);
      if (styleEl?.parentNode) {
        styleEl.parentNode.removeChild(styleEl);
      }
    };
  }, []);

  useLayoutEffect(() => {
    const preparePrint = () => {
      const state = useEditorStore.getState();
      const page = state.doc.pages.find((p) => p.id === state.activePageId) ?? state.doc.pages[0];
      if (!page) return;

      const layout = computePrintTiles(page);
      const marginLeft = readPageMarginIn(page, 'PageLeftMargin', 0.25);
      const marginTop = readPageMarginIn(page, 'PageTopMargin', 0.25);
      upsertPrintPageStyle(layout.paperWidth, layout.paperHeight);

      const svg = renderPageToSvgString(state.doc, page, {
        forPrint: true,
        includeBackground: true,
        dpi: PRINT_DPI,
      });

      flushSync(() => {
        setSnapshot({
          svg,
          layout,
          marginLeft,
          marginTop,
          pageWidth: layout.pageWidth,
          pageHeight: layout.pageHeight,
        });
      });
    };

    const handleAfterPrint = () => {
      setSnapshot(null);
    };

    window.addEventListener(PREPARE_PRINT_EVENT, preparePrint);
    window.addEventListener('beforeprint', preparePrint);
    window.addEventListener('afterprint', handleAfterPrint);
    return () => {
      window.removeEventListener(PREPARE_PRINT_EVENT, preparePrint);
      window.removeEventListener('beforeprint', preparePrint);
      window.removeEventListener('afterprint', handleAfterPrint);
    };
  }, []);

  if (!snapshot) {
    return <div className="print-only" aria-hidden="true" />;
  }

  const { svg, layout, marginLeft, marginTop, pageWidth, pageHeight } = snapshot;
  const scaledPageWidth = pageWidth * layout.scale;
  const scaledPageHeight = pageHeight * layout.scale;

  return (
    <div className="print-only" aria-hidden="true">
      {layout.tiles.map((tile) => {
        // When a page fits on a single physical sheet at 1:1 (margins lie inside the page bounds),
        // tile.width/height expands to cover the full sheet so shapes print at true 1:1 scale
        // without cropping or shifting right/down by marginLeft/marginTop.
        const isSingleSheetDirect =
          layout.cols === 1 &&
          layout.rows === 1 &&
          (tile.width > layout.printableWidth / layout.scale + 1e-4 ||
            tile.height > layout.printableHeight / layout.scale + 1e-4);

        const viewportLeft = isSingleSheetDirect ? 0 : marginLeft;
        const viewportTop = isSingleSheetDirect ? 0 : marginTop;
        const viewportWidth = isSingleSheetDirect ? layout.paperWidth : layout.printableWidth;
        const viewportHeight = isSingleSheetDirect ? layout.paperHeight : layout.printableHeight;

        // Convert Visio tile coordinates (bottom-left Y-up) to SVG coordinates (top-left Y-down).
        const tileTopSvgIn = pageHeight - (tile.y + tile.height);
        const svgLeftIn = isSingleSheetDirect ? 0 : -tile.x * layout.scale;
        const svgTopIn = isSingleSheetDirect ? 0 : -tileTopSvgIn * layout.scale;

        return (
          <div
            key={tile.pageNumber}
            className="print-sheet"
            style={{
              width: `${layout.paperWidth}in`,
              height: `${layout.paperHeight}in`,
              position: 'relative',
              overflow: 'hidden',
              background: '#FFFFFF',
            }}
          >
            <div
              style={{
                position: 'absolute',
                left: `${viewportLeft}in`,
                top: `${viewportTop}in`,
                width: `${viewportWidth}in`,
                height: `${viewportHeight}in`,
                overflow: 'hidden',
              }}
            >
              <div
                className="[&>svg]:block [&>svg]:h-full [&>svg]:w-full"
                style={{
                  position: 'absolute',
                  left: `${svgLeftIn}in`,
                  top: `${svgTopIn}in`,
                  width: `${scaledPageWidth}in`,
                  height: `${scaledPageHeight}in`,
                }}
                dangerouslySetInnerHTML={{ __html: svg }}
              />
            </div>
          </div>
        );
      })}
    </div>
  );
}
