import { AlertTriangle, CheckCircle2, Maximize2, Table2, X } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import type { VShape } from '@/types/visio';

function findShapeRecursive(shapes: readonly VShape[], id: number): VShape | undefined {
  for (const s of shapes) {
    if (s.id === id) return s;
    if (s.shapes.length > 0) {
      const found = findShapeRecursive(s.shapes, id);
      if (found) return found;
    }
  }
  return undefined;
}

function readCellNumber(raw: number | undefined, value: string | undefined, fallback = 0): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

export function StatusBar() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const pages = useEditorStore((s) => s.doc.pages);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const statusMessage = useEditorStore((s) => s.statusMessage);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);
  const diagnostics = useEditorStore((s) => s.diagnostics);
  const activityLog = useEditorStore((s) => s.activityLog);
  const autoSaveEnabled = useEditorStore((s) => s.autoSaveEnabled);
  const lastAutoSavedAt = useEditorStore((s) => s.lastAutoSavedAt);
  const hasUnsavedChanges = useEditorStore((s) => s.hasUnsavedChanges);
  const zoom = useEditorStore((s) => s.zoom);
  const setZoom = useEditorStore((s) => s.setZoom);
  const fitPageToViewport = useEditorStore((s) => s.fitPageToViewport);
  const showShapeSheet = useEditorStore((s) => s.showShapeSheet);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const setActiveInspectorTab = useEditorStore((s) => s.setActiveInspectorTab);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);

  const pageIdx = Math.max(0, pages.findIndex((p) => p.id === activePageId));
  const page = pages[pageIdx] ?? pages[0];
  const shape =
    selectedShapeIds.length > 0 && page
      ? findShapeRecursive(page.shapes, selectedShapeIds[0])
      : undefined;

  const widthIn = shape ? readCellNumber(shape.sheet.cells.Width?.numericValue, shape.sheet.cells.Width?.value) : 0;
  const heightIn = shape ? readCellNumber(shape.sheet.cells.Height?.numericValue, shape.sheet.cells.Height?.value) : 0;
  const angleRad = shape ? readCellNumber(shape.sheet.cells.Angle?.numericValue, shape.sheet.cells.Angle?.value) : 0;
  const angleDeg = (angleRad * 180) / Math.PI;

  const errorCount =
    activityLog.length > 0
      ? activityLog.filter((e) => e.severity === 'error').length
      : diagnostics.filter((msg) => /error|circular/i.test(msg)).length;
  const warningCount =
    activityLog.length > 0
      ? activityLog.filter((e) => e.severity === 'warning').length
      : diagnostics.length - errorCount;

  const openDiagnostics = () => {
    if (!showInspectorPane) {
      toggleViewOption('showInspectorPane');
    }
    setActiveInspectorTab('panExplorer');
    window.dispatchEvent(new CustomEvent('openvisio:expand-explorer'));
  };

  return (
    <footer className="no-print flex h-6 shrink-0 items-center justify-between border-t border-[#D2D0CE] bg-[#F3F2F1] px-2.5 text-[11px] text-[#605E5C] select-none">
      {/* Left: Page & Shape Readout */}
      <div className="flex min-w-0 items-center gap-3">
        <span className="shrink-0 font-medium text-[#323130]">
          {hasOpenDocument ? (
            <>
              Page {pageIdx + 1} of {pages.length}
              {page?.isBackground ? ' (Bg)' : ''}
            </>
          ) : (
            <span className="text-[#A19F9D]">No document open</span>
          )}
        </span>

        {hasOpenDocument && shape && (
          <span className="shrink-0 border-l border-[#D2D0CE] pl-3 tabular-nums">
            W: {widthIn.toFixed(2)} in | H: {heightIn.toFixed(2)} in | Angle:{' '}
            {angleDeg.toFixed(1)}°
          </span>
        )}

        {statusMessage && (
          <span className="flex min-w-0 items-center gap-1 border-l border-[#D2D0CE] pl-3 text-[#2B579A]">
            <span className="truncate max-w-[300px]">{statusMessage}</span>
            <button
              type="button"
              onClick={() => setStatusMessage(null)}
              title="Dismiss message"
              className="shrink-0 rounded p-0.5 hover:bg-[#E1DFDD]"
            >
              <X className="h-2.5 w-2.5" />
            </button>
          </span>
        )}
      </div>

      {/* Right: AutoSave + Diagnostics + ShapeSheet + Zoom */}
      <div className="flex shrink-0 items-center gap-2.5">
        {autoSaveEnabled ? (
          <span
            title={
              lastAutoSavedAt
                ? `Last auto-saved to browser recovery storage (IndexedDB) at ${new Date(lastAutoSavedAt).toLocaleTimeString()}`
                : 'AutoSave to browser recovery storage (IndexedDB) is enabled'
            }
            className="flex items-center gap-1 rounded bg-[#DFF6DD] px-1.5 py-0.5 text-[10px] font-medium text-[#107C10]"
          >
            <span className="h-1.5 w-1.5 rounded-full bg-[#107C10]" />
            <span>
              {lastAutoSavedAt
                ? `AutoSave: ${new Date(lastAutoSavedAt).toLocaleTimeString([], {
                    hour: '2-digit',
                    minute: '2-digit',
                    hour12: false,
                  })}`
                : 'AutoSave On'}
            </span>
          </span>
        ) : hasUnsavedChanges ? (
          <span
            title="Document has unsaved changes"
            className="flex items-center gap-1 px-1 py-0.5 text-[10px] font-medium text-[#92400E]"
          >
            <span className="h-1.5 w-1.5 rounded-full bg-[#D97706]" />
            <span>Unsaved</span>
          </span>
        ) : null}

        <button
          type="button"
          onClick={openDiagnostics}
          title="Open Loaded Files & Error Log in Pan & Explorer"
          className={`flex items-center gap-1 rounded px-1.5 py-0.5 text-[10px] font-medium transition-colors ${
            errorCount > 0
              ? 'bg-[#FDE7E9] font-semibold text-[#A4262C] hover:bg-[#F9C6CB]'
              : warningCount > 0
                ? 'bg-[#FEF3C7] font-semibold text-[#92400E] hover:bg-[#FDE68A]'
                : 'text-[#605E5C] hover:bg-[#E1DFDD]'
          }`}
        >
          {errorCount > 0 ? (
            <>
              <span className="h-1.5 w-1.5 rounded-full bg-[#D13438]" />
              <AlertTriangle className="h-3 w-3" />
              <span>
                {errorCount} error{errorCount === 1 ? '' : 's'}
                {warningCount > 0 ? `, ${warningCount} warn` : ''}
              </span>
            </>
          ) : warningCount > 0 ? (
            <>
              <span className="h-1.5 w-1.5 rounded-full bg-[#D97706]" />
              <AlertTriangle className="h-3 w-3" />
              <span>
                {warningCount} warning{warningCount === 1 ? '' : 's'}
              </span>
            </>
          ) : (
            <>
              <CheckCircle2 className="h-3 w-3 text-[#107C10]" />
              <span>Log</span>
            </>
          )}
        </button>

        <button
          type="button"
          disabled={!hasOpenDocument}
          onClick={() => toggleViewOption('showShapeSheet')}
          title="Toggle ShapeSheet (Shift+F2)"
          className={`flex items-center gap-1 rounded px-1.5 py-0.5 disabled:cursor-not-allowed disabled:opacity-45 ${
            showShapeSheet && hasOpenDocument ? 'bg-[#E1ECFA] font-medium text-[#2B579A]' : 'hover:bg-[#E1DFDD]'
          }`}
        >
          <Table2 className="h-3 w-3" />
          ShapeSheet
        </button>

        <div
          className={`flex items-center gap-1.5 border-l border-[#D2D0CE] pl-2.5 ${
            !hasOpenDocument ? 'pointer-events-none opacity-45' : ''
          }`}
        >
          <input
            type="range"
            min={0.1}
            max={4}
            step={0.05}
            value={zoom}
            disabled={!hasOpenDocument}
            aria-label="Zoom level"
            onChange={(e) => setZoom(Number(e.target.value))}
            className="h-1 w-24 accent-[#2B579A]"
          />
          <span className="w-9 text-right tabular-nums">{Math.round(zoom * 100)}%</span>
          <button
            type="button"
            disabled={!hasOpenDocument}
            onClick={() => fitPageToViewport()}
            title="Fit Page (Ctrl+Shift+W)"
            className="rounded p-0.5 hover:bg-[#E1DFDD] hover:text-[#2B579A] disabled:cursor-not-allowed"
          >
            <Maximize2 className="h-3 w-3" />
          </button>
        </div>
      </div>
    </footer>
  );
}
