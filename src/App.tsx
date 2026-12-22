import { useEffect } from 'react';
import { LayersDialog } from '@/components/Inspectors/LayersDialog';
import { BackstageMenu } from '@/components/Shell/BackstageMenu';
import { CanvasWorkspace } from '@/components/Shell/CanvasWorkspace';
import { InspectorDock } from '@/components/Shell/InspectorDock';
import { PageTabs } from '@/components/Shell/PageTabs';
import { PrintSheetView, triggerBrowserPrint } from '@/components/Shell/PrintSheetView';
import { Ribbon } from '@/components/Shell/Ribbon';
import { ShapeSheetDrawer } from '@/components/Shell/ShapeSheetDrawer';
import { StatusBar } from '@/components/Shell/StatusBar';
import { StencilPane } from '@/components/Shell/StencilPane';
import { TitleBar } from '@/components/Shell/TitleBar';
import { VisioDialogs } from '@/components/Shell/VisioDialogs';
import { MasterEditorBanner } from '@/components/Stencils/MasterEditorBanner';
import { formatAutoSaveFileName } from '@/core/formats/autoSave';
import { findShapeChain } from '@/core/geometry/transforms';
import { resolveShapeCell } from '@/core/shapesheet/inheritance';
import { computeDynamicGrid, SCREEN_DPI } from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';

function isEditableTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName.toLowerCase();
  if (tag === 'input' || tag === 'textarea' || tag === 'select') return true;
  if (target.isContentEditable) return true;
  return Boolean(target.closest('[contenteditable="true"]'));
}

function triggerSaveDownload(bytes: Uint8Array, fileName: string): void {
  const copy = new Uint8Array(bytes);
  const blob = new Blob([copy], { type: 'application/octet-stream' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function App() {
  const showStencilPane = useEditorStore((s) => s.showStencilPane);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const autoSaveEnabled = useEditorStore((s) => s.autoSaveEnabled);
  const autoSaveIntervalMinutes = useEditorStore((s) => s.autoSaveIntervalMinutes);

  useEffect(() => {
    if (!autoSaveEnabled) return;
    let inFlight = false;
    const intervalMs = Math.max(1, autoSaveIntervalMinutes) * 60_000;
    const timer = window.setInterval(() => {
      if (inFlight) return;
      const state = useEditorStore.getState();
      if (!state.hasUnsavedChanges) return;
      inFlight = true;
      void (async () => {
        try {
          const bytes = await state.saveDocumentBytes('vsdx');
          const outName = formatAutoSaveFileName(state.doc.metadata.fileName, 'vsdx');
          triggerSaveDownload(bytes, outName);
          state.markDocumentSaved(true);
          state.setStatusMessage(`Auto-saved "${outName}".`);
        } catch (err) {
          state.setStatusMessage(
            `Auto-save failed: ${err instanceof Error ? err.message : String(err)}`,
          );
        } finally {
          inFlight = false;
        }
      })();
    }, intervalMs);

    return () => {
      window.clearInterval(timer);
    };
  }, [autoSaveEnabled, autoSaveIntervalMinutes]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const store = useEditorStore.getState();
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();
      const inInput = isEditableTarget(e.target);

      // Escape closes Backstage / dialogs or reverts to Pointer tool
      if (e.key === 'Escape') {
        if (store.showBackstage) {
          e.preventDefault();
          store.setShowBackstage(false);
          return;
        }
        if (store.showLayersDialog) {
          e.preventDefault();
          store.setDialogOpen('layers', false);
          return;
        }
        if (store.showPageSetupDialog) {
          e.preventDefault();
          store.setDialogOpen('pageSetup', false);
          return;
        }
        if (store.showProtectionDialog) {
          e.preventDefault();
          store.setDialogOpen('protection', false);
          return;
        }
        if (store.showVisualAidsDialog) {
          e.preventDefault();
          store.setDialogOpen('visualAids', false);
          return;
        }
        if (store.formatPainterStyle !== null) {
          e.preventDefault();
          store.cancelFormatPainter();
          return;
        }
        if (!inInput) {
          store.setActiveTool('pointer');
        }
        return;
      }

      // Skip canvas/editor shortcuts when typing in form fields
      if (inInput) return;

      // File shortcuts
      if (mod && !e.shiftKey && key === 's') {
        e.preventDefault();
        void (async () => {
          try {
            const bytes = await store.saveDocumentBytes('vsdx');
            const outName =
              store.doc.metadata.fileName.replace(
                /\.(vsdx|vssx|vstx|vsdm|vssm|vstm|vsd|vss|vst)$/i,
                '',
              ) + '.vsdx';
            triggerSaveDownload(bytes, outName);
            store.markDocumentSaved(false);
          } catch (err) {
            store.setStatusMessage(
              `Save failed: ${err instanceof Error ? err.message : String(err)}`,
            );
          }
        })();
        return;
      }

      if (mod && !e.shiftKey && key === 'o') {
        e.preventDefault();
        store.setShowBackstage(true);
        window.dispatchEvent(
          new CustomEvent('openvisio:backstage-section', { detail: 'open' }),
        );
        return;
      }

      if (mod && !e.shiftKey && key === 'p') {
        e.preventDefault();
        triggerBrowserPrint();
        return;
      }

      // History shortcuts
      if (mod && !e.shiftKey && key === 'z') {
        e.preventDefault();
        store.undo();
        return;
      }

      if ((mod && !e.shiftKey && key === 'y') || (mod && e.shiftKey && key === 'z')) {
        e.preventDefault();
        store.redo();
        return;
      }

      // Clipboard shortcuts
      if (mod && !e.shiftKey && key === 'c') {
        if (store.selectedShapeIds.length > 0) {
          e.preventDefault();
          store.copySelectedShapes();
        }
        return;
      }

      if (mod && !e.shiftKey && key === 'x') {
        if (store.selectedShapeIds.length > 0) {
          e.preventDefault();
          store.cutSelectedShapes();
        }
        return;
      }

      if (mod && !e.shiftKey && key === 'v') {
        if (store.clipboard.length > 0) {
          e.preventDefault();
          store.pasteShapes();
        }
        return;
      }

      // Edit & Arrange shortcuts
      if (mod && !e.shiftKey && key === 'd') {
        e.preventDefault();
        store.duplicateSelectedShapes();
        return;
      }

      if (mod && !e.shiftKey && key === 'a') {
        e.preventDefault();
        store.selectAllShapes();
        return;
      }

      if (mod && !e.shiftKey && key === 'g') {
        e.preventDefault();
        store.groupSelectedShapes();
        return;
      }

      if (mod && e.shiftKey && key === 'u') {
        e.preventDefault();
        store.ungroupSelectedShapes();
        return;
      }

      if (mod && e.shiftKey && key === 'w') {
        e.preventDefault();
        store.setZoom(0.9);
        return;
      }

      // Visio Tool shortcuts
      if (mod && !e.shiftKey) {
        switch (e.key) {
          case '1':
            e.preventDefault();
            store.setActiveTool('pointer');
            return;
          case '2':
            e.preventDefault();
            store.setActiveTool('text');
            return;
          case '3':
            e.preventDefault();
            store.setActiveTool('connector');
            return;
          case '4':
            e.preventDefault();
            store.setActiveTool('connectionPoint');
            return;
          case '6':
            e.preventDefault();
            store.setActiveTool('line');
            return;
          case '8':
            e.preventDefault();
            store.setActiveTool('rectangle');
            return;
          case '9':
            e.preventDefault();
            store.setActiveTool('ellipse');
            return;
          default:
            break;
        }
      }

      // Function keys
      if (e.key === 'F2' && e.shiftKey) {
        e.preventDefault();
        store.toggleViewOption('showShapeSheet');
        return;
      }

      if (e.key === 'F2' && !e.shiftKey && !mod) {
        if (store.selectedShapeIds.length > 0) {
          e.preventDefault();
          store.setEditingTextShapeId(store.selectedShapeIds[0]);
        }
        return;
      }

      // Delete selected connection point or shapes
      if ((e.key === 'Delete' || e.key === 'Backspace') && !mod) {
        if (store.editingTextShapeId === null) {
          if (store.selectedConnectionPoint !== null) {
            e.preventDefault();
            store.deleteSelectedConnectionPoint();
            return;
          }
          if (store.selectedShapeIds.length > 0) {
            e.preventDefault();
            store.deleteSelectedShapes();
          }
        }
        return;
      }

      // Arrow key nudging (shapes or selected connection point)
      if (
        !mod &&
        !e.altKey &&
        store.editingTextShapeId === null &&
        (e.key === 'ArrowUp' ||
          e.key === 'ArrowDown' ||
          e.key === 'ArrowLeft' ||
          e.key === 'ArrowRight') &&
        (store.selectedConnectionPoint !== null || store.selectedShapeIds.length > 0)
      ) {
        e.preventDefault();
        const step = e.shiftKey
          ? 1 / (SCREEN_DPI * Math.max(0.05, store.zoom))
          : computeDynamicGrid(store.zoom).minorStepIn;
        const dx = e.key === 'ArrowRight' ? step : e.key === 'ArrowLeft' ? -step : 0;
        const dy = e.key === 'ArrowUp' ? step : e.key === 'ArrowDown' ? -step : 0;

        if (store.selectedConnectionPoint !== null) {
          const cp = store.selectedConnectionPoint;
          const page = store.doc.pages.find((p) => p.id === store.activePageId);
          const chain = page ? findShapeChain(page.shapes, cp.shapeId) : null;
          const shape = chain && chain.length > 0 ? chain[chain.length - 1] : undefined;
          if (shape) {
            const rowKey = cp.rowName ?? cp.rowIndex;
            const xCell = resolveShapeCell(store.doc, shape, 'X', 'Connection', rowKey)?.cell;
            const yCell = resolveShapeCell(store.doc, shape, 'Y', 'Connection', rowKey)?.cell;
            const rawX = xCell?.numericValue ?? Number(xCell?.value ?? 0);
            const rawY = yCell?.numericValue ?? Number(yCell?.value ?? 0);
            const curX = Number.isFinite(rawX) ? rawX : 0;
            const curY = Number.isFinite(rawY) ? rawY : 0;
            store.moveConnectionPoint(cp.shapeId, rowKey, curX + dx, curY + dy);
          }
        } else {
          store.moveSelectedShapes(dx, dy);
        }
        return;
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  return (
    <>
      <div className="no-print flex h-screen w-screen flex-col overflow-hidden bg-[#F3F2F1]">
        <TitleBar />
        <Ribbon />

        <div className="flex flex-1 overflow-hidden">
          {showStencilPane && <StencilPane />}

          <div className="flex flex-1 flex-col overflow-hidden">
            <MasterEditorBanner />
            <CanvasWorkspace />
            <PageTabs />
            <ShapeSheetDrawer />
          </div>

          {showInspectorPane && <InspectorDock />}
        </div>

        <StatusBar />

        {/* Overlays & Dialogs */}
        <BackstageMenu />
        <LayersDialog />
        <VisioDialogs />
      </div>

      <PrintSheetView />
    </>
  );
}

export default App;
