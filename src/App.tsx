import { useEffect } from 'react';
import { ChevronsLeft, ChevronsRight } from 'lucide-react';
import { LayersDialog } from '@/components/Inspectors/LayersDialog';
import { AutoSaveRecoveryBanner } from '@/components/Shell/AutoSaveRecoveryBanner';
import { BackstageMenu } from '@/components/Shell/BackstageMenu';
import { CanvasWorkspace } from '@/components/Shell/CanvasWorkspace';
import { DocumentTabs } from '@/components/Shell/DocumentTabs';
import { InspectorDock } from '@/components/Shell/InspectorDock';
import { PageTabs } from '@/components/Shell/PageTabs';
import { PrintSheetView, triggerBrowserPrint } from '@/components/Shell/PrintSheetView';
import { Ribbon } from '@/components/Shell/Ribbon';
import { SaveBeforeCloseDialog } from '@/components/Shell/SaveBeforeCloseDialog';
import { ShapeSheetDrawer } from '@/components/Shell/ShapeSheetDrawer';
import { StatusBar } from '@/components/Shell/StatusBar';
import { StencilPane } from '@/components/Shell/StencilPane';
import { TitleBar } from '@/components/Shell/TitleBar';
import { VisioDialogs } from '@/components/Shell/VisioDialogs';
import { MasterEditorBanner } from '@/components/Stencils/MasterEditorBanner';
import { findShapeChain } from '@/core/geometry/transforms';
import { resolveShapeCell } from '@/core/shapesheet/inheritance';
import { computeDynamicGrid, SCREEN_DPI } from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';
import {
  deleteAutoSaveSnapshot,
  getAutoSaveSnapshotKey,
  saveAutoSaveSnapshot,
} from '@/utils/autoSaveStorage';
import { saveBytesWithPicker } from '@/utils/fileSystemAccess';

function isEditableTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName.toLowerCase();
  if (tag === 'input' || tag === 'textarea' || tag === 'select') return true;
  if (target.isContentEditable) return true;
  return Boolean(target.closest('[contenteditable="true"]'));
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
      if (!state.hasOpenDocument || !state.hasUnsavedChanges) return;
      inFlight = true;
      void (async () => {
        try {
          const bytes = await state.saveDocumentBytes('vsdx');
          const snapshot = await saveAutoSaveSnapshot({
            fileName: state.doc.metadata.fileName,
            title: state.doc.metadata.title,
            savedAt: new Date().toISOString(),
            pageCount: state.doc.pages.length,
            bytes,
          });
          if (snapshot) {
            state.markDocumentSaved(true);
            state.setStatusMessage(
              `Auto-saved recovery snapshot for "${state.doc.metadata.fileName}".`,
            );
          }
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
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      const state = useEditorStore.getState();
      if (!state.hasOpenDocument) return;
      const anyDirty =
        state.hasUnsavedChanges ||
        state.openDocuments.some(
          (session) => session.id !== state.activeDocumentId && session.hasUnsavedChanges,
        );
      if (!anyDirty) return;
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, []);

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
            const prevName = store.doc.metadata.fileName;
            const bytes = await store.saveDocumentBytes('vsdx');
            const outName =
              prevName.replace(
                /\.(vsdx|vssx|vstx|vsdm|vssm|vstm|vsd|vss|vst)$/i,
                '',
              ) + '.vsdx';
            const result = await saveBytesWithPicker(bytes, outName, 'vsdx');
            if (result.saved) {
              if (result.fileName !== prevName) {
                store.updateDocumentMetadata({ fileName: result.fileName });
              }
              store.markDocumentSaved(false);
              const prevKey = getAutoSaveSnapshotKey(prevName);
              const nextKey = getAutoSaveSnapshotKey(result.fileName);
              await deleteAutoSaveSnapshot(prevKey);
              if (nextKey !== prevKey) {
                await deleteAutoSaveSnapshot(nextKey);
              }
              store.setStatusMessage(`Saved "${result.fileName}".`);
            } else if (result.method === 'cancelled') {
              store.setStatusMessage('Save cancelled.');
            }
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

      if (!store.hasOpenDocument) return;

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
        store.fitPageToViewport();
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
      if (e.key === 'F1' && mod) {
        e.preventDefault();
        store.toggleViewOption('showRibbon');
        return;
      }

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
        const activePage = store.doc.pages.find((p) => p.id === store.activePageId);
        const step = e.shiftKey
          ? 1 / (SCREEN_DPI * Math.max(0.05, store.zoom))
          : computeDynamicGrid(store.zoom, {
              pageScale: activePage?.sheet.cells.PageScale?.numericValue || 1,
              drawingScale: activePage?.sheet.cells.DrawingScale?.numericValue || 1,
              scaleWithDrawing: store.scaleGridWithDrawing,
            }).minorStepIn;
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
        <AutoSaveRecoveryBanner />

        <div className="flex flex-1 overflow-hidden">
          {showStencilPane ? (
            <StencilPane />
          ) : (
            <button
              type="button"
              title="Expand Shapes Pane"
              aria-label="Expand Shapes Pane"
              onClick={() => useEditorStore.getState().toggleViewOption('showStencilPane')}
              className="no-print flex w-6 shrink-0 flex-col items-center gap-2 border-r border-[#D2D0CE] bg-[#F3F2F1] py-2 text-[#605E5C] transition-colors hover:bg-[#E1DFDD] hover:text-[#201F1E]"
            >
              <ChevronsRight className="h-3.5 w-3.5 shrink-0" />
              <span
                className="text-[10px] font-medium tracking-wide"
                style={{ writingMode: 'vertical-rl' }}
              >
                Shapes
              </span>
            </button>
          )}

          <div className="flex flex-1 flex-col overflow-hidden">
            <DocumentTabs />
            <MasterEditorBanner />
            <CanvasWorkspace />
            <PageTabs />
            <ShapeSheetDrawer />
          </div>

          {showInspectorPane ? (
            <InspectorDock />
          ) : (
            <button
              type="button"
              title="Expand Inspector Pane"
              aria-label="Expand Inspector Pane"
              onClick={() => useEditorStore.getState().toggleViewOption('showInspectorPane')}
              className="no-print flex w-6 shrink-0 flex-col items-center gap-2 border-l border-[#D2D0CE] bg-[#F3F2F1] py-2 text-[#605E5C] transition-colors hover:bg-[#E1DFDD] hover:text-[#201F1E]"
            >
              <ChevronsLeft className="h-3.5 w-3.5 shrink-0" />
              <span
                className="text-[10px] font-medium tracking-wide"
                style={{ writingMode: 'vertical-rl' }}
              >
                Inspector
              </span>
            </button>
          )}
        </div>

        <StatusBar />

        {/* Overlays & Dialogs */}
        <BackstageMenu />
        <LayersDialog />
        <VisioDialogs />
        <SaveBeforeCloseDialog />
      </div>

      <PrintSheetView />
    </>
  );
}

export default App;
