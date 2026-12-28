import { useEffect, useState } from 'react';
import { AlertTriangle, Database, Download, FolderOpen, X } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import {
  deleteAutoSaveSnapshot,
  getAutoSaveSnapshotKey,
  saveAutoSaveSnapshot,
} from '@/utils/autoSaveStorage';
import { saveBytesWithPicker, triggerFallbackDownload } from '@/utils/fileSystemAccess';

const VSDX_MIME = 'application/vnd.ms-visio.drawing.main+xml';

function toVsdxFileName(fileName: string): string {
  const base = fileName.replace(/\.(vsdx|vssx|vstx|vsdm|vssm|vstm|vsd|vss|vst)$/i, '').trim();
  return `${base || 'Drawing1'}.vsdx`;
}

export function SaveBeforeCloseDialog() {
  const pendingCloseDocumentId = useEditorStore((s) => s.pendingCloseDocumentId);
  const openDocuments = useEditorStore((s) => s.openDocuments);
  const activeDocumentId = useEditorStore((s) => s.activeDocumentId);
  const activeDoc = useEditorStore((s) => s.doc);
  const cancelCloseDocument = useEditorStore((s) => s.cancelCloseDocument);
  const closeDocument = useEditorStore((s) => s.closeDocument);
  const saveDocumentBytesForId = useEditorStore((s) => s.saveDocumentBytesForId);
  const updateDocumentMetadata = useEditorStore((s) => s.updateDocumentMetadata);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [busyAction, setBusyAction] = useState<'picker' | 'download' | 'snapshot' | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  useEffect(() => {
    setBusyAction(null);
    setErrorMessage(null);
  }, [pendingCloseDocumentId]);

  useEffect(() => {
    if (!pendingCloseDocumentId) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && busyAction === null) {
        e.preventDefault();
        cancelCloseDocument();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [pendingCloseDocumentId, busyAction, cancelCloseDocument]);

  if (!pendingCloseDocumentId) return null;

  const session = openDocuments.find((s) => s.id === pendingCloseDocumentId);
  if (!session) return null;

  const targetDoc = pendingCloseDocumentId === activeDocumentId ? activeDoc : session.doc;
  const fileName = targetDoc.metadata.fileName || 'Drawing1.vsdx';
  const outName = toVsdxFileName(fileName);

  const handleSaveToFolder = async () => {
    setBusyAction('picker');
    setErrorMessage(null);
    try {
      const bytes = await saveDocumentBytesForId(pendingCloseDocumentId, 'vsdx');
      const result = await saveBytesWithPicker(bytes, outName, 'vsdx');
      if (!result.saved) {
        setStatusMessage('Save cancelled.');
        setBusyAction(null);
        return;
      }
      if (pendingCloseDocumentId === activeDocumentId && result.fileName !== fileName) {
        updateDocumentMetadata({ fileName: result.fileName });
      }
      const prevKey = getAutoSaveSnapshotKey(fileName);
      const nextKey = getAutoSaveSnapshotKey(result.fileName);
      await deleteAutoSaveSnapshot(prevKey);
      if (nextKey !== prevKey) {
        await deleteAutoSaveSnapshot(nextKey);
      }
      setStatusMessage(`Saved "${result.fileName}".`);
      closeDocument(pendingCloseDocumentId);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : String(err));
      setBusyAction(null);
    }
  };

  const handleDownloadCopy = async () => {
    setBusyAction('download');
    setErrorMessage(null);
    try {
      const bytes = await saveDocumentBytesForId(pendingCloseDocumentId, 'vsdx');
      triggerFallbackDownload(bytes, outName, VSDX_MIME);
      setStatusMessage(`Downloaded copy "${outName}".`);
      closeDocument(pendingCloseDocumentId);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : String(err));
      setBusyAction(null);
    }
  };

  const handleSaveSnapshot = async () => {
    setBusyAction('snapshot');
    setErrorMessage(null);
    try {
      const bytes = await saveDocumentBytesForId(pendingCloseDocumentId, 'vsdx');
      const snapshot = await saveAutoSaveSnapshot({
        fileName,
        title: targetDoc.metadata.title,
        savedAt: new Date().toISOString(),
        pageCount: targetDoc.pages.length,
        bytes,
      });
      if (!snapshot) {
        setErrorMessage('Browser snapshot storage (IndexedDB) is unavailable in this browser.');
        setBusyAction(null);
        return;
      }
      setStatusMessage(`Saved recovery snapshot for "${fileName}".`);
      closeDocument(pendingCloseDocumentId);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : String(err));
      setBusyAction(null);
    }
  };

  const isBusy = busyAction !== null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="save-before-close-title"
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/35 p-4"
    >
      <div className="w-[460px] max-w-full overflow-hidden rounded-[4px] border border-[#C8C6C4] bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-[#E1DFDD] bg-[#F3F2F1] px-4 py-2.5">
          <div className="flex items-center gap-2">
            <AlertTriangle className="h-4 w-4 text-[#C43E1C]" />
            <h2 id="save-before-close-title" className="text-[12.5px] font-semibold text-[#201F1E]">
              Save changes before closing?
            </h2>
          </div>
          <button
            type="button"
            disabled={isBusy}
            onClick={cancelCloseDocument}
            aria-label="Cancel and keep document open"
            className="rounded p-1 text-[#605E5C] transition-colors hover:bg-[#E1DFDD] hover:text-[#201F1E] disabled:opacity-40"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>

        {/* Body */}
        <div className="space-y-3 p-4 text-[11.5px] text-[#323130]">
          <p>
            You have unsaved changes in{' '}
            <span className="font-semibold text-[#201F1E]">{fileName}</span>. Choose how you want
            to save your work before closing this sheet:
          </p>

          <div className="space-y-2">
            <button
              type="button"
              disabled={isBusy}
              onClick={() => void handleSaveToFolder()}
              className="flex w-full items-start gap-3 rounded-[3px] border border-[#2B579A] bg-[#2B579A] px-3 py-2.5 text-left text-white transition-colors hover:bg-[#1E3F73] disabled:opacity-50"
            >
              <FolderOpen className="mt-0.5 h-4 w-4 shrink-0" />
              <div className="min-w-0 flex-1">
                <div className="text-[12px] font-semibold">
                  {busyAction === 'picker'
                    ? 'Opening directory...'
                    : 'Open Directory & Save Over'}
                </div>
                <div className="text-[10.5px] text-white/85">
                  Choose the folder to overwrite an existing file or save as {outName}
                </div>
              </div>
            </button>

            <button
              type="button"
              disabled={isBusy}
              onClick={() => void handleDownloadCopy()}
              className="flex w-full items-start gap-3 rounded-[3px] border border-[#C8C6C4] bg-white px-3 py-2 text-left text-[#201F1E] transition-colors hover:border-[#2B579A] hover:bg-[#F3F8FE] disabled:opacity-50"
            >
              <Download className="mt-0.5 h-4 w-4 shrink-0 text-[#2B579A]" />
              <div className="min-w-0 flex-1">
                <div className="text-[12px] font-semibold">
                  {busyAction === 'download' ? 'Preparing download...' : 'Save a Copy (Download)'}
                </div>
                <div className="text-[10.5px] text-[#605E5C]">
                  Download {outName} directly to your browser Downloads folder
                </div>
              </div>
            </button>

            <button
              type="button"
              disabled={isBusy}
              onClick={() => void handleSaveSnapshot()}
              className="flex w-full items-start gap-3 rounded-[3px] border border-[#C8C6C4] bg-white px-3 py-2 text-left text-[#201F1E] transition-colors hover:border-[#2B579A] hover:bg-[#F3F8FE] disabled:opacity-50"
            >
              <Database className="mt-0.5 h-4 w-4 shrink-0 text-[#2B579A]" />
              <div className="min-w-0 flex-1">
                <div className="text-[12px] font-semibold">
                  {busyAction === 'snapshot'
                    ? 'Saving snapshot...'
                    : 'Save as Snapshot (Browser Storage)'}
                </div>
                <div className="text-[10.5px] text-[#605E5C]">
                  Store a recovery snapshot in this browser so you can restore it later
                </div>
              </div>
            </button>
          </div>

          {errorMessage && (
            <div className="rounded border border-[#F1BBBC] bg-[#FDE7E9] px-2.5 py-1.5 text-[11px] text-[#A4262C]">
              {errorMessage}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between border-t border-[#E1DFDD] bg-[#FAF9F8] px-4 py-2.5">
          <button
            type="button"
            disabled={isBusy}
            onClick={() => closeDocument(pendingCloseDocumentId)}
            className="rounded-[2px] border border-[#F1BBBC] bg-white px-3 py-1 text-[11px] font-medium text-[#A4262C] transition-colors hover:bg-[#FDE7E9] disabled:opacity-40"
          >
            Don&apos;t Save
          </button>
          <button
            type="button"
            disabled={isBusy}
            onClick={cancelCloseDocument}
            className="rounded-[2px] border border-[#C8C6C4] bg-white px-3.5 py-1 text-[11px] text-[#323130] transition-colors hover:bg-[#F3F2F1] disabled:opacity-40"
          >
            Cancel
          </button>
        </div>
      </div>
    </div>
  );
}
