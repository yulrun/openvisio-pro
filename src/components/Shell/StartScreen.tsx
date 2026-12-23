import { useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  Clock,
  FilePlus2,
  FileText,
  FolderOpen,
  Trash2,
  X,
} from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import {
  clearActiveFileHandle,
  openFileWithPicker,
  setActiveFileHandle,
  type FileSystemFileHandleLike,
} from '@/utils/fileSystemAccess';
import {
  clearRecentFiles,
  listRecentFiles,
  openRecentFileHandle,
  RECENT_FILES_UPDATED_EVENT,
  recordRecentFile,
  removeRecentFile,
  type RecentFileRecord,
} from '@/utils/recentFilesStorage';

const ACCEPTED_OPEN_EXTENSIONS = '.vsdx,.vssx,.vstx,.vsdm,.vssm,.vstm,.vsd,.vss,.vst';

export function StartScreen() {
  const newDocument = useEditorStore((s) => s.newDocument);
  const openFileBytes = useEditorStore((s) => s.openFileBytes);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [recentFiles, setRecentFiles] = useState<RecentFileRecord[]>([]);
  const [recentWarning, setRecentWarning] = useState<string | null>(null);
  const [busyLabel, setBusyLabel] = useState<string | null>(null);
  const [isDraggingFile, setIsDraggingFile] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    let cancelled = false;
    const refresh = () => {
      void listRecentFiles().then((records) => {
        if (!cancelled) setRecentFiles(records);
      });
    };
    refresh();
    window.addEventListener(RECENT_FILES_UPDATED_EVENT, refresh);
    return () => {
      cancelled = true;
      window.removeEventListener(RECENT_FILES_UPDATED_EVENT, refresh);
    };
  }, []);

  const handleOpenFile = async (file: File) => {
    setBusyLabel(`Opening ${file.name}...`);
    try {
      const buffer = await file.arrayBuffer();
      await openFileBytes(new Uint8Array(buffer), file.name);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleOpenSheetClick = async () => {
    setRecentWarning(null);
    const picked = await openFileWithPicker();
    if (picked === undefined) {
      fileInputRef.current?.click();
      return;
    }
    if (picked === null) {
      return;
    }
    await handleOpenFile(picked.file);
  };

  const handleDropOpen = async (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDraggingFile(false);
    setRecentWarning(null);

    const item = e.dataTransfer.items?.[0] as
      | (DataTransferItem & { getAsFileSystemHandle?: () => Promise<FileSystemHandle | null> })
      | undefined;

    if (item && typeof item.getAsFileSystemHandle === 'function') {
      try {
        const rawHandle = await item.getAsFileSystemHandle();
        if (rawHandle && rawHandle.kind === 'file') {
          const handle = rawHandle as unknown as FileSystemFileHandleLike;
          const file = await handle.getFile();
          setActiveFileHandle(handle);
          void recordRecentFile({ fileName: file.name, sizeBytes: file.size, handle });
          await handleOpenFile(file);
          return;
        }
      } catch {
        // Fall through to standard DataTransfer file access.
      }
    }

    const file = e.dataTransfer.files?.[0];
    if (file) {
      clearActiveFileHandle();
      await handleOpenFile(file);
    }
  };

  const handleOpenRecent = async (record: RecentFileRecord) => {
    setRecentWarning(null);
    setBusyLabel(`Opening ${record.fileName}...`);
    try {
      const result = await openRecentFileHandle(record);
      if (!result.ok) {
        await removeRecentFile(record.id);
        const warningMsg = `Could not open "${record.fileName}" from its saved folder (${result.reason}). Removed from Recent Files.`;
        setRecentWarning(warningMsg);
        setStatusMessage(warningMsg);
        return;
      }

      setActiveFileHandle(result.handle);
      await openFileBytes(result.bytes, result.file.name);
      void recordRecentFile({
        fileName: result.file.name,
        sizeBytes: result.file.size,
        handle: result.handle,
      });
    } catch (err) {
      await removeRecentFile(record.id);
      const reason = err instanceof Error ? err.message : String(err);
      const warningMsg = `Could not open "${record.fileName}" (${reason}). Removed from Recent Files.`;
      setRecentWarning(warningMsg);
      setStatusMessage(warningMsg);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleRemoveRecent = async (record: RecentFileRecord) => {
    await removeRecentFile(record.id);
    setStatusMessage(`Removed "${record.fileName}" from Recent Files.`);
  };

  const handleClearRecent = async () => {
    await clearRecentFiles();
    setRecentWarning(null);
    setStatusMessage('Cleared Recent Files list.');
  };

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        setIsDraggingFile(true);
      }}
      onDragLeave={() => setIsDraggingFile(false)}
      onDrop={(e) => void handleDropOpen(e)}
      className={`flex flex-1 items-center justify-center overflow-y-auto p-6 transition-colors ${
        isDraggingFile ? 'bg-[#DCE8F8]' : 'bg-[#E6E5E4]'
      }`}
    >
      <input
        ref={fileInputRef}
        type="file"
        accept={ACCEPTED_OPEN_EXTENSIONS}
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) {
            clearActiveFileHandle();
            void handleOpenFile(file);
          }
          e.target.value = '';
        }}
      />

      <div className="w-full max-w-[540px] rounded border border-[#C8C6C4] bg-white p-6 shadow-sm">
        <div className="text-center">
          <h1 className="text-[20px] font-semibold text-[#201F1E]">OpenVisio Pro</h1>
          <p className="mt-1 text-[12px] text-[#605E5C]">
            Create a new sheet, open a Visio file, or drag and drop a file here.
          </p>
        </div>

        {/* Side-by-side New Sheet & Open Sheet buttons */}
        <div className="mt-5 grid grid-cols-2 gap-3">
          <button
            type="button"
            disabled={busyLabel !== null}
            onClick={() => {
              clearActiveFileHandle();
              newDocument('blank');
            }}
            className="flex flex-col items-center justify-center gap-2 rounded border border-[#2B579A] bg-[#2B579A] px-4 py-5 text-white transition-colors hover:bg-[#1E447E] disabled:opacity-60"
          >
            <FilePlus2 className="h-7 w-7" />
            <span className="text-[13px] font-semibold">New Sheet</span>
            <span className="text-[10px] text-white/80">11×17 Landscape</span>
          </button>

          <button
            type="button"
            disabled={busyLabel !== null}
            onClick={() => void handleOpenSheetClick()}
            className="flex flex-col items-center justify-center gap-2 rounded border border-[#C8C6C4] bg-[#FAF9F8] px-4 py-5 text-[#201F1E] transition-colors hover:border-[#2B579A] hover:bg-[#E1ECFA] disabled:opacity-60"
          >
            <FolderOpen className="h-7 w-7 text-[#2B579A]" />
            <span className="text-[13px] font-semibold">Open Sheet</span>
            <span className="text-[10px] text-[#605E5C]">.vsdx, .vssx, .vsd</span>
          </button>
        </div>

        {busyLabel && (
          <div className="mt-3 rounded border border-[#2B579A]/30 bg-[#E1ECFA] px-3 py-1.5 text-center text-[11px] font-medium text-[#2B579A]">
            {busyLabel}
          </div>
        )}

        {/* Recent Files list */}
        <div className="mt-5 rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4">
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-1.5">
              <Clock className="h-3.5 w-3.5 text-[#2B579A]" />
              <h2 className="text-[12px] font-semibold text-[#201F1E]">Recent Files</h2>
            </div>
            <button
              type="button"
              disabled={recentFiles.length === 0}
              onClick={() => void handleClearRecent()}
              className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-0.5 text-[10px] font-medium text-[#A4262C] hover:border-[#D13438] hover:bg-[#FDE7E9] disabled:cursor-not-allowed disabled:opacity-50"
            >
              <Trash2 className="h-3 w-3" />
              Clear All
            </button>
          </div>

          {recentWarning && (
            <div
              role="alert"
              className="mt-2.5 flex items-start justify-between gap-2 rounded border border-[#D97706]/50 bg-[#FEF3C7] px-3 py-2 text-[11px] text-[#78350F]"
            >
              <div className="flex items-start gap-2">
                <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#B45309]" />
                <span>{recentWarning}</span>
              </div>
              <button
                type="button"
                onClick={() => setRecentWarning(null)}
                aria-label="Dismiss warning"
                className="rounded p-0.5 text-[#92400E] hover:bg-[#FDE68A]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {recentFiles.length === 0 ? (
            <p className="mt-2 text-[11px] text-[#605E5C]">
              No recent files yet. Files opened or saved with the native picker will appear here.
            </p>
          ) : (
            <div className="mt-2.5 max-h-[220px] divide-y divide-[#E1DFDD] overflow-y-auto rounded border border-[#D2D0CE] bg-white">
              {recentFiles.map((entry) => (
                <div
                  key={entry.id}
                  className="flex items-center justify-between gap-2 px-3 py-2 transition-colors hover:bg-[#F3F2F1]"
                >
                  <button
                    type="button"
                    disabled={busyLabel !== null}
                    onClick={() => void handleOpenRecent(entry)}
                    className="flex min-w-0 flex-1 items-center gap-2.5 text-left"
                  >
                    <FileText className="h-4 w-4 shrink-0 text-[#2B579A]" />
                    <div className="min-w-0 flex-1">
                      <div className="truncate text-[12px] font-medium text-[#201F1E]">
                        {entry.fileName}
                      </div>
                      <div className="mt-0.5 flex flex-wrap items-center gap-x-2 text-[10px] text-[#605E5C]">
                        <span>Opened {new Date(entry.lastOpenedAt).toLocaleString()}</span>
                        {typeof entry.sizeBytes === 'number' && (
                          <span>• {Math.max(1, Math.round(entry.sizeBytes / 1024))} KB</span>
                        )}
                        <span className="rounded bg-[#E1ECFA] px-1.5 py-0.2 font-medium text-[#2B579A]">
                          Folder saved
                        </span>
                      </div>
                    </div>
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleRemoveRecent(entry)}
                    title={`Remove "${entry.fileName}" from Recent Files`}
                    aria-label={`Remove ${entry.fileName} from Recent Files`}
                    className="rounded p-1 text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
