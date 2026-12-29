import { useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  Check,
  CheckCircle2,
  ClipboardCopy,
  Clock,
  Download,
  FileCode2,
  FileImage,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Info,
  Plus,
  Printer,
  RotateCcw,
  Save,
  ScrollText,
  ShieldCheck,
  Tags,
  Trash2,
  X,
} from 'lucide-react';
import { formatAutoSaveFileName } from '@/core/formats/autoSave';
import {
  exportDocumentToPdf,
  exportPageToPngDataUrl,
  renderPageToSvgString,
} from '@/core/formats/print/pdfExport';
import { triggerBrowserPrint } from '@/components/Shell/PrintSheetView';
import type { VsdxOutputFormat } from '@/core/formats/vsdx/writer';
import {
  useEditorStore,
  type DiagnosticLogEntry,
  type FileLoadLogEntry,
  type TemplateId,
} from '@/store/useEditorStore';
import type { VDocumentMetadata, VShape } from '@/types/visio';
import {
  AUTOSAVE_UPDATED_EVENT,
  clearAllAutoSaveSnapshots,
  deleteAutoSaveSnapshot,
  getAutoSaveSnapshotKey,
  listAutoSaveSnapshots,
  saveAutoSaveSnapshot,
  type AutoSaveSnapshotRecord,
} from '@/utils/autoSaveStorage';
import {
  clearActiveFileHandle,
  openFileWithPicker,
  saveBytesWithPicker,
  setActiveFileHandle,
  supportsFileSystemAccess,
  triggerFallbackDownload,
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

export type BackstageSection = 'info' | 'new' | 'open' | 'save' | 'export';

const ACCEPTED_OPEN_EXTENSIONS = '.vsdx,.vssx,.vstx,.vsdm,.vssm,.vstm,.vsd,.vss,.vst';

const SAVE_FORMATS: Array<{ value: VsdxOutputFormat; label: string; desc: string }> = [
  { value: 'vsdx', label: 'Visio Drawing (*.vsdx)', desc: 'Modern OPC XML drawing (recommended)' },
  { value: 'vssx', label: 'Visio Stencil (*.vssx)', desc: 'Reusable master shape stencil' },
  { value: 'vstx', label: 'Visio Template (*.vstx)', desc: 'Reusable diagram template' },
  { value: 'vsdm', label: 'Macro-Enabled Drawing (*.vsdm)', desc: 'Preserves opaque vbaProject.bin' },
];

const TEMPLATES: Array<{
  id: TemplateId;
  title: string;
  subtitle: string;
  category: string;
}> = [
  {
    id: 'blank',
    title: 'Blank Drawing',
    subtitle: 'Clean US Letter canvas with grid & rulers',
    category: 'General',
  },
  {
    id: 'flowchart',
    title: 'Basic Flowchart',
    subtitle: 'Start/End, Process, Decision & dynamic glue',
    category: 'Process',
  },
  {
    id: 'network',
    title: 'Enterprise Network',
    subtitle: 'Cloud WAN, Firewall, Router, DB & Rack nodes',
    category: 'IT / Network',
  },
  {
    id: 'floorplan',
    title: 'Office Floor Plan',
    subtitle: 'Scaled 1/4" = 1\' architectural layout',
    category: 'Architecture',
  },
];

function triggerBlobDownload(data: BlobPart, fileName: string, mimeType: string): void {
  const blob = new Blob([data], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function replaceExtension(fileName: string, ext: string): string {
  const trimmed = fileName.trim() || 'Drawing1';
  const base = trimmed.replace(/\.(vsdx|vssx|vstx|vsdm|vssm|vstm|vsd|vss|vst)$/i, '');
  return `${base}.${ext}`;
}

function countAllShapes(shapes: readonly VShape[]): number {
  let count = 0;
  for (const s of shapes) {
    count += 1;
    if (s.shapes.length > 0) {
      count += countAllShapes(s.shapes);
    }
  }
  return count;
}

function formatByteSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function BackstageMenu() {
  const showBackstage = useEditorStore((s) => s.showBackstage);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const legacyUpgradePrompt = useEditorStore((s) => s.legacyUpgradePrompt);
  const newDocument = useEditorStore((s) => s.newDocument);
  const openFileBytes = useEditorStore((s) => s.openFileBytes);
  const saveDocumentBytes = useEditorStore((s) => s.saveDocumentBytes);
  const autoSaveEnabled = useEditorStore((s) => s.autoSaveEnabled);
  const autoSaveIntervalMinutes = useEditorStore((s) => s.autoSaveIntervalMinutes);
  const lastAutoSavedAt = useEditorStore((s) => s.lastAutoSavedAt);
  const setAutoSaveEnabled = useEditorStore((s) => s.setAutoSaveEnabled);
  const setAutoSaveIntervalMinutes = useEditorStore((s) => s.setAutoSaveIntervalMinutes);
  const markDocumentSaved = useEditorStore((s) => s.markDocumentSaved);
  const updateDocumentMetadata = useEditorStore((s) => s.updateDocumentMetadata);
  const fileLoadLog = useEditorStore((s) => s.fileLoadLog);
  const activityLog = useEditorStore((s) => s.activityLog);
  const clearActivityLog = useEditorStore((s) => s.clearActivityLog);
  const clearFileLoadLog = useEditorStore((s) => s.clearFileLoadLog);
  const formatLogsReport = useEditorStore((s) => s.formatLogsReport);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);
  const clearRememberedStencils = useEditorStore((s) => s.clearRememberedStencils);
  const stencils = useEditorStore((s) => s.stencils);

  const [section, setSection] = useState<BackstageSection>('new');
  const [saveFormat, setSaveFormat] = useState<VsdxOutputFormat>('vsdx');
  const [saveFileName, setSaveFileName] = useState<string>(() =>
    replaceExtension(doc.metadata.fileName, 'vsdx'),
  );
  const [busyLabel, setBusyLabel] = useState<string | null>(null);
  const [isDraggingFile, setIsDraggingFile] = useState(false);
  const [savedNotice, setSavedNotice] = useState<string | null>(null);
  const [newPropName, setNewPropName] = useState('');
  const [newPropValue, setNewPropValue] = useState('');
  const [copiedLog, setCopiedLog] = useState(false);
  const [recoverySnapshots, setRecoverySnapshots] = useState<AutoSaveSnapshotRecord[]>([]);
  const [recentFiles, setRecentFiles] = useState<RecentFileRecord[]>([]);
  const [recentWarning, setRecentWarning] = useState<string | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const savedTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  useEffect(() => {
    return () => {
      if (savedTimerRef.current) clearTimeout(savedTimerRef.current);
    };
  }, []);

  const flashSaved = (label = 'Saved to document') => {
    setSavedNotice(label);
    if (savedTimerRef.current) clearTimeout(savedTimerRef.current);
    savedTimerRef.current = setTimeout(() => setSavedNotice(null), 1800);
  };

  const handleMetaChange = (patch: Partial<VDocumentMetadata>) => {
    updateDocumentMetadata(patch);
    flashSaved('Saved to document');
  };

  const handleAddCustomProperty = () => {
    const key = newPropName.trim();
    if (!key) return;
    const nextCustom = { ...(doc.metadata.customProperties ?? {}), [key]: newPropValue };
    handleMetaChange({ customProperties: nextCustom });
    setNewPropName('');
    setNewPropValue('');
  };

  const handleUpdateCustomProperty = (key: string, value: string) => {
    const nextCustom = { ...(doc.metadata.customProperties ?? {}), [key]: value };
    handleMetaChange({ customProperties: nextCustom });
  };

  const handleDeleteCustomProperty = (key: string) => {
    const nextCustom = { ...(doc.metadata.customProperties ?? {}) };
    delete nextCustom[key];
    handleMetaChange({ customProperties: nextCustom });
  };

  const handleCopyLog = async () => {
    const report = formatLogsReport();
    try {
      await navigator.clipboard.writeText(report);
      setCopiedLog(true);
      setStatusMessage('Copied diagnostics log to clipboard.');
      setTimeout(() => setCopiedLog(false), 1800);
    } catch {
      setStatusMessage('Unable to copy log to clipboard.');
    }
  };

  const handleDownloadLog = () => {
    const report = formatLogsReport();
    const base = doc.metadata.fileName.replace(/\.[^.]+$/, '') || 'openvisio';
    triggerBlobDownload(report, `${base}-diagnostics.log`, 'text/plain;charset=utf-8');
    setStatusMessage('Downloaded diagnostics log.');
  };

  const handleClearLogs = () => {
    clearActivityLog();
    clearFileLoadLog();
    setStatusMessage('Cleared loaded files and error log.');
  };

  const handleClearSavedStencils = async () => {
    const count = await clearRememberedStencils();
    flashSaved(
      count > 0
        ? `Cleared ${count} saved stencil(s) from IndexedDB`
        : 'Cleared saved stencil storage',
    );
  };

  useEffect(() => {
    setSaveFileName(replaceExtension(doc.metadata.fileName, saveFormat));
  }, [doc.metadata.fileName, saveFormat]);

  useEffect(() => {
    const onSelectSection = (event: Event) => {
      const custom = event as CustomEvent<BackstageSection>;
      if (custom.detail) {
        setSection(custom.detail);
      }
    };
    window.addEventListener('openvisio:backstage-section', onSelectSection);
    return () => window.removeEventListener('openvisio:backstage-section', onSelectSection);
  }, []);

  useEffect(() => {
    if (!showBackstage) return;
    if (legacyUpgradePrompt) {
      setSection('save');
    }
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        setShowBackstage(false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [showBackstage, legacyUpgradePrompt, setShowBackstage]);

  useEffect(() => {
    if (!showBackstage || section !== 'save') return;
    let cancelled = false;
    const refresh = () => {
      void listAutoSaveSnapshots().then((records) => {
        if (!cancelled) setRecoverySnapshots(records);
      });
    };
    refresh();
    window.addEventListener(AUTOSAVE_UPDATED_EVENT, refresh);
    return () => {
      cancelled = true;
      window.removeEventListener(AUTOSAVE_UPDATED_EVENT, refresh);
    };
  }, [showBackstage, section]);

  useEffect(() => {
    if (!showBackstage || section !== 'open') return;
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
  }, [showBackstage, section]);

  if (!showBackstage) return null;

  const activePage = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];
  const totalShapes = doc.pages.reduce((sum, p) => sum + countAllShapes(p.shapes), 0);
  const foregroundPages = doc.pages.filter((p) => !p.isBackground).length;
  const backgroundPages = doc.pages.filter((p) => p.isBackground).length;
  const masterCount = Object.keys(doc.masters).length;

  const handleOpenFile = async (file: File) => {
    setBusyLabel(`Opening ${file.name}...`);
    try {
      const buffer = await file.arrayBuffer();
      await openFileBytes(new Uint8Array(buffer), file.name);
      setShowBackstage(false);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleBrowseOpen = async () => {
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
      setShowBackstage(false);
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

  const handleSave = async () => {
    const targetName = replaceExtension(saveFileName, saveFormat);
    const prevName = doc.metadata.fileName;
    setBusyLabel(`Saving ${targetName}...`);
    try {
      const bytes = await saveDocumentBytes(saveFormat);
      const result = await saveBytesWithPicker(bytes, targetName, saveFormat);
      if (result.saved) {
        if (result.fileName !== prevName) {
          updateDocumentMetadata({ fileName: result.fileName });
        }
        markDocumentSaved(false);
        const prevKey = getAutoSaveSnapshotKey(prevName);
        const nextKey = getAutoSaveSnapshotKey(result.fileName);
        await deleteAutoSaveSnapshot(prevKey);
        if (nextKey !== prevKey) {
          await deleteAutoSaveSnapshot(nextKey);
        }
        setStatusMessage(`Saved "${result.fileName}".`);
        setShowBackstage(false);
      } else if (result.method === 'cancelled') {
        setStatusMessage('Save cancelled.');
      }
    } catch (err) {
      setStatusMessage(`Save failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleAutoSaveNow = async () => {
    const targetName = doc.metadata.fileName || saveFileName;
    setBusyLabel(`Saving recovery snapshot for ${targetName}...`);
    try {
      const bytes = await saveDocumentBytes('vsdx');
      const snapshot = await saveAutoSaveSnapshot({
        fileName: targetName,
        title: doc.metadata.title,
        savedAt: new Date().toISOString(),
        pageCount: doc.pages.length,
        bytes,
      });
      if (snapshot) {
        markDocumentSaved(true);
        setStatusMessage(`Saved recovery snapshot for "${targetName}".`);
      } else {
        setStatusMessage('Browser recovery storage (IndexedDB) is unavailable.');
      }
    } catch (err) {
      setStatusMessage(`Auto-save failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleRestoreSnapshot = async (snapshot: AutoSaveSnapshotRecord) => {
    setBusyLabel(`Restoring ${snapshot.fileName}...`);
    try {
      clearActiveFileHandle();
      await openFileBytes(snapshot.bytes, snapshot.fileName);
      setStatusMessage(`Recovered "${snapshot.fileName}" from browser AutoSave.`);
      setShowBackstage(false);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleDownloadSnapshot = (snapshot: AutoSaveSnapshotRecord) => {
    const outName = formatAutoSaveFileName(snapshot.fileName, 'vsdx');
    triggerFallbackDownload(snapshot.bytes, outName, 'application/octet-stream');
    setStatusMessage(`Downloaded recovery copy "${outName}".`);
  };

  const handleDeleteSnapshot = async (snapshot: AutoSaveSnapshotRecord) => {
    await deleteAutoSaveSnapshot(snapshot.id);
    setStatusMessage(`Deleted recovery snapshot for "${snapshot.fileName}".`);
  };

  const handleClearAllSnapshots = async () => {
    await clearAllAutoSaveSnapshots();
    setStatusMessage('Cleared all browser recovery snapshots.');
  };

  const handleExportPdf = async () => {
    setBusyLabel('Exporting vector PDF...');
    try {
      const bytes = await exportDocumentToPdf(doc);
      const copy = new Uint8Array(bytes);
      triggerBlobDownload(
        copy,
        replaceExtension(doc.metadata.fileName, 'pdf'),
        'application/pdf',
      );
      setStatusMessage('Exported vector PDF.');
    } catch (err) {
      setStatusMessage(`PDF export failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleExportSvg = () => {
    if (!activePage) return;
    try {
      const svg = renderPageToSvgString(doc, activePage, { includeBackground: true, dpi: 96 });
      const base = doc.metadata.fileName.replace(/\.[^.]+$/, '');
      const safePage = activePage.name.replace(/[^\w-]+/g, '_');
      triggerBlobDownload(svg, `${base}_${safePage}.svg`, 'image/svg+xml;charset=utf-8');
      setStatusMessage(`Exported "${activePage.name}" as SVG.`);
    } catch (err) {
      setStatusMessage(`SVG export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const handleExportPng = async () => {
    if (!activePage) return;
    setBusyLabel('Rasterizing PNG...');
    try {
      const dpi = 192;
      const pageW = activePage.sheet.cells.PageWidth?.numericValue ?? 8.5;
      const pageH = activePage.sheet.cells.PageHeight?.numericValue ?? 11;
      const svg = renderPageToSvgString(doc, activePage, { includeBackground: true, dpi: 96 });
      const dataUrl = await exportPageToPngDataUrl(svg, pageW * dpi, pageH * dpi);
      const res = await fetch(dataUrl);
      const blob = await res.blob();
      const base = doc.metadata.fileName.replace(/\.[^.]+$/, '');
      const safePage = activePage.name.replace(/[^\w-]+/g, '_');
      triggerBlobDownload(blob, `${base}_${safePage}.png`, 'image/png');
      setStatusMessage(`Exported "${activePage.name}" as PNG.`);
    } catch (err) {
      setStatusMessage(`PNG export failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handlePrintPreview = () => {
    setShowBackstage(false);
    setTimeout(() => {
      triggerBrowserPrint();
    }, 60);
  };

  const navItems: Array<{ id: BackstageSection; label: string; icon: React.ReactNode }> = [
    { id: 'info', label: 'Info', icon: <Info className="h-4 w-4" /> },
    { id: 'new', label: 'New', icon: <FilePlus2 className="h-4 w-4" /> },
    { id: 'open', label: 'Open', icon: <FolderOpen className="h-4 w-4" /> },
    { id: 'save', label: 'Save / Save As', icon: <Save className="h-4 w-4" /> },
    { id: 'export', label: 'Export & Print', icon: <Download className="h-4 w-4" /> },
  ];

  return (
    <div
      className="no-print fixed inset-0 z-50 flex bg-white text-[#201F1E] select-none"
      role="dialog"
      aria-modal="true"
      aria-label="File Backstage Menu"
    >
      {/* Left Sidebar: Visio Blue */}
      <aside className="flex w-52 shrink-0 flex-col bg-[#2B579A] text-white">
        <div className="flex h-14 items-center px-3">
          <button
            type="button"
            onClick={() => setShowBackstage(false)}
            title="Back to Drawing (Esc)"
            className="flex h-9 w-9 items-center justify-center rounded-full border border-white/40 text-white transition-colors hover:bg-white/15"
          >
            <ArrowLeft className="h-4 w-4" />
          </button>
          <span className="ml-3 text-[13px] font-semibold tracking-wide">OpenVisio Pro</span>
        </div>

        <nav className="mt-2 flex flex-1 flex-col">
          {navItems.map((item) => {
            const active = section === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setSection(item.id)}
                className={`flex items-center gap-2.5 px-5 py-2.5 text-left text-[12px] transition-colors ${
                  active
                    ? 'bg-[#1E447E] font-semibold text-white'
                    : 'text-white/90 hover:bg-white/10'
                }`}
              >
                {item.icon}
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="border-t border-white/15 px-5 py-3 text-[11px] text-white/70">
          Press <kbd className="rounded bg-white/15 px-1 py-0.5 text-[10px]">Esc</kbd> to return
        </div>
      </aside>

      {/* Right Surface */}
      <main className="flex flex-1 flex-col overflow-auto bg-white">
        {busyLabel && (
          <div className="border-b border-[#2B579A]/20 bg-[#E1ECFA] px-8 py-2 text-[12px] font-medium text-[#2B579A]">
            {busyLabel}
          </div>
        )}

        <div className="mx-auto w-full max-w-4xl px-10 py-8">
          {/* NEW */}
          {section === 'new' && (
            <section>
              <h1 className="text-[22px] font-light text-[#201F1E]">New Drawing</h1>
              <p className="mt-1 text-[12px] text-[#605E5C]">
                Select a Visio template to initialize a new ShapeSheet-backed diagram.
              </p>

              <div className="mt-6 grid grid-cols-2 gap-4 lg:grid-cols-4">
                {TEMPLATES.map((tpl) => (
                  <button
                    key={tpl.id}
                    type="button"
                    onClick={() => {
                      clearActiveFileHandle();
                      newDocument(tpl.id);
                    }}
                    className="group flex flex-col overflow-hidden rounded border border-[#D2D0CE] bg-white text-left transition-all hover:border-[#2B579A] hover:shadow-md"
                  >
                    <div className="flex h-36 w-full items-center justify-center border-b border-[#EDEBE9] bg-[#FAF9F8] p-3 transition-colors group-hover:bg-[#E1ECFA]/35">
                      <TemplatePreviewSvg template={tpl.id} />
                    </div>
                    <div className="p-3">
                      <div className="text-[10px] font-medium uppercase tracking-wider text-[#2B579A]">
                        {tpl.category}
                      </div>
                      <div className="mt-0.5 text-[13px] font-semibold text-[#201F1E]">
                        {tpl.title}
                      </div>
                      <div className="mt-1 text-[11px] leading-snug text-[#605E5C]">
                        {tpl.subtitle}
                      </div>
                    </div>
                  </button>
                ))}
              </div>
            </section>
          )}

          {/* OPEN */}
          {section === 'open' && (
            <section>
              <h1 className="text-[22px] font-light text-[#201F1E]">Open</h1>
              <p className="mt-1 text-[12px] text-[#605E5C]">
                Open native Visio OPC XML drawings, stencils, templates, or legacy OLE2 binary files.
              </p>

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

              <div
                onDragOver={(e) => {
                  e.preventDefault();
                  setIsDraggingFile(true);
                }}
                onDragLeave={() => setIsDraggingFile(false)}
                onDrop={(e) => void handleDropOpen(e)}
                className={`mt-6 flex flex-col items-center justify-center rounded border-2 border-dashed px-6 py-10 text-center transition-colors ${
                  isDraggingFile
                    ? 'border-[#2B579A] bg-[#E1ECFA]/60'
                    : 'border-[#C8C6C4] bg-[#FAF9F8]'
                }`}
              >
                <FolderOpen className="h-10 w-10 text-[#2B579A]" />
                <p className="mt-3 text-[13px] font-medium text-[#201F1E]">
                  Drag and drop a Visio file here
                </p>
                <p className="mt-1 text-[11px] text-[#605E5C]">
                  Supports <span className="font-mono">.vsdx</span>,{' '}
                  <span className="font-mono">.vssx</span>, <span className="font-mono">.vstx</span>,{' '}
                  <span className="font-mono">.vsdm</span>, <span className="font-mono">.vssm</span>,{' '}
                  <span className="font-mono">.vstm</span>, <span className="font-mono">.vsd</span>,{' '}
                  <span className="font-mono">.vss</span>, <span className="font-mono">.vst</span>
                </p>
                <button
                  type="button"
                  onClick={() => void handleBrowseOpen()}
                  className="mt-5 rounded bg-[#2B579A] px-5 py-2 text-[12px] font-semibold text-white transition-colors hover:bg-[#1E447E]"
                >
                  Browse Computer...
                </button>
              </div>

              <div className="mt-5 rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5">
                    <Clock className="h-3.5 w-3.5 text-[#2B579A]" />
                    <h2 className="text-[13px] font-semibold text-[#201F1E]">Recent Files</h2>
                  </div>
                  <button
                    type="button"
                    disabled={recentFiles.length === 0}
                    onClick={() => void handleClearRecent()}
                    className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-0.5 text-[11px] font-medium text-[#A4262C] hover:border-[#D13438] hover:bg-[#FDE7E9] disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    <Trash2 className="h-3 w-3" />
                    Clear All
                  </button>
                </div>

                {recentWarning && (
                  <div
                    role="alert"
                    className="mt-3 flex items-start justify-between gap-2 rounded border border-[#D97706]/50 bg-[#FEF3C7] px-3 py-2 text-[11px] text-[#78350F]"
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
                  <p className="mt-2.5 text-[11px] text-[#605E5C]">
                    No recent files recorded yet. Files opened or saved with the native file picker
                    keep their folder access here for quick reopening.
                  </p>
                ) : (
                  <div className="mt-3 divide-y divide-[#E1DFDD] rounded border border-[#D2D0CE] bg-white">
                    {recentFiles.map((entry) => (
                      <div
                        key={entry.id}
                        className="flex items-center justify-between gap-2 px-3 py-2 transition-colors hover:bg-[#F3F2F1]"
                      >
                        <button
                          type="button"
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

              <div className="mt-5 grid grid-cols-1 gap-3 md:grid-cols-2">
                <div className="rounded border border-[#D2D0CE] bg-[#FAF9F8] p-3 text-[11px]">
                  <div className="flex items-center gap-1.5 font-semibold text-[#201F1E]">
                    <CheckCircle2 className="h-3.5 w-3.5 text-[#107C10]" />
                    Lossless OPC XML Round-Trip
                  </div>
                  <p className="mt-1 text-[#605E5C]">
                    Modern <span className="font-mono">.vsdx/.vssx/.vstx</span> archives preserve
                    untouched themes, media, custom XML parts, and relationships byte-for-byte.
                  </p>
                </div>
                <div className="rounded border border-[#D2D0CE] bg-[#FAF9F8] p-3 text-[11px]">
                  <div className="flex items-center gap-1.5 font-semibold text-[#201F1E]">
                    <ShieldCheck className="h-3.5 w-3.5 text-[#2B579A]" />
                    Legacy Binary &amp; Macro Safety
                  </div>
                  <p className="mt-1 text-[#605E5C]">
                    Legacy binary <span className="font-mono">.vsd/.vss/.vst</span> files decode via
                    OLE2 CFB. Macro-enabled files preserve opaque{' '}
                    <span className="font-mono">vbaProject.bin</span> on save without executing VBA.
                  </p>
                </div>
              </div>
            </section>
          )}

          {/* SAVE / SAVE AS */}
          {section === 'save' && (
            <section>
              <h1 className="text-[22px] font-light text-[#201F1E]">Save / Save As</h1>
              <p className="mt-1 text-[12px] text-[#605E5C]">
                Serialize the evaluated ShapeSheet document back to a standard Visio OPC package.
              </p>

              {legacyUpgradePrompt && (
                <div className="mt-4 flex items-start gap-3 rounded border border-[#D97706]/50 bg-[#FEF3C7] px-4 py-3 text-[12px] text-[#78350F]">
                  <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#B45309]" />
                  <div>
                    <div className="font-semibold">
                      Opened legacy binary <span className="font-mono">.vsd/.vss</span> file —
                      Save upgrades non-destructively to <span className="font-mono">.vsdx</span>
                    </div>
                    <p className="mt-0.5 text-[11px] text-[#92400E]">
                      Your original legacy file remains untouched on disk. Downloading below creates a
                      modern Microsoft Visio 2013+ compatible package.
                    </p>
                  </div>
                </div>
              )}

              <div className="mt-6 space-y-4 rounded border border-[#D2D0CE] bg-[#FAF9F8] p-5">
                <div>
                  <label className="block text-[11px] font-semibold text-[#323130]">
                    File name
                  </label>
                  <input
                    type="text"
                    value={saveFileName}
                    onChange={(e) => setSaveFileName(e.target.value)}
                    className="mt-1 w-full rounded border border-[#C8C6C4] bg-white px-3 py-1.5 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                  />
                </div>

                <div>
                  <label className="block text-[11px] font-semibold text-[#323130]">
                    Save as type
                  </label>
                  <div className="mt-1.5 grid grid-cols-1 gap-2 sm:grid-cols-2">
                    {SAVE_FORMATS.map((fmt) => {
                      const active = saveFormat === fmt.value;
                      return (
                        <button
                          key={fmt.value}
                          type="button"
                          onClick={() => setSaveFormat(fmt.value)}
                          className={`flex flex-col rounded border px-3 py-2 text-left transition-colors ${
                            active
                              ? 'border-[#2B579A] bg-[#E1ECFA] text-[#2B579A]'
                              : 'border-[#D2D0CE] bg-white text-[#201F1E] hover:bg-[#F3F2F1]'
                          }`}
                        >
                          <span className="text-[12px] font-semibold">{fmt.label}</span>
                          <span className="text-[10px] text-[#605E5C]">{fmt.desc}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>

                <div className="flex items-center justify-end gap-2 pt-2">
                  <button
                    type="button"
                    onClick={() => setShowBackstage(false)}
                    className="rounded border border-[#C8C6C4] bg-white px-4 py-1.5 text-[12px] text-[#323130] hover:bg-[#F3F2F1]"
                  >
                    Cancel
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleSave()}
                    className="flex items-center gap-1.5 rounded bg-[#2B579A] px-5 py-1.5 text-[12px] font-semibold text-white hover:bg-[#1E447E]"
                  >
                    <Save className="h-3.5 w-3.5" />
                    {supportsFileSystemAccess() ? 'Save' : 'Save & Download'}
                  </button>
                </div>
              </div>

              <div className="mt-4 space-y-3 rounded border border-[#D2D0CE] bg-[#FAF9F8] p-5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h2 className="text-[13px] font-semibold text-[#201F1E]">Auto-Save</h2>
                    <p className="text-[11px] text-[#605E5C]">
                      Periodically stores recovery snapshots in browser storage (IndexedDB) when there are unsaved changes.
                    </p>
                  </div>
                  <label className="flex cursor-pointer items-center gap-2 text-[12px] font-medium text-[#323130]">
                    <input
                      type="checkbox"
                      checked={autoSaveEnabled}
                      onChange={(e) => setAutoSaveEnabled(e.target.checked)}
                      className="h-3.5 w-3.5 accent-[#2B579A]"
                    />
                    Enable periodic auto-save
                  </label>
                </div>

                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label
                      htmlFor="autosave-interval"
                      className="block text-[11px] font-semibold text-[#323130]"
                    >
                      Interval
                    </label>
                    <select
                      id="autosave-interval"
                      value={String(autoSaveIntervalMinutes)}
                      onChange={(e) => setAutoSaveIntervalMinutes(Number(e.target.value))}
                      className="mt-1 w-full rounded border border-[#C8C6C4] bg-white px-2.5 py-1.5 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                    >
                      <option value="1">1 minute</option>
                      <option value="2">2 minutes</option>
                      <option value="5">5 minutes</option>
                      <option value="10">10 minutes</option>
                      <option value="15">15 minutes</option>
                      <option value="30">30 minutes</option>
                    </select>
                  </div>

                  <div>
                    <label
                      htmlFor="autosave-filename-preview"
                      className="block text-[11px] font-semibold text-[#323130]"
                    >
                      Auto-save file name preview
                    </label>
                    <input
                      id="autosave-filename-preview"
                      type="text"
                      readOnly
                      value={formatAutoSaveFileName(saveFileName || doc.metadata.fileName, 'vsdx')}
                      className="mt-1 w-full rounded border border-[#D2D0CE] bg-[#F3F2F1] px-2.5 py-1.5 font-mono text-[11px] text-[#323130] outline-none"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                  <div className="text-[11px] text-[#605E5C]">
                    {lastAutoSavedAt
                      ? `Last auto-saved: ${new Date(lastAutoSavedAt).toLocaleTimeString()}`
                      : 'Not auto-saved yet in this session.'}
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleAutoSaveNow()}
                    className="flex items-center gap-1.5 rounded border border-[#2B579A]/40 bg-white px-3 py-1 text-[11px] font-semibold text-[#2B579A] hover:bg-[#E1ECFA]"
                  >
                    <Save className="h-3 w-3" />
                    Save Snapshot Now
                  </button>
                </div>

                <div className="border-t border-[#E1DFDD] pt-3">
                  <div className="mb-2 flex items-center justify-between gap-2">
                    <h3 className="text-[12px] font-semibold text-[#201F1E]">
                      Browser Recovery Snapshots (AutoSave)
                    </h3>
                    <button
                      type="button"
                      disabled={recoverySnapshots.length === 0}
                      onClick={() => void handleClearAllSnapshots()}
                      className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-0.5 text-[11px] font-medium text-[#A4262C] hover:border-[#D13438] hover:bg-[#FDE7E9] disabled:cursor-not-allowed disabled:opacity-50"
                    >
                      <Trash2 className="h-3 w-3" />
                      Clear All
                    </button>
                  </div>

                  {recoverySnapshots.length === 0 ? (
                    <p className="text-[11px] text-[#605E5C]">
                      No recovery snapshots saved in this browser yet.
                    </p>
                  ) : (
                    <div className="divide-y divide-[#EDEBE9] rounded border border-[#D2D0CE] bg-white">
                      {recoverySnapshots.map((snap) => (
                        <div
                          key={snap.id}
                          className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 text-[11px]"
                        >
                          <div className="min-w-0">
                            <div className="truncate font-semibold text-[#201F1E]">
                              {snap.fileName}
                            </div>
                            <div className="text-[10px] text-[#605E5C]">
                              {formatIso(snap.savedAt)} • {snap.pageCount} page
                              {snap.pageCount === 1 ? '' : 's'} • {formatByteSize(snap.sizeBytes)}
                            </div>
                          </div>
                          <div className="flex shrink-0 items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => void handleRestoreSnapshot(snap)}
                              className="inline-flex items-center gap-1 rounded bg-[#2B579A] px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-[#1E447E]"
                            >
                              <RotateCcw className="h-3 w-3" />
                              Restore
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDownloadSnapshot(snap)}
                              className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-0.5 text-[11px] font-medium text-[#323130] hover:bg-[#F3F2F1]"
                            >
                              <Download className="h-3 w-3" />
                              Download
                            </button>
                            <button
                              type="button"
                              onClick={() => void handleDeleteSnapshot(snap)}
                              title={`Delete snapshot for "${snap.fileName}"`}
                              className="inline-flex items-center gap-1 rounded border border-transparent px-1.5 py-0.5 text-[11px] font-medium text-[#A4262C] hover:border-[#F1707B] hover:bg-[#FDE7E9]"
                            >
                              <Trash2 className="h-3 w-3" />
                              Delete
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            </section>
          )}

          {/* EXPORT */}
          {section === 'export' && (
            <section>
              <h1 className="text-[22px] font-light text-[#201F1E]">Export &amp; Print</h1>
              <p className="mt-1 text-[12px] text-[#605E5C]">
                Produce crisp vector PDFs, standalone SVGs, high-DPI PNGs, or print tiled sheets.
              </p>

              <div className="mt-6 grid grid-cols-1 gap-3 sm:grid-cols-2">
                <ExportCard
                  icon={<FileText className="h-5 w-5 text-[#D13438]" />}
                  title="Vector PDF (Multi-page / Tiled)"
                  description="Exports all foreground pages using each page's paper size, margins, orientation, and print tiling plan."
                  buttonLabel="Export PDF"
                  onClick={() => void handleExportPdf()}
                />
                <ExportCard
                  icon={<FileCode2 className="h-5 w-5 text-[#2B579A]" />}
                  title="Current Page SVG"
                  description={`Exports "${activePage?.name ?? 'Page-1'}" as a standalone vector SVG including linked background pages.`}
                  buttonLabel="Export SVG"
                  onClick={handleExportSvg}
                />
                <ExportCard
                  icon={<FileImage className="h-5 w-5 text-[#107C10]" />}
                  title="Current Page PNG"
                  description={`Rasterizes "${activePage?.name ?? 'Page-1'}" at 192 DPI with crisp white page background.`}
                  buttonLabel="Export PNG"
                  onClick={() => void handleExportPng()}
                />
                <ExportCard
                  icon={<Printer className="h-5 w-5 text-[#475569]" />}
                  title="Browser Print Preview"
                  description="Closes Backstage and launches the browser print dialog using the clean @media print stylesheet."
                  buttonLabel="Print..."
                  onClick={handlePrintPreview}
                />
              </div>
            </section>
          )}

          {/* INFO */}
          {section === 'info' && (
            <section className="space-y-5">
              <div className="flex flex-wrap items-end justify-between gap-2">
                <div>
                  <h1 className="text-[22px] font-light text-[#201F1E]">Info</h1>
                  <p className="mt-1 text-[12px] text-[#605E5C]">
                    Document properties, custom XML metadata, archive preservation status, and file load logs.
                  </p>
                </div>
                {savedNotice && (
                  <span className="inline-flex items-center gap-1 rounded border border-[#107C10]/30 bg-[#DFF6DD] px-2.5 py-1 text-[11px] font-medium text-[#107C10]">
                    <Check className="h-3 w-3" />
                    {savedNotice}
                  </span>
                )}
              </div>

              {legacyUpgradePrompt && (
                <div className="flex items-center justify-between rounded border border-[#D97706]/50 bg-[#FEF3C7] px-4 py-2.5 text-[12px] text-[#78350F]">
                  <div className="flex items-center gap-2">
                    <AlertTriangle className="h-4 w-4 text-[#B45309]" />
                    <span>Legacy binary file loaded — save upgrades non-destructively to .vsdx.</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setSection('save')}
                    className="rounded bg-[#B45309] px-3 py-1 text-[11px] font-semibold text-white hover:bg-[#92400E]"
                  >
                    Upgrade Now
                  </button>
                </div>
              )}

              <div className="grid grid-cols-1 gap-4 lg:grid-cols-5">
                {/* Editable Document Properties */}
                <div className="rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4 lg:col-span-3">
                  <div className="mb-3 flex items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5 text-[12px] font-semibold text-[#2B579A]">
                      <FileSpreadsheet className="h-4 w-4" />
                      Document Properties
                    </div>
                    <span className="text-[10px] text-[#605E5C]">
                      Updates <span className="font-mono">TITLE()</span>, <span className="font-mono">SUBJECT()</span>, <span className="font-mono">CATEGORY()</span> live
                    </span>
                  </div>

                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                    <MetaInput
                      label="Title"
                      value={doc.metadata.title ?? ''}
                      placeholder="Document title"
                      onChange={(value) => handleMetaChange({ title: value })}
                    />
                    <MetaInput
                      label="Subject"
                      value={doc.metadata.subject ?? ''}
                      placeholder="Document subject"
                      onChange={(value) => handleMetaChange({ subject: value })}
                    />
                    <MetaInput
                      label="Author / Creator"
                      value={doc.metadata.creator ?? ''}
                      placeholder="Author name"
                      onChange={(value) => handleMetaChange({ creator: value })}
                    />
                    <MetaInput
                      label="Manager"
                      value={doc.metadata.manager ?? ''}
                      placeholder="Manager name"
                      onChange={(value) => handleMetaChange({ manager: value })}
                    />
                    <MetaInput
                      label="Company"
                      value={doc.metadata.company ?? ''}
                      placeholder="Organization"
                      onChange={(value) => handleMetaChange({ company: value })}
                    />
                    <MetaInput
                      label="Category"
                      value={doc.metadata.category ?? ''}
                      placeholder="Category"
                      onChange={(value) => handleMetaChange({ category: value })}
                    />
                    <MetaInput
                      label="Tags / Keywords"
                      value={doc.metadata.keywords ?? ''}
                      placeholder="tag1, tag2"
                      onChange={(value) => handleMetaChange({ keywords: value })}
                    />
                    <MetaInput
                      label="Hyperlink Base"
                      value={doc.metadata.hyperlinkBase ?? ''}
                      placeholder="https://example.com/"
                      onChange={(value) => handleMetaChange({ hyperlinkBase: value })}
                    />
                    <MetaInput
                      label="Template"
                      value={doc.metadata.template ?? ''}
                      placeholder="Template name"
                      onChange={(value) => handleMetaChange({ template: value })}
                    />
                    <MetaInput
                      label="Language"
                      value={doc.metadata.language ?? ''}
                      placeholder="en-US"
                      onChange={(value) => handleMetaChange({ language: value })}
                    />
                    <div className="sm:col-span-2">
                      <label className="block text-[11px] font-semibold text-[#323130]">
                        Comments / Description
                      </label>
                      <textarea
                        rows={3}
                        value={doc.metadata.description ?? ''}
                        placeholder="Add document comments or summary notes..."
                        onChange={(e) => handleMetaChange({ description: e.target.value })}
                        className="mt-1 w-full resize-y rounded border border-[#C8C6C4] bg-white px-2.5 py-1.5 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                      />
                    </div>
                  </div>
                </div>

                {/* System & Preservation Properties */}
                <div className="rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4 lg:col-span-2">
                  <div className="mb-3 flex items-center gap-1.5 text-[12px] font-semibold text-[#2B579A]">
                    <ShieldCheck className="h-4 w-4" />
                    System &amp; Preservation
                  </div>
                  <dl className="space-y-2 text-[12px]">
                    <InfoRow label="File Name" value={doc.metadata.fileName} />
                    <InfoRow label="Source Format" value={doc.metadata.sourceFormat.toUpperCase()} />
                    <InfoRow label="Created" value={formatIso(doc.metadata.createdAt)} />
                    <InfoRow label="Modified" value={formatIso(doc.metadata.modifiedAt)} />
                    <InfoRow label="Last Modified By" value={doc.metadata.lastModifiedBy || '—'} />
                    <InfoRow
                      label="Last Printed"
                      value={doc.metadata.lastPrintedAt ? formatIso(doc.metadata.lastPrintedAt) : '—'}
                    />
                    <InfoRow
                      label="Pages"
                      value={`${foregroundPages} foreground${backgroundPages > 0 ? `, ${backgroundPages} background` : ''}`}
                    />
                    <InfoRow label="Masters" value={String(masterCount)} />
                    <InfoRow label="Total Shapes" value={String(totalShapes)} />
                    <InfoRow
                      label="Opaque OPC Archive"
                      value={
                        doc.rawOpcArchive
                          ? `Preserved (${formatByteSize(doc.rawOpcArchive.byteLength)})`
                          : 'Generated fresh on save'
                      }
                    />
                    <InfoRow
                      label="VBA Execution"
                      value="Disabled (vbaProject.bin preserved if present)"
                    />
                  </dl>
                  <div className="mt-4 flex items-center justify-between gap-2 border-t border-[#EDEBE9] pt-3">
                    <div>
                      <div className="text-[11px] font-semibold text-[#323130]">
                        Saved Stencils (IndexedDB)
                      </div>
                      <div className="text-[11px] text-[#605E5C]">
                        {stencils.filter((s) => !s.id.startsWith('builtin-')).length} custom stencil(s) currently loaded
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => void handleClearSavedStencils()}
                      className="inline-flex shrink-0 items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[11px] font-medium text-[#323130] hover:bg-[#F3F2F1]"
                      title="Clear remembered custom stencils from browser IndexedDB and close them"
                    >
                      <Trash2 className="h-3.5 w-3.5 text-[#A4262C]" />
                      Clear Saved Stencils
                    </button>
                  </div>
                </div>
              </div>

              {/* Custom Properties (docProps/custom.xml) */}
              <div className="rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4">
                <div className="mb-3 flex items-center justify-between">
                  <div className="flex items-center gap-1.5 text-[12px] font-semibold text-[#2B579A]">
                    <Tags className="h-4 w-4" />
                    Custom Properties (<span className="font-mono text-[11px]">docProps/custom.xml</span>)
                  </div>
                  <span className="text-[11px] text-[#605E5C]">
                    {Object.keys(doc.metadata.customProperties ?? {}).length} item(s)
                  </span>
                </div>

                {Object.entries(doc.metadata.customProperties ?? {}).length === 0 ? (
                  <p className="text-[11px] text-[#605E5C]">
                    No custom properties defined yet. Add one below to store it inside the document package.
                  </p>
                ) : (
                  <div className="space-y-1.5">
                    {Object.entries(doc.metadata.customProperties ?? {}).map(([key, value]) => (
                      <div key={key} className="flex items-center gap-2">
                        <span className="w-44 shrink-0 truncate rounded border border-[#EDEBE9] bg-[#F3F2F1] px-2 py-1 font-mono text-[11px] text-[#323130]">
                          {key}
                        </span>
                        <input
                          type="text"
                          value={value}
                          aria-label={`Custom property ${key}`}
                          onChange={(e) => handleUpdateCustomProperty(key, e.target.value)}
                          className="min-w-0 flex-1 rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                        />
                        <button
                          type="button"
                          onClick={() => handleDeleteCustomProperty(key)}
                          title={`Delete custom property "${key}"`}
                          className="rounded border border-transparent p-1 text-[#605E5C] hover:border-[#F1707B] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    ))}
                  </div>
                )}

                <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-[#EDEBE9] pt-3">
                  <input
                    type="text"
                    placeholder="Property name"
                    value={newPropName}
                    onChange={(e) => setNewPropName(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') handleAddCustomProperty();
                    }}
                    className="w-44 rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                  />
                  <input
                    type="text"
                    placeholder="Value"
                    value={newPropValue}
                    onChange={(e) => setNewPropValue(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') handleAddCustomProperty();
                    }}
                    className="min-w-[160px] flex-1 rounded border border-[#C8C6C4] bg-white px-2.5 py-1 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
                  />
                  <button
                    type="button"
                    onClick={handleAddCustomProperty}
                    disabled={!newPropName.trim()}
                    className="inline-flex items-center gap-1 rounded bg-[#2B579A] px-3 py-1 text-[11px] font-semibold text-white transition-colors hover:bg-[#1E447E] disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    Add
                  </button>
                </div>
              </div>

              {/* Loaded Files & Error Log */}
              <div className="rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4">
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5 text-[12px] font-semibold text-[#2B579A]">
                    <ScrollText className="h-4 w-4" />
                    Loaded Files &amp; Error Log
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => void handleCopyLog()}
                      className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] font-medium text-[#323130] hover:bg-[#F3F2F1]"
                    >
                      {copiedLog ? <Check className="h-3 w-3 text-[#107C10]" /> : <ClipboardCopy className="h-3 w-3" />}
                      {copiedLog ? 'Copied' : 'Copy Log'}
                    </button>
                    <button
                      type="button"
                      onClick={handleDownloadLog}
                      className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] font-medium text-[#323130] hover:bg-[#F3F2F1]"
                    >
                      <Download className="h-3 w-3" />
                      Download .log
                    </button>
                    <button
                      type="button"
                      onClick={handleClearLogs}
                      disabled={fileLoadLog.length === 0 && activityLog.length === 0}
                      className="inline-flex items-center gap-1 rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] font-medium text-[#A4262C] hover:border-[#D13438] hover:bg-[#FDE7E9] disabled:cursor-not-allowed disabled:opacity-50"
                    >
                      <Trash2 className="h-3 w-3" />
                      Clear
                    </button>
                  </div>
                </div>

                {/* Loaded Files Table */}
                <div className="mb-3 overflow-x-auto rounded border border-[#EDEBE9] bg-white">
                  {fileLoadLog.length === 0 ? (
                    <div className="px-3 py-2 text-[11px] text-[#605E5C]">
                      No external drawings or stencils loaded in this session yet.
                    </div>
                  ) : (
                    <table className="w-full border-collapse text-left text-[11px]">
                      <thead>
                        <tr className="border-b border-[#EDEBE9] bg-[#F3F2F1] text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
                          <th className="px-2.5 py-1.5">Time</th>
                          <th className="px-2.5 py-1.5">File</th>
                          <th className="px-2.5 py-1.5">Kind</th>
                          <th className="px-2.5 py-1.5">Format</th>
                          <th className="px-2.5 py-1.5">Contents</th>
                          <th className="px-2.5 py-1.5">Status</th>
                        </tr>
                      </thead>
                      <tbody>
                        {[...fileLoadLog].reverse().map((entry) => (
                          <tr key={entry.id} className="border-b border-[#F3F2F1] last:border-b-0">
                            <td className="whitespace-nowrap px-2.5 py-1.5 font-mono text-[10px] text-[#605E5C]">
                              {formatShortTime(entry.timestamp)}
                            </td>
                            <td className="max-w-[200px] truncate px-2.5 py-1.5 font-medium text-[#201F1E]" title={entry.summary ? `${entry.fileName} — ${entry.summary}` : entry.fileName}>
                              {entry.fileName}
                            </td>
                            <td className="px-2.5 py-1.5">
                              <span
                                className={`rounded px-1.5 py-0.5 text-[10px] font-semibold uppercase ${
                                  entry.kind === 'drawing'
                                    ? 'bg-[#E1ECFA] text-[#2B579A]'
                                    : 'bg-[#EDE9FE] text-[#5B21B6]'
                                }`}
                              >
                                {entry.kind}
                              </span>
                            </td>
                            <td className="px-2.5 py-1.5 font-mono text-[10px] uppercase text-[#605E5C]">
                              .{entry.format}
                            </td>
                            <td className="whitespace-nowrap px-2.5 py-1.5 text-[#605E5C]">
                              {entry.kind === 'drawing'
                                ? `${entry.pages}p / ${entry.masters}m / ${entry.shapes}s`
                                : `${entry.masters}m / ${entry.shapes}s`}
                            </td>
                            <td className="px-2.5 py-1.5">
                              <StatusPill status={entry.status} warnings={entry.warningCount} errors={entry.errorCount} />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </div>

                {/* Activity Log List */}
                <div className="max-h-56 overflow-y-auto rounded border border-[#EDEBE9] bg-white p-2 font-mono text-[10px]">
                  {activityLog.length === 0 ? (
                    <div className="px-1 py-1 font-sans text-[11px] text-[#107C10]">
                      No warnings, errors, or activity events recorded.
                    </div>
                  ) : (
                    <div className="space-y-1">
                      {[...activityLog].reverse().slice(0, 200).map((entry) => (
                        <ActivityLogRow key={entry.id} entry={entry} />
                      ))}
                    </div>
                  )}
                </div>
              </div>
            </section>
          )}
        </div>
      </main>
    </div>
  );
}

function formatIso(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso || '—';
  return date.toLocaleString();
}

function formatShortTime(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso || '—';
  return date.toLocaleTimeString([], { hour12: false });
}

function MetaInput({
  label,
  value,
  placeholder,
  onChange,
}: {
  label: string;
  value: string;
  placeholder?: string;
  onChange: (value: string) => void;
}) {
  return (
    <div>
      <label className="block text-[11px] font-semibold text-[#323130]">{label}</label>
      <input
        type="text"
        value={value}
        placeholder={placeholder}
        onChange={(e) => onChange(e.target.value)}
        className="mt-1 w-full rounded border border-[#C8C6C4] bg-white px-2.5 py-1.5 text-[12px] text-[#201F1E] outline-none focus:border-[#2B579A]"
      />
    </div>
  );
}

function StatusPill({
  status,
  warnings,
  errors,
}: {
  status: FileLoadLogEntry['status'];
  warnings: number;
  errors: number;
}) {
  if (status === 'error') {
    return (
      <span className="inline-flex items-center rounded bg-[#FDE7E9] px-1.5 py-0.5 text-[10px] font-semibold text-[#A4262C]">
        Error{errors > 0 ? ` (${errors})` : ''}
      </span>
    );
  }
  if (status === 'warnings') {
    return (
      <span className="inline-flex items-center rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E]">
        Warnings ({warnings})
      </span>
    );
  }
  return (
    <span className="inline-flex items-center rounded bg-[#DFF6DD] px-1.5 py-0.5 text-[10px] font-semibold text-[#107C10]">
      OK
    </span>
  );
}

function ActivityLogRow({ entry }: { entry: DiagnosticLogEntry }) {
  const styles =
    entry.severity === 'error'
      ? 'border-[#F1707B] bg-[#FDE7E9] text-[#A4262C]'
      : entry.severity === 'warning'
        ? 'border-[#FCD34D] bg-[#FEF3C7] text-[#92400E]'
        : 'border-[#E1DFDD] bg-[#F8FAFC] text-[#475569]';

  return (
    <div className={`rounded border px-2 py-1 ${styles}`}>
      <div className="flex flex-wrap items-center gap-1.5 text-[9px] font-semibold uppercase opacity-80">
        <span>{formatShortTime(entry.timestamp)}</span>
        <span>•</span>
        <span>{entry.severity}</span>
        <span>•</span>
        <span>{entry.source}</span>
        {entry.fileName && (
          <>
            <span>•</span>
            <span className="normal-case">{entry.fileName}</span>
          </>
        )}
        {entry.cellKey && (
          <>
            <span>•</span>
            <span className="normal-case">{entry.cellKey}</span>
          </>
        )}
      </div>
      <div className="mt-0.5 break-words">{entry.message}</div>
    </div>
  );
}

function InfoRow({ label, value }: { label: string; value: string }) {
  return (
    <div className="flex justify-between gap-4 border-b border-[#EDEBE9] pb-1.5 last:border-b-0 last:pb-0">
      <dt className="text-[#605E5C]">{label}</dt>
      <dd className="text-right font-medium text-[#201F1E]">{value}</dd>
    </div>
  );
}

function ExportCard({
  icon,
  title,
  description,
  buttonLabel,
  onClick,
}: {
  icon: React.ReactNode;
  title: string;
  description: string;
  buttonLabel: string;
  onClick: () => void;
}) {
  return (
    <div className="flex flex-col justify-between rounded border border-[#D2D0CE] bg-[#FAF9F8] p-4">
      <div>
        <div className="flex items-center gap-2">
          {icon}
          <h2 className="text-[13px] font-semibold text-[#201F1E]">{title}</h2>
        </div>
        <p className="mt-1.5 text-[11px] leading-relaxed text-[#605E5C]">{description}</p>
      </div>
      <div className="mt-4">
        <button
          type="button"
          onClick={onClick}
          className="rounded border border-[#2B579A]/40 bg-white px-3.5 py-1.5 text-[11px] font-semibold text-[#2B579A] transition-colors hover:bg-[#2B579A] hover:text-white"
        >
          {buttonLabel}
        </button>
      </div>
    </div>
  );
}

function TemplatePreviewSvg({ template }: { template: TemplateId }) {
  if (template === 'blank') {
    return (
      <svg viewBox="0 0 120 88" className="h-full w-full drop-shadow-sm">
        <rect x="24" y="4" width="72" height="80" fill="#FFFFFF" stroke="#C8C6C4" strokeWidth="1" />
        <g stroke="#ECEBE9" strokeWidth="0.6">
          <line x1="36" y1="4" x2="36" y2="84" />
          <line x1="48" y1="4" x2="48" y2="84" />
          <line x1="60" y1="4" x2="60" y2="84" />
          <line x1="72" y1="4" x2="72" y2="84" />
          <line x1="84" y1="4" x2="84" y2="84" />
          <line x1="24" y1="16" x2="96" y2="16" />
          <line x1="24" y1="28" x2="96" y2="28" />
          <line x1="24" y1="40" x2="96" y2="40" />
          <line x1="24" y1="52" x2="96" y2="52" />
          <line x1="24" y1="64" x2="96" y2="64" />
          <line x1="24" y1="76" x2="96" y2="76" />
        </g>
        <rect x="27" y="7" width="66" height="74" fill="none" stroke="#2B579A" strokeWidth="0.4" strokeDasharray="3 2" opacity="0.45" />
      </svg>
    );
  }

  if (template === 'flowchart') {
    return (
      <svg viewBox="0 0 120 88" className="h-full w-full drop-shadow-sm">
        <rect x="22" y="4" width="76" height="80" fill="#FFFFFF" stroke="#C8C6C4" strokeWidth="1" />
        <rect x="44" y="10" width="32" height="11" rx="5.5" fill="#E1ECFA" stroke="#2B579A" strokeWidth="1.2" />
        <line x1="60" y1="21" x2="60" y2="30" stroke="#2B579A" strokeWidth="1.2" />
        <polygon points="58,28 62,28 60,32" fill="#2B579A" />
        <rect x="38" y="32" width="44" height="16" rx="1" fill="#E1ECFA" stroke="#2B579A" strokeWidth="1.2" />
        <line x1="60" y1="48" x2="60" y2="56" stroke="#2B579A" strokeWidth="1.2" />
        <polygon points="58,54 62,54 60,58" fill="#2B579A" />
        <polygon points="60,58 78,68 60,78 42,68" fill="#FEF3C7" stroke="#B45309" strokeWidth="1.2" />
      </svg>
    );
  }

  if (template === 'network') {
    return (
      <svg viewBox="0 0 120 88" className="h-full w-full drop-shadow-sm">
        <rect x="8" y="6" width="104" height="76" fill="#FFFFFF" stroke="#C8C6C4" strokeWidth="1" />
        <ellipse cx="60" cy="18" rx="18" ry="8" fill="#E0F2FE" stroke="#0369A1" strokeWidth="1.2" />
        <line x1="60" y1="26" x2="60" y2="35" stroke="#2B579A" strokeWidth="1.1" />
        <rect x="47" y="35" width="26" height="12" rx="1.5" fill="#FEE2E2" stroke="#B91C1C" strokeWidth="1.1" />
        <line x1="60" y1="47" x2="60" y2="55" stroke="#2B579A" strokeWidth="1.1" />
        <circle cx="60" cy="59" r="5" fill="#E1ECFA" stroke="#2B579A" strokeWidth="1.1" />
        <path d="M55 59 L28 59 L28 66 M65 59 L92 59 L92 66 M60 64 L60 66" fill="none" stroke="#2B579A" strokeWidth="1" />
        <rect x="19" y="66" width="18" height="11" rx="1" fill="#F1F5F9" stroke="#334155" strokeWidth="1" />
        <rect x="51" y="66" width="18" height="11" rx="1" fill="#E1ECFA" stroke="#2B579A" strokeWidth="1" />
        <rect x="83" y="66" width="18" height="11" rx="1" fill="#DCFCE7" stroke="#15803D" strokeWidth="1" />
      </svg>
    );
  }

  return (
    <svg viewBox="0 0 120 88" className="h-full w-full drop-shadow-sm">
      <rect x="8" y="6" width="104" height="76" fill="#FFFFFF" stroke="#C8C6C4" strokeWidth="1" />
      <rect x="15" y="13" width="90" height="62" fill="#F8FAFC" stroke="#334155" strokeWidth="2" />
      <rect x="16" y="14" width="38" height="33" fill="#E1ECFA" stroke="#2B579A" strokeWidth="1" />
      <rect x="54" y="14" width="50" height="33" fill="#F1F5F9" stroke="#475569" strokeWidth="1" />
      <rect x="16" y="47" width="88" height="27" fill="#FEF3C7" stroke="#B45309" strokeWidth="1" />
      <path d="M44 47 A 8 8 0 0 1 52 55" fill="none" stroke="#334155" strokeWidth="0.9" />
      <text x="35" y="33" fontSize="6" textAnchor="middle" fill="#2B579A" fontFamily="Segoe UI, sans-serif">
        CONF
      </text>
      <text x="79" y="33" fontSize="6" textAnchor="middle" fill="#334155" fontFamily="Segoe UI, sans-serif">
        ENG BAY
      </text>
      <text x="60" y="63" fontSize="6" textAnchor="middle" fill="#92400E" fontFamily="Segoe UI, sans-serif">
        RECEPTION
      </text>
    </svg>
  );
}
