import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  GitCommitHorizontal,
  MousePointer2,
  Redo2,
  Save,
  Search,
  Undo2,
} from 'lucide-react';
import { triggerBrowserPrint } from '@/components/Shell/PrintSheetView';
import { exportDocumentToPdf } from '@/core/formats/print/pdfExport';
import { useEditorStore } from '@/store/useEditorStore';
import {
  deleteAutoSaveSnapshot,
  getAutoSaveSnapshotKey,
} from '@/utils/autoSaveStorage';
import { saveBytesWithPicker, triggerFallbackDownload } from '@/utils/fileSystemAccess';

interface CommandItem {
  id: string;
  label: string;
  keywords: string;
  shortcut?: string;
  run: () => void;
}

export function TitleBar() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const doc = useEditorStore((s) => s.doc);
  const fileName = doc.metadata.fileName;
  const legacyUpgradePrompt = useEditorStore((s) => s.legacyUpgradePrompt);
  const activeTool = useEditorStore((s) => s.activeTool);
  const setActiveTool = useEditorStore((s) => s.setActiveTool);

  const canUndo = useEditorStore((s) => s.canUndo);
  const canRedo = useEditorStore((s) => s.canRedo);
  const undoLabel = useEditorStore((s) => s.undoLabel);
  const redoLabel = useEditorStore((s) => s.redoLabel);
  const undo = useEditorStore((s) => s.undo);
  const redo = useEditorStore((s) => s.redo);

  const autoSaveEnabled = useEditorStore((s) => s.autoSaveEnabled);
  const autoSaveIntervalMinutes = useEditorStore((s) => s.autoSaveIntervalMinutes);
  const setAutoSaveEnabled = useEditorStore((s) => s.setAutoSaveEnabled);
  const setShowBackstage = useEditorStore((s) => s.setShowBackstage);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const showInspectorPane = useEditorStore((s) => s.showInspectorPane);
  const setActiveInspectorTab = useEditorStore((s) => s.setActiveInspectorTab);
  const applyBooleanOp = useEditorStore((s) => s.applyBooleanOp);
  const validateDiagram = useEditorStore((s) => s.validateDiagram);
  const reLayoutActivePage = useEditorStore((s) => s.reLayoutActivePage);
  const fitPageToViewport = useEditorStore((s) => s.fitPageToViewport);
  const newDocument = useEditorStore((s) => s.newDocument);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [query, setQuery] = useState('');
  const [dropdownOpen, setDropdownOpen] = useState(false);
  const [highlightIndex, setHighlightIndex] = useState(0);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const handleQuickSave = async () => {
    const store = useEditorStore.getState();
    try {
      const prevName = store.doc.metadata.fileName;
      const bytes = await store.saveDocumentBytes('vsdx');
      const outName =
        prevName.replace(/\.(vsdx|vssx|vstx|vsdm|vssm|vstm|vsd|vss|vst)$/i, '') + '.vsdx';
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
      store.setStatusMessage(`Save failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const openBackstageSection = (section: 'info' | 'new' | 'open' | 'save' | 'export') => {
    setShowBackstage(true);
    window.dispatchEvent(new CustomEvent('openvisio:backstage-section', { detail: section }));
  };

  const commands = useMemo<CommandItem[]>(
    () => [
      {
        id: 'save',
        label: 'Save Drawing (.vsdx)',
        keywords: 'save download vsdx file',
        shortcut: 'Ctrl+S',
        run: () => void handleQuickSave(),
      },
      {
        id: 'open',
        label: 'Open File (.vsdx / .vsd)',
        keywords: 'open import vsd vsdx vssx file',
        shortcut: 'Ctrl+O',
        run: () => openBackstageSection('open'),
      },
      {
        id: 'export-pdf',
        label: 'Export Vector PDF',
        keywords: 'pdf export print vector tiled',
        run: () => {
          void (async () => {
            const bytes = await exportDocumentToPdf(doc);
            const copy = new Uint8Array(bytes);
            const outName = fileName.replace(/\.[^.]+$/, '') + '.pdf';
            triggerFallbackDownload(copy, outName, 'application/pdf');
            setStatusMessage('Exported vector PDF.');
          })();
        },
      },
      {
        id: 'print',
        label: 'Print Preview',
        keywords: 'print preview sheet paper',
        shortcut: 'Ctrl+P',
        run: () => triggerBrowserPrint(),
      },
      {
        id: 'layers',
        label: 'Layers Manager',
        keywords: 'layer visibility print lock assign',
        run: () => setDialogOpen('layers', true),
      },
      {
        id: 'page-setup',
        label: 'Page Setup',
        keywords: 'page setup size paper orientation margin scale background',
        run: () => setDialogOpen('pageSetup', true),
      },
      {
        id: 'protection',
        label: 'Shape Protection',
        keywords: 'lock protection width height rotate move delete',
        run: () => setDialogOpen('protection', true),
      },
      {
        id: 'visual-aids',
        label: 'Snap & Glue (Visual Aids)',
        keywords: 'snap glue grid guide threshold alignment',
        run: () => setDialogOpen('visualAids', true),
      },
      {
        id: 'shapesheet',
        label: 'Toggle ShapeSheet Window',
        keywords: 'shapesheet formula cell spreadsheet developer',
        shortcut: 'Shift+F2',
        run: () => toggleViewOption('showShapeSheet'),
      },
      {
        id: 'grid',
        label: 'Toggle Grid',
        keywords: 'grid show hide view',
        run: () => toggleViewOption('showGrid'),
      },
      {
        id: 'ruler',
        label: 'Toggle Rulers',
        keywords: 'ruler inches show hide view',
        run: () => toggleViewOption('showRulers'),
      },
      {
        id: 'guides',
        label: 'Toggle Guides',
        keywords: 'guide show hide view',
        run: () => toggleViewOption('showGuides'),
      },
      {
        id: 'page-breaks',
        label: 'Toggle Page Breaks',
        keywords: 'page breaks tiling print show hide',
        run: () => toggleViewOption('showPageBreaks'),
      },
      {
        id: 'union',
        label: 'Boolean Operation: Union',
        keywords: 'union merge boolean developer shape ops',
        run: () => applyBooleanOp('union'),
      },
      {
        id: 'combine',
        label: 'Boolean Operation: Combine',
        keywords: 'combine boolean developer shape ops',
        run: () => applyBooleanOp('combine'),
      },
      {
        id: 'fragment',
        label: 'Boolean Operation: Fragment',
        keywords: 'fragment split boolean developer shape ops',
        run: () => applyBooleanOp('fragment'),
      },
      {
        id: 'intersect',
        label: 'Boolean Operation: Intersect',
        keywords: 'intersect boolean developer shape ops',
        run: () => applyBooleanOp('intersect'),
      },
      {
        id: 'subtract',
        label: 'Boolean Operation: Subtract',
        keywords: 'subtract trim boolean developer shape ops',
        run: () => applyBooleanOp('subtract'),
      },
      {
        id: 'validate',
        label: 'Validate Diagram',
        keywords: 'validate check diagnostics warning errors',
        run: () => {
          validateDiagram();
          if (!showInspectorPane) toggleViewOption('showInspectorPane');
          setActiveInspectorTab('panExplorer');
          window.dispatchEvent(new CustomEvent('openvisio:expand-explorer'));
        },
      },
      {
        id: 'relayout',
        label: 'Re-Layout Active Page',
        keywords: 'layout arrange organize auto',
        run: () => reLayoutActivePage(),
      },
      {
        id: 'fit-page',
        label: 'Fit Page to Window',
        keywords: 'zoom fit page window',
        shortcut: 'Ctrl+Shift+W',
        run: () => fitPageToViewport(),
      },
      {
        id: 'new-flowchart',
        label: 'New Basic Flowchart',
        keywords: 'new template flowchart',
        run: () => newDocument('flowchart'),
      },
      {
        id: 'new-network',
        label: 'New Network Diagram',
        keywords: 'new template network router firewall',
        run: () => newDocument('network'),
      },
      {
        id: 'new-floorplan',
        label: 'New Office Floor Plan',
        keywords: 'new template floor plan architecture',
        run: () => newDocument('floorplan'),
      },
    ],
    [
      applyBooleanOp,
      doc,
      fileName,
      newDocument,
      reLayoutActivePage,
      setActiveInspectorTab,
      setDialogOpen,
      setStatusMessage,
      fitPageToViewport,
      showInspectorPane,
      toggleViewOption,
      validateDiagram,
    ],
  );

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return commands.slice(0, 8);
    return commands.filter(
      (c) => c.label.toLowerCase().includes(q) || c.keywords.toLowerCase().includes(q),
    );
  }, [commands, query]);

  const executeCommand = (cmd: CommandItem) => {
    setDropdownOpen(false);
    setQuery('');
    setHighlightIndex(0);
    searchInputRef.current?.blur();
    cmd.run();
  };

  return (
    <header className="no-print flex h-8 shrink-0 items-center justify-between bg-[#2B579A] px-2 text-white select-none">
      {/* Left: Brand + Quick Access Toolbar */}
      <div className="flex items-center gap-1">
        <img
          src="/assets/icons/icon-64.png"
          alt="OpenVisio Pro"
          title="OpenVisio Pro"
          width={20}
          height={20}
          draggable={false}
          className="h-5 w-5 rounded-[3px] object-contain ring-1 ring-white/25"
        />
        <div className="mx-1 h-4 w-px bg-white/25" />
        <button
          type="button"
          title="Save as .vsdx (Ctrl+S)"
          disabled={!hasOpenDocument}
          onClick={() => void handleQuickSave()}
          className="rounded p-1 hover:bg-white/15 disabled:cursor-not-allowed disabled:opacity-40"
        >
          <Save className="h-3.5 w-3.5" />
        </button>
        <button
          type="button"
          role="switch"
          aria-checked={autoSaveEnabled}
          onClick={() => setAutoSaveEnabled(!autoSaveEnabled)}
          title={`AutoSave (every ${autoSaveIntervalMinutes} min) to browser recovery storage (IndexedDB)`}
          className={`ml-0.5 flex items-center gap-1 rounded-full px-1.5 py-0.5 text-[10px] font-medium transition-colors ${
            autoSaveEnabled
              ? 'bg-white/25 text-white ring-1 ring-white/40'
              : 'bg-white/10 text-white/80 hover:bg-white/20'
          }`}
        >
          <span>AutoSave</span>
          <span
            className={`relative inline-flex h-3 w-5 items-center rounded-full transition-colors ${
              autoSaveEnabled ? 'bg-[#107C10]' : 'bg-white/30'
            }`}
          >
            <span
              className={`inline-block h-2 w-2 rounded-full bg-white shadow transition-transform ${
                autoSaveEnabled ? 'translate-x-2.5' : 'translate-x-0.5'
              }`}
            />
          </span>
          <span className="w-[15px] text-left text-[9px] font-semibold">
            {autoSaveEnabled ? 'On' : 'Off'}
          </span>
        </button>
        <button
          type="button"
          title={undoLabel ? `Undo: ${undoLabel} (Ctrl+Z)` : 'Undo (Ctrl+Z)'}
          disabled={!hasOpenDocument || !canUndo}
          onClick={undo}
          className="rounded p-1 hover:bg-white/15 disabled:cursor-not-allowed disabled:opacity-40"
        >
          <Undo2 className="h-3.5 w-3.5" />
        </button>
        <button
          type="button"
          title={redoLabel ? `Redo: ${redoLabel} (Ctrl+Y)` : 'Redo (Ctrl+Y)'}
          disabled={!hasOpenDocument || !canRedo}
          onClick={redo}
          className="rounded p-1 hover:bg-white/15 disabled:cursor-not-allowed disabled:opacity-40"
        >
          <Redo2 className="h-3.5 w-3.5" />
        </button>
        <div className="mx-0.5 h-4 w-px bg-white/25" />
        <button
          type="button"
          title="Pointer Tool (Ctrl+1)"
          disabled={!hasOpenDocument}
          onClick={() => setActiveTool('pointer')}
          className={`rounded p-1 disabled:cursor-not-allowed disabled:opacity-40 ${
            activeTool === 'pointer' && hasOpenDocument ? 'bg-white/25' : 'hover:bg-white/15'
          }`}
        >
          <MousePointer2 className="h-3.5 w-3.5" />
        </button>
        <button
          type="button"
          title="Connector Tool (Ctrl+3)"
          disabled={!hasOpenDocument}
          onClick={() => setActiveTool('connector')}
          className={`rounded p-1 disabled:cursor-not-allowed disabled:opacity-40 ${
            activeTool === 'connector' && hasOpenDocument ? 'bg-white/25' : 'hover:bg-white/15'
          }`}
        >
          <GitCommitHorizontal className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Center: Document Title + Legacy badge */}
      <div className="flex min-w-0 items-center gap-2 text-[12px] font-normal tracking-wide text-white/95">
        <span className="truncate">
          {hasOpenDocument ? `${fileName} — OpenVisio Pro` : 'OpenVisio Pro'}
        </span>
        {hasOpenDocument && legacyUpgradePrompt && (
          <button
            type="button"
            onClick={() => openBackstageSection('save')}
            title="Legacy binary file — click to upgrade and save as .vsdx"
            className="flex shrink-0 items-center gap-1 rounded bg-[#FEF3C7] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400E] hover:bg-[#FDE68A]"
          >
            <AlertTriangle className="h-3 w-3" />
            LEGACY (.vsd)
          </button>
        )}
      </div>

      {/* Right: Office-style Quick Search */}
      <div className={`relative flex items-center ${!hasOpenDocument ? 'opacity-45' : ''}`}>
        <div className="flex items-center gap-1.5 rounded bg-white/15 px-2 py-0.5 text-[11px] text-white/85 focus-within:bg-white focus-within:text-[#201F1E]">
          <Search className="h-3 w-3 shrink-0" />
          <input
            ref={searchInputRef}
            type="text"
            disabled={!hasOpenDocument}
            value={query}
            onFocus={() => setDropdownOpen(true)}
            onBlur={() => setTimeout(() => setDropdownOpen(false), 150)}
            onChange={(e) => {
              setQuery(e.target.value);
              setHighlightIndex(0);
              setDropdownOpen(true);
            }}
            onKeyDown={(e) => {
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setHighlightIndex((i) => Math.min(filtered.length - 1, i + 1));
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                setHighlightIndex((i) => Math.max(0, i - 1));
              } else if (e.key === 'Enter' && filtered[highlightIndex]) {
                e.preventDefault();
                executeCommand(filtered[highlightIndex]);
              } else if (e.key === 'Escape') {
                setDropdownOpen(false);
                setQuery('');
                searchInputRef.current?.blur();
              }
            }}
            placeholder="Tell me what you want to do"
            className="w-44 bg-transparent text-[11px] placeholder-white/75 outline-none focus:placeholder-[#605E5C]"
          />
        </div>

        {dropdownOpen && (
          <div className="absolute top-full right-0 z-50 mt-1 w-64 overflow-hidden rounded border border-[#C8C6C4] bg-white py-1 text-[#201F1E] shadow-xl">
            {filtered.length === 0 ? (
              <div className="px-3 py-2 text-[11px] text-[#605E5C]">No matching commands.</div>
            ) : (
              filtered.map((cmd, idx) => (
                <button
                  key={cmd.id}
                  type="button"
                  onMouseDown={(e) => {
                    e.preventDefault();
                    executeCommand(cmd);
                  }}
                  onMouseEnter={() => setHighlightIndex(idx)}
                  className={`flex w-full items-center justify-between px-3 py-1.5 text-left text-[11px] ${
                    idx === highlightIndex ? 'bg-[#E1ECFA] text-[#2B579A]' : 'hover:bg-[#F3F2F1]'
                  }`}
                >
                  <span className="truncate font-medium">{cmd.label}</span>
                  {cmd.shortcut && (
                    <span className="ml-2 shrink-0 text-[10px] text-[#605E5C]">{cmd.shortcut}</span>
                  )}
                </button>
              ))
            )}
          </div>
        )}
      </div>
    </header>
  );
}
