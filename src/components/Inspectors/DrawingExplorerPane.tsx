import { useMemo, useState, type ReactNode } from 'react';
import {
  AlertTriangle,
  Box,
  Check,
  ChevronDown,
  ChevronRight,
  ClipboardCopy,
  Component,
  FileText,
  FolderTree,
  GitBranch,
  Image as ImageIcon,
  Layers,
  Minus,
  Palette,
  ScrollText,
  Shapes,
  Trash2,
} from 'lucide-react';
import { useEditorStore, type DiagnosticLogEntry } from '@/store/useEditorStore';
import type { VPage, VShape } from '@/types/visio';

type LogFilter = 'all' | 'error' | 'warning';

interface TreeGroupProps {
  label: string;
  count?: number;
  icon: ReactNode;
  open: boolean;
  onToggle: () => void;
  action?: ReactNode;
  children: ReactNode;
}

function TreeGroup({ label, count, icon, open, onToggle, action, children }: TreeGroupProps) {
  return (
    <div className="border-b border-[#EDEBE9]">
      <div className="flex h-6 items-center justify-between bg-[#F3F2F1] pr-1 hover:bg-[#EDEBE9]">
        <button
          type="button"
          onClick={onToggle}
          className="flex min-w-0 flex-1 items-center gap-1 px-1.5 text-left text-[11px] font-semibold text-[#323130]"
        >
          {open ? (
            <ChevronDown className="h-3 w-3 shrink-0 text-[#605E5C]" />
          ) : (
            <ChevronRight className="h-3 w-3 shrink-0 text-[#605E5C]" />
          )}
          <span className="shrink-0 text-[#2B579A]">{icon}</span>
          <span className="truncate">{label}</span>
          {count !== undefined && (
            <span className="ml-0.5 rounded-[2px] bg-[#E1DFDD] px-1 text-[9px] font-medium text-[#605E5C]">
              {count}
            </span>
          )}
        </button>
        {action}
      </div>
      {open && <div className="py-0.5">{children}</div>}
    </div>
  );
}

function ShapeIcon({ shape }: { shape: VShape }) {
  if (shape.type === 'Group') return <FolderTree className="h-3 w-3 shrink-0 text-[#B45309]" />;
  if (shape.type === 'Foreign') return <ImageIcon className="h-3 w-3 shrink-0 text-[#0F766E]" />;
  if (shape.type === 'Guide') return <Minus className="h-3 w-3 shrink-0 text-[#00A4EF]" />;
  if (shape.sheet.cells.ObjType?.numericValue === 2) {
    return <GitBranch className="h-3 w-3 shrink-0 text-[#2B579A]" />;
  }
  return <Box className="h-3 w-3 shrink-0 text-[#605E5C]" />;
}

interface ShapeTreeNodeProps {
  shape: VShape;
  pageId: number;
  depth: number;
  isActivePage: boolean;
  selectedSet: ReadonlySet<number>;
  expandedGroups: ReadonlySet<number>;
  onToggleGroup: (shapeId: number) => void;
  onSelectShape: (pageId: number, shapeId: number) => void;
}

function ShapeTreeNode({
  shape,
  pageId,
  depth,
  isActivePage,
  selectedSet,
  expandedGroups,
  onToggleGroup,
  onSelectShape,
}: ShapeTreeNodeProps) {
  const hasChildren = shape.shapes.length > 0;
  const isExpanded = expandedGroups.has(shape.id);
  const isSelected = isActivePage && selectedSet.has(shape.id);

  return (
    <div>
      <div
        style={{ paddingLeft: `${depth * 12 + 12}px` }}
        className={`flex h-5 items-center gap-1 pr-2 text-[11px] transition-colors ${
          isSelected
            ? 'bg-[#E1ECFA] font-medium text-[#1E447E]'
            : 'text-[#323130] hover:bg-[#F3F2F1]'
        }`}
      >
        {hasChildren ? (
          <button
            type="button"
            onClick={() => onToggleGroup(shape.id)}
            className="flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded hover:bg-[#D2D0CE]/60"
            aria-label={isExpanded ? 'Collapse group' : 'Expand group'}
          >
            {isExpanded ? (
              <ChevronDown className="h-2.5 w-2.5 text-[#605E5C]" />
            ) : (
              <ChevronRight className="h-2.5 w-2.5 text-[#605E5C]" />
            )}
          </button>
        ) : (
          <span className="w-3.5 shrink-0" />
        )}

        <button
          type="button"
          onClick={() => onSelectShape(pageId, shape.id)}
          className="flex min-w-0 flex-1 items-center gap-1 text-left"
          title={`${shape.name} (ID: ${shape.id})`}
        >
          <ShapeIcon shape={shape} />
          <span className="truncate">{shape.name}</span>
          <span className="ml-auto shrink-0 font-mono text-[9px] text-[#8A8886]">
            {shape.id}
          </span>
        </button>
      </div>

      {hasChildren && isExpanded && (
        <div>
          {shape.shapes.map((child) => (
            <ShapeTreeNode
              key={child.id}
              shape={child}
              pageId={pageId}
              depth={depth + 1}
              isActivePage={isActivePage}
              selectedSet={selectedSet}
              expandedGroups={expandedGroups}
              onToggleGroup={onToggleGroup}
              onSelectShape={onSelectShape}
            />
          ))}
        </div>
      )}
    </div>
  );
}

export function DrawingExplorerPane() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const diagnostics = useEditorStore((s) => s.diagnostics);
  const fileLoadLog = useEditorStore((s) => s.fileLoadLog);
  const activityLog = useEditorStore((s) => s.activityLog);
  const setActivePage = useEditorStore((s) => s.setActivePage);
  const selectShapes = useEditorStore((s) => s.selectShapes);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const clearActivityLog = useEditorStore((s) => s.clearActivityLog);
  const clearFileLoadLog = useEditorStore((s) => s.clearFileLoadLog);
  const formatLogsReport = useEditorStore((s) => s.formatLogsReport);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [openFgPages, setOpenFgPages] = useState(true);
  const [openBgPages, setOpenBgPages] = useState(true);
  const [openLayers, setOpenLayers] = useState(true);
  const [openMasters, setOpenMasters] = useState(false);
  const [openStyles, setOpenStyles] = useState(false);
  const [openDiagnostics, setOpenDiagnostics] = useState(true);
  const [logFilter, setLogFilter] = useState<LogFilter>('all');
  const [copiedLog, setCopiedLog] = useState(false);

  const [expandedPages, setExpandedPages] = useState<Set<number>>(() => new Set([activePageId]));
  const [expandedGroups, setExpandedGroups] = useState<Set<number>>(() => new Set());

  const foregroundPages = useMemo(() => doc.pages.filter((p) => !p.isBackground), [doc.pages]);
  const backgroundPages = useMemo(() => doc.pages.filter((p) => p.isBackground), [doc.pages]);
  const activePage: VPage | undefined = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );
  const layers = activePage?.sheet.sections.Layer?.rows ?? [];
  const masters = useMemo(() => Object.values(doc.masters), [doc.masters]);
  const styleSheets = useMemo(() => Object.values(doc.styleSheets), [doc.styleSheets]);
  const selectedSet = useMemo(() => new Set(selectedShapeIds), [selectedShapeIds]);

  const effectiveLogEntries = useMemo<DiagnosticLogEntry[]>(() => {
    if (activityLog.length > 0) {
      return [...activityLog].reverse();
    }
    return diagnostics.map((msg, idx) => ({
      id: `legacy-diag-${idx}`,
      timestamp: '',
      source: 'file' as const,
      severity: /error|circular/i.test(msg) ? ('error' as const) : ('warning' as const),
      message: msg,
    }));
  }, [activityLog, diagnostics]);

  const errorCount = useMemo(
    () => effectiveLogEntries.filter((e) => e.severity === 'error').length,
    [effectiveLogEntries],
  );
  const warningCount = useMemo(
    () => effectiveLogEntries.filter((e) => e.severity === 'warning').length,
    [effectiveLogEntries],
  );
  const filteredEntries = useMemo(() => {
    if (logFilter === 'all') return effectiveLogEntries;
    return effectiveLogEntries.filter((e) => e.severity === logFilter);
  }, [effectiveLogEntries, logFilter]);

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

  const handleClearLog = () => {
    clearActivityLog();
    clearFileLoadLog();
  };

  const togglePageExpand = (pageId: number) => {
    setExpandedPages((prev) => {
      const next = new Set(prev);
      if (next.has(pageId)) next.delete(pageId);
      else next.add(pageId);
      return next;
    });
  };

  const toggleGroupExpand = (shapeId: number) => {
    setExpandedGroups((prev) => {
      const next = new Set(prev);
      if (next.has(shapeId)) next.delete(shapeId);
      else next.add(shapeId);
      return next;
    });
  };

  const handleSelectShape = (pageId: number, shapeId: number) => {
    if (pageId !== activePageId) {
      setActivePage(pageId);
    }
    selectShapes([shapeId]);
  };

  const renderPageNodes = (pages: readonly VPage[]) => {
    if (pages.length === 0) {
      return <div className="px-4 py-1 text-[10px] text-[#8A8886]">None</div>;
    }
    return pages.map((page) => {
      const isCurrent = page.id === activePageId;
      const isExpanded = expandedPages.has(page.id);
      return (
        <div key={page.id}>
          <div
            className={`flex h-5 items-center gap-1 px-2 text-[11px] ${
              isCurrent
                ? 'bg-[#E1ECFA]/70 font-semibold text-[#2B579A]'
                : 'text-[#201F1E] hover:bg-[#F3F2F1]'
            }`}
          >
            <button
              type="button"
              onClick={() => togglePageExpand(page.id)}
              className="flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded hover:bg-[#D2D0CE]/60"
              aria-label={isExpanded ? 'Collapse page' : 'Expand page'}
            >
              {isExpanded ? (
                <ChevronDown className="h-3 w-3 text-[#605E5C]" />
              ) : (
                <ChevronRight className="h-3 w-3 text-[#605E5C]" />
              )}
            </button>
            <button
              type="button"
              onClick={() => setActivePage(page.id)}
              className="flex min-w-0 flex-1 items-center gap-1 text-left"
            >
              <FileText className="h-3 w-3 shrink-0 text-[#2B579A]" />
              <span className="truncate">{page.name}</span>
              <span className="ml-auto shrink-0 text-[9px] text-[#8A8886]">
                {page.shapes.length}
              </span>
            </button>
          </div>
          {isExpanded && (
            <div>
              {page.shapes.length === 0 ? (
                <div className="py-0.5 pl-8 text-[10px] text-[#8A8886]">Empty page</div>
              ) : (
                page.shapes.map((shape) => (
                  <ShapeTreeNode
                    key={shape.id}
                    shape={shape}
                    pageId={page.id}
                    depth={1}
                    isActivePage={isCurrent}
                    selectedSet={selectedSet}
                    expandedGroups={expandedGroups}
                    onToggleGroup={toggleGroupExpand}
                    onSelectShape={handleSelectShape}
                  />
                ))
              )}
            </div>
          )}
        </div>
      );
    });
  };

  return (
    <div className="flex h-full flex-col text-[11px]">
      <div className="flex shrink-0 items-center gap-1.5 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5 font-semibold text-[#323130]">
        <Shapes className="h-3.5 w-3.5 text-[#2B579A]" />
        <span className="truncate">{doc.metadata.fileName}</span>
      </div>

      <div className="flex-1 overflow-y-auto bg-white">
        {/* Foreground Pages */}
        <TreeGroup
          label="Foreground Pages"
          count={foregroundPages.length}
          icon={<FileText className="h-3 w-3" />}
          open={openFgPages}
          onToggle={() => setOpenFgPages((v) => !v)}
        >
          {renderPageNodes(foregroundPages)}
        </TreeGroup>

        {/* Background Pages */}
        <TreeGroup
          label="Background Pages"
          count={backgroundPages.length}
          icon={<FileText className="h-3 w-3 opacity-70" />}
          open={openBgPages}
          onToggle={() => setOpenBgPages((v) => !v)}
        >
          {renderPageNodes(backgroundPages)}
        </TreeGroup>

        {/* Layers */}
        <TreeGroup
          label="Layers"
          count={layers.length}
          icon={<Layers className="h-3 w-3" />}
          open={openLayers}
          onToggle={() => setOpenLayers((v) => !v)}
          action={
            <button
              type="button"
              onClick={() => setDialogOpen('layers', true)}
              className="rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 py-0.5 text-[9px] font-medium text-[#2B579A] hover:border-[#2B579A] hover:bg-[#E1ECFA]"
            >
              Manage Layers...
            </button>
          }
        >
          {layers.length === 0 ? (
            <div className="px-4 py-1 text-[10px] text-[#8A8886]">
              No layers on active page.
            </div>
          ) : (
            layers.map((layer, idx) => {
              const name = layer.cells.Name?.value || layer.name || `Layer ${idx}`;
              const color = layer.cells.Color?.value || '#2B579A';
              const visible = (layer.cells.Visible?.numericValue ?? 1) !== 0;
              return (
                <div
                  key={layer.index ?? idx}
                  className="flex h-5 items-center gap-1.5 px-4 text-[11px] text-[#323130]"
                >
                  <span
                    className="h-2.5 w-2.5 shrink-0 rounded-[1px] border border-[#8A8886]"
                    style={{ backgroundColor: /^#/.test(color) ? color : '#2B579A' }}
                  />
                  <span className={`truncate ${visible ? '' : 'text-[#A19F9D] line-through'}`}>
                    {name}
                  </span>
                </div>
              );
            })
          )}
        </TreeGroup>

        {/* Document Masters */}
        <TreeGroup
          label="Masters"
          count={masters.length}
          icon={<Component className="h-3 w-3" />}
          open={openMasters}
          onToggle={() => setOpenMasters((v) => !v)}
        >
          {masters.length === 0 ? (
            <div className="px-4 py-1 text-[10px] text-[#8A8886]">No embedded masters.</div>
          ) : (
            masters.map((master) => (
              <div
                key={master.id}
                className="flex h-5 items-center justify-between gap-1 px-4 text-[11px] text-[#323130] hover:bg-[#F3F2F1]"
              >
                <span className="truncate">{master.name}</span>
                <span className="shrink-0 font-mono text-[9px] text-[#8A8886]">
                  ID {master.id}
                </span>
              </div>
            ))
          )}
        </TreeGroup>

        {/* StyleSheets */}
        <TreeGroup
          label="StyleSheets"
          count={styleSheets.length}
          icon={<Palette className="h-3 w-3" />}
          open={openStyles}
          onToggle={() => setOpenStyles((v) => !v)}
        >
          {styleSheets.length === 0 ? (
            <div className="px-4 py-1 text-[10px] text-[#8A8886]">No stylesheets.</div>
          ) : (
            styleSheets.map((style) => (
              <div
                key={style.id}
                className="flex h-5 items-center justify-between gap-1 px-4 text-[11px] text-[#323130] hover:bg-[#F3F2F1]"
              >
                <span className="truncate">{style.name}</span>
                <span className="shrink-0 font-mono text-[9px] text-[#8A8886]">
                  ID {style.id}
                </span>
              </div>
            ))
          )}
        </TreeGroup>

        {/* Loaded Files & Error Log */}
        <TreeGroup
          label="Loaded Files & Error Log"
          count={effectiveLogEntries.length + fileLoadLog.length}
          icon={
            errorCount > 0 ? (
              <AlertTriangle className="h-3 w-3 text-[#D13438]" />
            ) : warningCount > 0 ? (
              <AlertTriangle className="h-3 w-3 text-[#B45309]" />
            ) : (
              <ScrollText className="h-3 w-3 text-[#605E5C]" />
            )
          }
          open={openDiagnostics}
          onToggle={() => setOpenDiagnostics((v) => !v)}
          action={
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => void handleCopyLog()}
                title="Copy full log report"
                className="flex items-center gap-0.5 rounded-[2px] border border-[#C8C6C4] bg-white px-1 py-0.5 text-[9px] font-medium text-[#323130] hover:bg-[#EDEBE9]"
              >
                {copiedLog ? (
                  <Check className="h-2.5 w-2.5 text-[#107C10]" />
                ) : (
                  <ClipboardCopy className="h-2.5 w-2.5" />
                )}
              </button>
              <button
                type="button"
                onClick={handleClearLog}
                disabled={effectiveLogEntries.length === 0 && fileLoadLog.length === 0}
                title="Clear loaded files and error log"
                className="flex items-center gap-0.5 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 py-0.5 text-[9px] font-medium text-[#A4262C] hover:border-[#D13438] hover:bg-[#FDE7E9] disabled:cursor-not-allowed disabled:opacity-40"
              >
                <Trash2 className="h-2.5 w-2.5" />
                Clear
              </button>
            </div>
          }
        >
          {/* Loaded Files compact list */}
          {fileLoadLog.length > 0 && (
            <div className="border-b border-[#EDEBE9] px-2 pb-1.5 pt-1">
              <div className="mb-1 text-[9px] font-semibold uppercase tracking-wide text-[#605E5C]">
                Loaded Files ({fileLoadLog.length})
              </div>
              <div className="space-y-1">
                {[...fileLoadLog].reverse().map((file) => (
                  <div
                    key={file.id}
                    className="flex items-center gap-1 rounded-[2px] border border-[#EDEBE9] bg-[#FAF9F8] px-1.5 py-1 text-[10px]"
                    title={file.summary ? `${file.fileName} — ${file.summary}` : file.fileName}
                  >
                    <span
                      className={`shrink-0 rounded px-1 text-[8px] font-semibold uppercase ${
                        file.kind === 'drawing'
                          ? 'bg-[#E1ECFA] text-[#2B579A]'
                          : 'bg-[#EDE9FE] text-[#5B21B6]'
                      }`}
                    >
                      {file.kind === 'drawing' ? 'DRW' : 'STN'}
                    </span>
                    <span className="min-w-0 flex-1 truncate font-medium text-[#201F1E]">
                      {file.fileName}
                    </span>
                    <span className="shrink-0 font-mono text-[9px] text-[#605E5C]">
                      {file.kind === 'drawing'
                        ? `${file.pages}p/${file.masters}m/${file.shapes}s`
                        : `${file.masters}m/${file.shapes}s`}
                    </span>
                    <span
                      className={`shrink-0 rounded px-1 text-[8px] font-semibold uppercase ${
                        file.status === 'error'
                          ? 'bg-[#FDE7E9] text-[#A4262C]'
                          : file.status === 'warnings'
                            ? 'bg-[#FEF3C7] text-[#92400E]'
                            : 'bg-[#DFF6DD] text-[#107C10]'
                      }`}
                    >
                      {file.status === 'ok' ? 'OK' : file.status === 'warnings' ? 'WARN' : 'ERR'}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Filter Tabs */}
          <div className="flex items-center gap-1 border-b border-[#EDEBE9] px-2 py-1">
            {(
              [
                { id: 'all', label: 'All', count: effectiveLogEntries.length },
                { id: 'error', label: 'Errors', count: errorCount },
                { id: 'warning', label: 'Warnings', count: warningCount },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setLogFilter(tab.id)}
                className={`rounded-[2px] px-1.5 py-0.5 text-[9px] font-semibold transition-colors ${
                  logFilter === tab.id
                    ? 'bg-[#2B579A] text-white'
                    : 'bg-[#F3F2F1] text-[#605E5C] hover:bg-[#E1DFDD]'
                }`}
              >
                {tab.label} ({tab.count})
              </button>
            ))}
          </div>

          {/* Filtered Activity Entries */}
          {filteredEntries.length === 0 ? (
            <div className="px-3 py-1.5 text-[10px] text-[#107C10]">
              {effectiveLogEntries.length === 0
                ? 'No warnings or errors.'
                : `No ${logFilter} entries.`}
            </div>
          ) : (
            <div className="max-h-56 space-y-1 overflow-y-auto px-2 py-1 font-mono text-[9px]">
              {filteredEntries.slice(0, 150).map((entry) => {
                const cls =
                  entry.severity === 'error'
                    ? 'border-[#F1707B] bg-[#FDE7E9] text-[#A4262C]'
                    : entry.severity === 'warning'
                      ? 'border-[#FCD34D] bg-[#FEF3C7] text-[#92400E]'
                      : 'border-[#E1DFDD] bg-[#F8FAFC] text-[#475569]';
                return (
                  <div key={entry.id} className={`rounded-[2px] border px-1.5 py-1 ${cls}`}>
                    {(entry.fileName || entry.cellKey) && (
                      <div className="mb-0.5 flex flex-wrap gap-1 text-[8px] font-semibold opacity-80">
                        {entry.fileName && <span>{entry.fileName}</span>}
                        {entry.cellKey && <span>{entry.cellKey}</span>}
                      </div>
                    )}
                    <div className="break-words">{entry.message}</div>
                  </div>
                );
              })}
            </div>
          )}
        </TreeGroup>
      </div>
    </div>
  );
}
