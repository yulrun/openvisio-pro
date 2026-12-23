import { type ChangeEvent, type DragEvent, useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronRight,
  ChevronsLeft,
  Download,
  FileBox,
  FolderOpen,
  FolderPlus,
  Pencil,
  Plus,
  PlusSquare,
  Search,
  SeparatorHorizontal,
  Trash2,
  X,
} from 'lucide-react';
import { ContextMenu, type ContextMenuItem } from '@/components/Canvas/ContextMenu';
import { MasterThumbnail } from '@/components/Stencils/MasterThumbnail';
import { isSectionDividerMaster, searchStencils } from '@/core/stencils/stencilManager';
import { useEditorStore } from '@/store/useEditorStore';
import type { VMaster, VStencil } from '@/types/visio';
import { openStencilWithPicker } from '@/utils/fileSystemAccess';
import { recordOpenedStencil } from '@/utils/recentStencilsStorage';

const DOCUMENT_STENCIL_ID = '__document__';
const STENCIL_REORDER_MIME = 'application/x-openvisio-stencil-reorder';
const DEFAULT_OPEN_STENCILS: Record<string, boolean> = {};

interface DropTargetState {
  stencilId: string;
  targetIndex: number;
  kind: 'before' | 'after' | 'under-header' | 'stencil-end';
  anchorMasterId?: number;
}

function formatSectionDividerLabel(name: string): string {
  const cleaned = name.replace(/^-+\s*|\s*-+$/g, '').replace(/\s+/g, ' ').trim();
  return cleaned || name.trim();
}

function getPageCenter(width?: number, height?: number): { x: number; y: number } {
  const w = typeof width === 'number' && Number.isFinite(width) && width > 0 ? width : 8.5;
  const h = typeof height === 'number' && Number.isFinite(height) && height > 0 ? height : 11;
  return { x: w * 0.5, y: h * 0.5 };
}

function triggerVssxDownload(bytes: Uint8Array, stencil: VStencil): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], {
    type: 'application/vnd.ms-visio.stencil.main+xml',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  const baseName = stencil.fileName.trim() || `${stencil.title.replace(/\s+/g, '_')}.vssx`;
  link.download = baseName.toLowerCase().endsWith('.vssx')
    ? baseName
    : `${baseName.replace(/\.[^.]+$/, '')}.vssx`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

export function StencilPane() {
  const stencils = useEditorStore((s) => s.stencils);
  const docMasters = useEditorStore((s) => s.doc.masters);
  const docPages = useEditorStore((s) => s.doc.pages);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const editingMaster = useEditorStore((s) => s.editingMaster);

  const openStencilFile = useEditorStore((s) => s.openStencilFile);
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const createCustomStencil = useEditorStore((s) => s.createCustomStencil);
  const addSelectedShapeToStencil = useEditorStore((s) => s.addSelectedShapeToStencil);
  const closeStencil = useEditorStore((s) => s.closeStencil);
  const addStencilSectionHeader = useEditorStore((s) => s.addStencilSectionHeader);
  const renameStencilMaster = useEditorStore((s) => s.renameStencilMaster);
  const deleteStencilMaster = useEditorStore((s) => s.deleteStencilMaster);
  const moveStencilMaster = useEditorStore((s) => s.moveStencilMaster);
  const exportStencil = useEditorStore((s) => s.exportStencil);
  const dropMaster = useEditorStore((s) => s.dropMaster);
  const startEditMaster = useEditorStore((s) => s.startEditMaster);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [search, setSearch] = useState('');
  const [openIds, setOpenIds] = useState<Record<string, boolean>>(DEFAULT_OPEN_STENCILS);
  const [menuOpen, setMenuOpen] = useState(false);
  const [showDocStencil, setShowDocStencil] = useState(false);
  const [creatingStencil, setCreatingStencil] = useState(false);
  const [newStencilTitle, setNewStencilTitle] = useState('My Shapes');
  const [addingHeaderFor, setAddingHeaderFor] = useState<{
    stencilId: string;
    insertIndex?: number;
  } | null>(null);
  const [newHeaderTitle, setNewHeaderTitle] = useState('');
  const [renamingHeader, setRenamingHeader] = useState<{
    stencilId: string;
    masterId: number;
  } | null>(null);
  const [renameHeaderValue, setRenameHeaderValue] = useState('');
  const [draggingItem, setDraggingItem] = useState<{
    stencilId: string;
    masterId: number;
  } | null>(null);
  const [dropTarget, setDropTarget] = useState<DropTargetState | null>(null);
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    stencilId: string;
    master: VMaster;
    masterIndex: number;
    editableStencilId: string | null;
  } | null>(null);

  const menuRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const newStencilInputRef = useRef<HTMLInputElement>(null);
  const newHeaderInputRef = useRef<HTMLInputElement>(null);
  const renameHeaderInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!menuOpen) return;
    const handlePointerDown = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuOpen(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [menuOpen]);

  useEffect(() => {
    if (creatingStencil) {
      newStencilInputRef.current?.focus();
      newStencilInputRef.current?.select();
    }
  }, [creatingStencil]);

  useEffect(() => {
    if (addingHeaderFor) {
      newHeaderInputRef.current?.focus();
      newHeaderInputRef.current?.select();
    }
  }, [addingHeaderFor]);

  useEffect(() => {
    if (renamingHeader) {
      renameHeaderInputRef.current?.focus();
      renameHeaderInputRef.current?.select();
    }
  }, [renamingHeader]);

  const trimmedSearch = search.trim();
  const isSearching = trimmedSearch.length > 0;

  const groupedResults = useMemo(() => {
    const matches = searchStencils(stencils, trimmedSearch);
    const byStencil = new Map<string, { stencil: VStencil; masters: VMaster[] }>();

    for (const stencil of stencils) {
      if (!isSearching) {
        byStencil.set(stencil.id, { stencil, masters: [] });
      }
    }

    for (const { stencil, master } of matches) {
      if (isSearching && isSectionDividerMaster(master)) {
        continue;
      }
      const existing = byStencil.get(stencil.id);
      if (existing) {
        existing.masters.push(master);
      } else {
        byStencil.set(stencil.id, { stencil, masters: [master] });
      }
    }

    return Array.from(byStencil.values());
  }, [stencils, trimmedSearch, isSearching]);

  const docStencilMasters = useMemo(() => {
    const all = Object.values(docMasters);
    if (!isSearching) return all;
    const needle = trimmedSearch.toLowerCase();
    return all.filter(
      (m) =>
        m.name.toLowerCase().includes(needle) ||
        m.nameU.toLowerCase().includes(needle) ||
        (m.prompt?.toLowerCase().includes(needle) ?? false),
    );
  }, [docMasters, trimmedSearch, isSearching]);

  const writableStencils = useMemo(
    () => stencils.filter((s) => !s.readOnly),
    [stencils],
  );

  const toggleStencil = (id: string) => {
    setOpenIds((prev) => ({ ...prev, [id]: !prev[id] }));
  };

  const handleOpenStencilClick = async () => {
    setMenuOpen(false);
    const picked = await openStencilWithPicker();
    if (picked === undefined) {
      fileInputRef.current?.click();
      return;
    }
    if (picked === null) {
      return;
    }
    try {
      const buffer = await picked.file.arrayBuffer();
      await openStencilFile(new Uint8Array(buffer), picked.file.name);
      void recordOpenedStencil({
        fileName: picked.file.name,
        title: picked.file.name.replace(/\.[^.]+$/, ''),
        handle: picked.handle,
      });
    } catch (err) {
      setStatusMessage(
        `Failed to read stencil file: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
  };

  const handleFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      await openStencilFile(new Uint8Array(buffer), file.name);
    } catch (err) {
      setStatusMessage(
        `Failed to read stencil file: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
  };

  const handleCreateStencilSubmit = () => {
    const title = newStencilTitle.trim();
    if (!title) return;
    const created = createCustomStencil(title);
    setOpenIds((prev) => ({ ...prev, [created.id]: true }));
    setCreatingStencil(false);
    setNewStencilTitle('My Shapes');
  };

  const handleAddSelectedShape = () => {
    setMenuOpen(false);
    if (selectedShapeIds.length === 0) return;

    let targetStencil = writableStencils[writableStencils.length - 1];
    if (!targetStencil) {
      targetStencil = createCustomStencil('My Shapes');
    }
    addSelectedShapeToStencil(targetStencil.id);
    setOpenIds((prev) => ({ ...prev, [targetStencil.id]: true }));
  };

  const handleExportStencil = async (stencil: VStencil) => {
    try {
      const bytes = await exportStencil(stencil.id);
      triggerVssxDownload(bytes, stencil);
      setStatusMessage(`Exported stencil "${stencil.title}" as .vssx.`);
    } catch (err) {
      setStatusMessage(
        `Failed to export stencil: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
  };

  const handleMasterDragStart = (
    e: DragEvent<HTMLDivElement>,
    stencilId: string,
    master: VMaster,
  ) => {
    const canReorder = stencilId !== DOCUMENT_STENCIL_ID && !isSearching;
    if (!isSectionDividerMaster(master)) {
      e.dataTransfer.setData(
        'application/x-openvisio-master',
        JSON.stringify({ stencilId, masterId: master.id }),
      );
    }
    if (canReorder) {
      e.dataTransfer.setData(
        STENCIL_REORDER_MIME,
        JSON.stringify({ stencilId, masterId: master.id }),
      );
      setDraggingItem({ stencilId, masterId: master.id });
    }
    e.dataTransfer.effectAllowed = canReorder ? 'copyMove' : 'copy';
  };

  const handleDragEnd = () => {
    setDraggingItem(null);
    setDropTarget(null);
  };

  const readDraggedPayload = (
    e: DragEvent<HTMLElement>,
  ): { stencilId: string; masterId: number } | null => {
    if (draggingItem) return draggingItem;
    const raw = e.dataTransfer.getData(STENCIL_REORDER_MIME);
    if (!raw) return null;
    try {
      const parsed = JSON.parse(raw) as { stencilId?: unknown; masterId?: unknown };
      if (typeof parsed.stencilId === 'string' && typeof parsed.masterId === 'number') {
        return { stencilId: parsed.stencilId, masterId: parsed.masterId };
      }
    } catch {
      return null;
    }
    return null;
  };

  const isInternalStencilDrag = (e: DragEvent<HTMLElement>): boolean => {
    if (draggingItem) return true;
    return Array.from(e.dataTransfer.types).includes(STENCIL_REORDER_MIME);
  };

  const handleOpenAddSectionHeader = (stencilId: string, insertIndex?: number) => {
    setOpenIds((prev) => ({ ...prev, [stencilId]: true }));
    setNewHeaderTitle('');
    setAddingHeaderFor({ stencilId, insertIndex });
  };

  const handleAddSectionHeaderSubmit = () => {
    if (!addingHeaderFor) return;
    const clean = newHeaderTitle.trim();
    if (!clean) return;
    addStencilSectionHeader(addingHeaderFor.stencilId, clean, addingHeaderFor.insertIndex);
    setAddingHeaderFor(null);
    setNewHeaderTitle('');
  };

  const handleRenameHeaderSubmit = () => {
    if (!renamingHeader) return;
    const clean = renameHeaderValue.trim();
    if (clean) {
      renameStencilMaster(renamingHeader.stencilId, renamingHeader.masterId, clean);
    }
    setRenamingHeader(null);
    setRenameHeaderValue('');
  };

  const handleMasterDoubleClick = (master: VMaster) => {
    const activePage = docPages.find((p) => p.id === activePageId);
    const width = activePage?.sheet.cells.PageWidth?.numericValue;
    const height = activePage?.sheet.cells.PageHeight?.numericValue;
    const center = getPageCenter(width, height);
    dropMaster(master, center.x, center.y);
  };

  const findOwningStencilId = (masterId: number): string | null => {
    for (const s of stencils) {
      if (s.masters.some((m) => m.id === masterId)) {
        return s.id;
      }
    }
    return null;
  };

  const renderMasterCard = (
    stencilId: string,
    master: VMaster,
    masterIndex: number,
    editableStencilId: string | null,
  ) => {
    const canReorder = stencilId !== DOCUMENT_STENCIL_ID && !isSearching;

    if (isSectionDividerMaster(master)) {
      const displayLabel = formatSectionDividerLabel(master.name);
      const isRenaming =
        renamingHeader?.stencilId === stencilId && renamingHeader.masterId === master.id;
      const isDropUnder =
        dropTarget?.stencilId === stencilId &&
        dropTarget.kind === 'under-header' &&
        dropTarget.anchorMasterId === master.id;

      if (isRenaming) {
        return (
          <div
            key={`${stencilId}-${master.id}`}
            className="col-span-full mt-1.5 flex items-center gap-1 rounded-[2px] border border-[#2B579A] bg-[#E1ECFA]/60 px-1.5 py-1 first:mt-0"
          >
            <input
              ref={renameHeaderInputRef}
              type="text"
              value={renameHeaderValue}
              onChange={(e) => setRenameHeaderValue(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleRenameHeaderSubmit();
                if (e.key === 'Escape') {
                  setRenamingHeader(null);
                  setRenameHeaderValue('');
                }
              }}
              placeholder="Section name..."
              className="h-5 min-w-0 flex-1 rounded-[2px] border border-[#2B579A] bg-white px-1 text-[10px] text-[#323130] outline-none"
            />
            <button
              type="button"
              onClick={handleRenameHeaderSubmit}
              aria-label="Save section name"
              className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] bg-[#2B579A] text-white hover:bg-[#1E447E]"
            >
              <Check className="h-3 w-3" />
            </button>
            <button
              type="button"
              onClick={() => {
                setRenamingHeader(null);
                setRenameHeaderValue('');
              }}
              aria-label="Cancel rename"
              className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] hover:bg-[#F3F2F1]"
            >
              <X className="h-3 w-3" />
            </button>
          </div>
        );
      }

      return (
        <div
          key={`${stencilId}-${master.id}`}
          draggable={canReorder}
          onDragStart={(e) => handleMasterDragStart(e, stencilId, master)}
          onDragEnd={handleDragEnd}
          onDragOver={(e) => {
            if (!canReorder || !isInternalStencilDrag(e)) return;
            e.preventDefault();
            e.stopPropagation();
            e.dataTransfer.dropEffect = 'move';
            setDropTarget({
              stencilId,
              targetIndex: masterIndex + 1,
              kind: 'under-header',
              anchorMasterId: master.id,
            });
          }}
          onDrop={(e) => {
            if (!canReorder) return;
            const payload = readDraggedPayload(e);
            if (!payload) return;
            e.preventDefault();
            e.stopPropagation();
            moveStencilMaster(payload.stencilId, payload.masterId, stencilId, masterIndex + 1);
            handleDragEnd();
          }}
          onContextMenu={(e) => {
            if (!canReorder) return;
            e.preventDefault();
            e.stopPropagation();
            setContextMenu({
              x: e.clientX,
              y: e.clientY,
              stencilId,
              master,
              masterIndex,
              editableStencilId,
            });
          }}
          title={`${displayLabel} — Drag shapes here to categorize`}
          className={`group col-span-full mt-1.5 flex select-none items-center gap-1 rounded-[2px] px-1 py-0.5 first:mt-0 ${
            canReorder ? 'cursor-grab active:cursor-grabbing' : ''
          } ${
            isDropUnder
              ? 'border-b-2 border-[#2B579A] bg-[#E1ECFA] ring-1 ring-[#2B579A]/50'
              : 'hover:bg-[#EDEBE9]/80'
          }`}
        >
          <span className="h-px flex-1 bg-[#D2D0CE]" />
          <span className="max-w-[70%] truncate text-[9px] font-semibold uppercase tracking-wide text-[#605E5C]">
            {displayLabel}
          </span>
          <span className="h-px flex-1 bg-[#D2D0CE]" />
          {canReorder && (
            <span className="hidden items-center gap-0.5 group-hover:flex">
              <button
                type="button"
                title="Rename section header"
                aria-label={`Rename section ${displayLabel}`}
                onClick={(e) => {
                  e.stopPropagation();
                  setRenameHeaderValue(displayLabel);
                  setRenamingHeader({ stencilId, masterId: master.id });
                }}
                className="flex h-3.5 w-3.5 items-center justify-center rounded-[2px] text-[#605E5C] hover:bg-white hover:text-[#2B579A]"
              >
                <Pencil className="h-2.5 w-2.5" />
              </button>
              <button
                type="button"
                title="Delete section header"
                aria-label={`Delete section ${displayLabel}`}
                onClick={(e) => {
                  e.stopPropagation();
                  deleteStencilMaster(stencilId, master.id);
                }}
                className="flex h-3.5 w-3.5 items-center justify-center rounded-[2px] text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
              >
                <X className="h-2.5 w-2.5" />
              </button>
            </span>
          )}
        </div>
      );
    }

    const canEdit = Boolean(editableStencilId) && editingMaster === null;
    const tooltip = master.prompt || master.name;
    const isDropBefore =
      dropTarget?.stencilId === stencilId &&
      dropTarget.kind === 'before' &&
      dropTarget.anchorMasterId === master.id;
    const isDropAfter =
      dropTarget?.stencilId === stencilId &&
      dropTarget.kind === 'after' &&
      dropTarget.anchorMasterId === master.id;

    return (
      <div
        key={`${stencilId}-${master.id}`}
        draggable
        onDragStart={(e) => handleMasterDragStart(e, stencilId, master)}
        onDragEnd={handleDragEnd}
        onDragOver={(e) => {
          if (!canReorder || !isInternalStencilDrag(e)) return;
          e.preventDefault();
          e.stopPropagation();
          e.dataTransfer.dropEffect = 'move';
          const rect = e.currentTarget.getBoundingClientRect();
          const before = e.clientX < rect.left + rect.width * 0.5;
          setDropTarget({
            stencilId,
            targetIndex: before ? masterIndex : masterIndex + 1,
            kind: before ? 'before' : 'after',
            anchorMasterId: master.id,
          });
        }}
        onDrop={(e) => {
          if (!canReorder) return;
          const payload = readDraggedPayload(e);
          if (!payload) return;
          e.preventDefault();
          e.stopPropagation();
          const rect = e.currentTarget.getBoundingClientRect();
          const before = e.clientX < rect.left + rect.width * 0.5;
          moveStencilMaster(
            payload.stencilId,
            payload.masterId,
            stencilId,
            before ? masterIndex : masterIndex + 1,
          );
          handleDragEnd();
        }}
        onDoubleClick={() => handleMasterDoubleClick(master)}
        onContextMenu={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setContextMenu({
            x: e.clientX,
            y: e.clientY,
            stencilId,
            master,
            masterIndex,
            editableStencilId,
          });
        }}
        title={tooltip}
        className={`group relative flex cursor-grab flex-col items-center rounded-[2px] border border-transparent px-1 py-1.5 text-center transition-colors hover:border-[#2B579A]/40 hover:bg-[#E1ECFA]/70 active:cursor-grabbing ${
          isDropBefore ? 'border-l-2 border-l-[#2B579A] bg-[#E1ECFA]/50' : ''
        } ${isDropAfter ? 'border-r-2 border-r-[#2B579A] bg-[#E1ECFA]/50' : ''}`}
      >
        {canEdit && editableStencilId && (
          <button
            type="button"
            title={`Edit master "${master.name}"`}
            aria-label={`Edit master ${master.name}`}
            onClick={(e) => {
              e.stopPropagation();
              startEditMaster(editableStencilId, master.id);
            }}
            onDoubleClick={(e) => e.stopPropagation()}
            className="absolute right-0.5 top-0.5 hidden h-4 w-4 items-center justify-center rounded-[2px] border border-[#D2D0CE] bg-white/95 text-[#605E5C] hover:border-[#2B579A] hover:bg-[#E1ECFA] hover:text-[#2B579A] group-hover:flex"
          >
            <Pencil className="h-2.5 w-2.5" />
          </button>
        )}

        <div className="mb-1 flex h-9 w-9 items-center justify-center">
          <MasterThumbnail master={master} size={36} />
        </div>

        <span className="line-clamp-2 w-full break-words text-[10px] leading-tight text-[#323130]">
          {master.name}
        </span>
      </div>
    );
  };

  const totalVisibleMatches =
    groupedResults.reduce((acc, g) => acc + g.masters.length, 0) +
    (showDocStencil ? docStencilMasters.length : 0);

  const contextMenuItems: ContextMenuItem[] = [];
  if (contextMenu) {
    const { master, masterIndex, stencilId, editableStencilId } = contextMenu;
    if (isSectionDividerMaster(master)) {
      const displayLabel = formatSectionDividerLabel(master.name);
      contextMenuItems.push({
        id: 'rename-header',
        label: 'Rename Section Header',
        icon: <Pencil className="h-3.5 w-3.5 text-[#2B579A]" />,
        onSelect: () => {
          setRenameHeaderValue(displayLabel);
          setRenamingHeader({ stencilId, masterId: master.id });
        },
      });
      contextMenuItems.push({
        id: 'insert-header-below',
        label: 'Insert Section Header Below',
        icon: <SeparatorHorizontal className="h-3.5 w-3.5 text-[#2B579A]" />,
        onSelect: () => handleOpenAddSectionHeader(stencilId, masterIndex + 1),
      });
      contextMenuItems.push({ id: 'sep-del-header', separator: true });
      contextMenuItems.push({
        id: 'delete-header',
        label: 'Delete Section Header',
        icon: <Trash2 className="h-3.5 w-3.5 text-[#A4262C]" />,
        onSelect: () => deleteStencilMaster(stencilId, master.id),
      });
    } else {
      contextMenuItems.push({
        id: 'drop-center',
        label: 'Drop on Page Center',
        icon: <PlusSquare className="h-3.5 w-3.5 text-[#2B579A]" />,
        onSelect: () => handleMasterDoubleClick(master),
      });

      if (editableStencilId && editingMaster === null) {
        contextMenuItems.push({
          id: 'edit-master',
          label: 'Edit Master Shape',
          icon: <Pencil className="h-3.5 w-3.5 text-[#2B579A]" />,
          onSelect: () => startEditMaster(editableStencilId, master.id),
        });
      }

      if (stencilId !== DOCUMENT_STENCIL_ID) {
        contextMenuItems.push({
          id: 'insert-header-above',
          label: 'Insert Section Header Above',
          icon: <SeparatorHorizontal className="h-3.5 w-3.5 text-[#2B579A]" />,
          onSelect: () => handleOpenAddSectionHeader(stencilId, masterIndex),
        });
      }

      const owningStencil =
        stencils.find((s) => s.id === stencilId) ??
        (editableStencilId ? stencils.find((s) => s.id === editableStencilId) : undefined);

      if (owningStencil) {
        contextMenuItems.push({ id: 'sep-export', separator: true });
        contextMenuItems.push({
          id: 'export-stencil',
          label: 'Export Stencil (.vssx)',
          icon: <Download className="h-3.5 w-3.5 text-[#605E5C]" />,
          onSelect: () => {
            void handleExportStencil(owningStencil);
          },
        });
      }
    }
  }

  return (
    <aside
      aria-disabled={!hasOpenDocument}
      className={`no-print flex w-[240px] shrink-0 flex-col border-r border-[#D2D0CE] bg-[#FAF9F8] ${
        !hasOpenDocument ? 'pointer-events-none select-none opacity-45 grayscale' : ''
      }`}
    >
      {/* Hidden Stencil File Picker */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".vssx,.vssm,.vss,.vsdx,.vsd,.vstx,.vst"
        className="hidden"
        onChange={(e) => {
          void handleFileChange(e);
        }}
      />

      {/* Pane Header */}
      <div
        ref={menuRef}
        className="relative flex h-8 shrink-0 items-center justify-between gap-1 border-b border-[#D2D0CE] bg-[#F3F2F1] pl-2.5 pr-1"
      >
        <span className="text-[12px] font-semibold text-[#323130]">Shapes</span>

        <div className="flex items-center gap-0.5">
        <div>
          <button
            type="button"
            onClick={() => setMenuOpen((prev) => !prev)}
            aria-expanded={menuOpen}
            aria-haspopup="menu"
            className="flex h-6 items-center gap-1 rounded-[2px] px-1.5 text-[11px] font-medium text-[#2B579A] hover:bg-[#E1ECFA] focus:outline-none focus:ring-1 focus:ring-[#2B579A]"
          >
            <FolderPlus className="h-3.5 w-3.5" />
            <span>More Shapes</span>
            <ChevronDown className="h-3 w-3 opacity-80" />
          </button>

          {menuOpen && (
            <div
              role="menu"
              className="absolute left-1.5 top-full z-40 mt-0.5 w-[212px] max-w-[calc(100%-12px)] rounded-[2px] border border-[#C8C6C4] bg-white py-1 shadow-md"
            >
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  void handleOpenStencilClick();
                }}
                className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[11px] text-[#323130] hover:bg-[#E1ECFA]"
              >
                <FolderOpen className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
                <span>Open Stencil (.vssx / .vss)...</span>
              </button>

              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setMenuOpen(false);
                  setCreatingStencil(true);
                }}
                className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[11px] text-[#323130] hover:bg-[#E1ECFA]"
              >
                <Plus className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
                <span>New Custom Stencil...</span>
              </button>

              <div className="my-1 border-t border-[#EDEBE9]" />

              <button
                type="button"
                role="menuitem"
                disabled={selectedShapeIds.length === 0}
                onClick={handleAddSelectedShape}
                className="flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[11px] text-[#323130] hover:bg-[#E1ECFA] disabled:cursor-not-allowed disabled:text-[#A19F9D] disabled:hover:bg-transparent"
              >
                <PlusSquare className="h-3.5 w-3.5 shrink-0 text-[#2B579A] opacity-90" />
                <span className="truncate">
                  Add Selected Shape to Stencil
                  {writableStencils.length > 0
                    ? ` (${writableStencils[writableStencils.length - 1].title})`
                    : ''}
                </span>
              </button>

              <div className="my-1 border-t border-[#EDEBE9]" />

              <button
                type="button"
                role="menuitemcheckbox"
                aria-checked={showDocStencil}
                onClick={() => {
                  const next = !showDocStencil;
                  setShowDocStencil(next);
                  if (next) {
                    setOpenIds((prev) => ({ ...prev, [DOCUMENT_STENCIL_ID]: true }));
                  }
                  setMenuOpen(false);
                }}
                className="flex w-full items-center justify-between gap-2 px-2.5 py-1.5 text-left text-[11px] text-[#323130] hover:bg-[#E1ECFA]"
              >
                <span className="flex items-center gap-2">
                  <FileBox className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
                  <span>Document Stencil</span>
                </span>
                {showDocStencil && <Check className="h-3.5 w-3.5 text-[#2B579A]" />}
              </button>
            </div>
          )}
        </div>
        <button
          type="button"
          title="Collapse Shapes Pane"
          aria-label="Collapse Shapes Pane"
          onClick={() => toggleViewOption('showStencilPane')}
          className="flex h-6 w-6 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] transition-colors hover:border-[#2B579A]/50 hover:bg-[#E1ECFA] hover:text-[#2B579A]"
        >
          <ChevronsLeft className="h-3.5 w-3.5" />
        </button>
        </div>
      </div>

      {/* Inline New Custom Stencil Input */}
      {creatingStencil && (
        <div className="flex items-center gap-1 border-b border-[#D2D0CE] bg-[#E1ECFA]/60 px-2 py-1.5">
          <input
            ref={newStencilInputRef}
            type="text"
            value={newStencilTitle}
            onChange={(e) => setNewStencilTitle(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleCreateStencilSubmit();
              if (e.key === 'Escape') {
                setCreatingStencil(false);
                setNewStencilTitle('My Shapes');
              }
            }}
            placeholder="Stencil name..."
            className="h-6 min-w-0 flex-1 rounded-[2px] border border-[#2B579A] bg-white px-1.5 text-[11px] text-[#323130] outline-none"
          />
          <button
            type="button"
            onClick={handleCreateStencilSubmit}
            title="Create stencil"
            aria-label="Create stencil"
            className="flex h-6 w-6 shrink-0 items-center justify-center rounded-[2px] bg-[#2B579A] text-white hover:bg-[#1E447E]"
          >
            <Check className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => {
              setCreatingStencil(false);
              setNewStencilTitle('My Shapes');
            }}
            title="Cancel"
            aria-label="Cancel creating stencil"
            className="flex h-6 w-6 shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] hover:bg-[#F3F2F1]"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Search Shapes */}
      <div className="shrink-0 border-b border-[#EDEBE9] p-1.5">
        <div className="flex h-6 items-center gap-1.5 rounded-[2px] border border-[#C8C6C4] bg-white px-2 focus-within:border-[#2B579A]">
          <Search className="h-3 w-3 shrink-0 text-[#605E5C]" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search shapes..."
            aria-label="Search shapes across stencils"
            className="w-full min-w-0 bg-transparent text-[11px] text-[#323130] placeholder-[#8A8886] outline-none"
          />
          {search && (
            <button
              type="button"
              onClick={() => setSearch('')}
              aria-label="Clear search"
              className="text-[#605E5C] hover:text-[#201F1E]"
            >
              <X className="h-3 w-3" />
            </button>
          )}
        </div>
      </div>

      {/* Stencil Accordion List */}
      <div className="flex-1 overflow-y-auto">
        {/* Optional Document Stencil */}
        {showDocStencil && (!isSearching || docStencilMasters.length > 0) && (
          <div className="border-b border-[#D2D0CE]">
            <div className="flex h-7 items-center bg-[#E1ECFA]/55 hover:bg-[#E1ECFA]">
              <button
                type="button"
                onClick={() => toggleStencil(DOCUMENT_STENCIL_ID)}
                className="flex min-w-0 flex-1 items-center gap-1 px-2 text-left text-[11px] font-semibold text-[#2B579A]"
              >
                {isSearching || openIds[DOCUMENT_STENCIL_ID] ? (
                  <ChevronDown className="h-3.5 w-3.5 shrink-0" />
                ) : (
                  <ChevronRight className="h-3.5 w-3.5 shrink-0" />
                )}
                <FileBox className="h-3 w-3 shrink-0" />
                <span className="truncate">Document Stencil</span>
                <span className="ml-auto rounded-full bg-white/80 px-1.5 py-0 text-[9px] font-semibold text-[#2B579A]">
                  {docStencilMasters.length}
                </span>
              </button>
            </div>

            {(isSearching || openIds[DOCUMENT_STENCIL_ID]) && (
              <div className="grid grid-cols-2 gap-1 bg-white/60 p-1.5">
                {docStencilMasters.length > 0 ? (
                  docStencilMasters.map((master, idx) =>
                    renderMasterCard(
                      DOCUMENT_STENCIL_ID,
                      master,
                      idx,
                      findOwningStencilId(master.id),
                    ),
                  )
                ) : (
                  <p className="col-span-2 px-1 py-2 text-center text-[10px] italic text-[#8A8886]">
                    No masters embedded in this drawing yet.
                  </p>
                )}
              </div>
            )}
          </div>
        )}

        {/* Loaded & Custom Stencils */}
        {groupedResults.map(({ stencil, masters }) => {
          const isOpen = isSearching || Boolean(openIds[stencil.id]);
          const shapeCount = masters.filter((m) => !isSectionDividerMaster(m)).length;
          const isAddingHeaderHere = addingHeaderFor?.stencilId === stencil.id;
          const isStencilDropTarget =
            dropTarget?.stencilId === stencil.id && dropTarget.kind === 'stencil-end';
          const isBuiltin = stencil.id.startsWith('builtin-');
          const isModified = !isBuiltin && Boolean(stencil.isDirty);

          const headerStyleClass = isStencilDropTarget
            ? 'bg-[#E1ECFA]'
            : isModified
              ? 'border-l-[3px] border-l-[#D97706] bg-[#FFF4CE] hover:bg-[#FFEBB5]'
              : !isBuiltin
                ? 'border-l-[3px] border-l-[#2B579A] bg-[#E8F1FC] hover:bg-[#D9E8FA]'
                : 'bg-[#F3F2F1] hover:bg-[#EDEBE9]';

          const titleTextClass = isModified
            ? 'text-[#7A4B00]'
            : !isBuiltin
              ? 'text-[#1E447E]'
              : 'text-[#323130]';

          const badgeClass = isModified
            ? 'bg-[#FDE68A] text-[#7A4B00]'
            : !isBuiltin
              ? 'bg-[#D6E4F7] text-[#1E447E]'
              : 'bg-[#E1DFDD] text-[#605E5C]';

          return (
            <div
              key={stencil.id}
              className={`border-b border-[#EDEBE9] ${
                isStencilDropTarget ? 'ring-1 ring-inset ring-[#2B579A]' : ''
              }`}
            >
              <div
                onDragOver={(e) => {
                  if (isSearching || !isInternalStencilDrag(e)) return;
                  e.preventDefault();
                  e.dataTransfer.dropEffect = 'move';
                  setDropTarget({
                    stencilId: stencil.id,
                    targetIndex: stencil.masters.length,
                    kind: 'stencil-end',
                  });
                }}
                onDrop={(e) => {
                  if (isSearching) return;
                  const payload = readDraggedPayload(e);
                  if (!payload) return;
                  e.preventDefault();
                  e.stopPropagation();
                  moveStencilMaster(
                    payload.stencilId,
                    payload.masterId,
                    stencil.id,
                    stencil.masters.length,
                  );
                  setOpenIds((prev) => ({ ...prev, [stencil.id]: true }));
                  handleDragEnd();
                }}
                className={`flex h-7 items-center pr-1 ${headerStyleClass}`}
              >
                <button
                  type="button"
                  onClick={() => toggleStencil(stencil.id)}
                  className={`flex h-full min-w-0 flex-1 items-center gap-1 pl-2 pr-1 text-left text-[11px] font-semibold ${titleTextClass}`}
                >
                  {isOpen ? (
                    <ChevronDown className="h-3.5 w-3.5 shrink-0 opacity-75" />
                  ) : (
                    <ChevronRight className="h-3.5 w-3.5 shrink-0 opacity-75" />
                  )}
                  <span
                    className="truncate"
                    title={
                      isModified
                        ? `${stencil.title} — Modified (not yet exported)`
                        : !isBuiltin
                          ? `${stencil.title} — Opened stencil`
                          : `${stencil.title} — Built-in stencil`
                    }
                  >
                    {stencil.title}
                  </span>
                  {isModified && (
                    <span
                      className="h-1.5 w-1.5 shrink-0 rounded-full bg-[#D97706]"
                      title="Modified since opened/exported"
                    />
                  )}
                  <span
                    className={`ml-auto shrink-0 rounded-full px-1.5 py-0 text-[9px] font-semibold ${badgeClass}`}
                  >
                    {shapeCount}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => handleOpenAddSectionHeader(stencil.id)}
                  title={`Insert section header in "${stencil.title}"`}
                  aria-label={`Insert section header in ${stencil.title}`}
                  className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] text-[#605E5C] hover:bg-white/70 hover:text-[#2B579A]"
                >
                  <SeparatorHorizontal className="h-3 w-3" />
                </button>

                <button
                  type="button"
                  onClick={() => {
                    void handleExportStencil(stencil);
                  }}
                  title={
                    isModified
                      ? `Save / Export modified "${stencil.title}" as .vssx`
                      : `Save / Export "${stencil.title}" as .vssx`
                  }
                  aria-label={`Export ${stencil.title} as .vssx`}
                  className={`flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] hover:bg-white/70 ${
                    isModified ? 'text-[#B45309] hover:text-[#7A4B00]' : 'text-[#605E5C] hover:text-[#2B579A]'
                  }`}
                >
                  <Download className="h-3 w-3" />
                </button>

                {!isBuiltin && (
                  <button
                    type="button"
                    onClick={() => closeStencil(stencil.id)}
                    title={
                      isModified
                        ? `Close "${stencil.title}" (has unexported changes)`
                        : `Close "${stencil.title}"`
                    }
                    aria-label={`Close ${stencil.title}`}
                    className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]"
                  >
                    <X className="h-3 w-3" />
                  </button>
                )}
              </div>

              {isOpen && (
                <div
                  onDragOver={(e) => {
                    if (isSearching || !isInternalStencilDrag(e)) return;
                    e.preventDefault();
                    e.dataTransfer.dropEffect = 'move';
                    setDropTarget({
                      stencilId: stencil.id,
                      targetIndex: stencil.masters.length,
                      kind: 'stencil-end',
                    });
                  }}
                  onDrop={(e) => {
                    if (isSearching) return;
                    const payload = readDraggedPayload(e);
                    if (!payload) return;
                    e.preventDefault();
                    e.stopPropagation();
                    moveStencilMaster(
                      payload.stencilId,
                      payload.masterId,
                      stencil.id,
                      stencil.masters.length,
                    );
                    handleDragEnd();
                  }}
                  className={`grid grid-cols-2 gap-1 p-1.5 ${
                    isStencilDropTarget ? 'bg-[#E1ECFA]/35' : ''
                  }`}
                >
                  {isAddingHeaderHere && (
                    <div className="col-span-full flex items-center gap-1 rounded-[2px] border border-[#2B579A] bg-[#E1ECFA]/60 px-1.5 py-1">
                      <input
                        ref={newHeaderInputRef}
                        type="text"
                        value={newHeaderTitle}
                        onChange={(e) => setNewHeaderTitle(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') handleAddSectionHeaderSubmit();
                          if (e.key === 'Escape') {
                            setAddingHeaderFor(null);
                            setNewHeaderTitle('');
                          }
                        }}
                        placeholder="Section header name..."
                        className="h-5 min-w-0 flex-1 rounded-[2px] border border-[#2B579A] bg-white px-1.5 text-[10px] text-[#323130] outline-none"
                      />
                      <button
                        type="button"
                        onClick={handleAddSectionHeaderSubmit}
                        title="Insert section header"
                        aria-label="Insert section header"
                        className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] bg-[#2B579A] text-white hover:bg-[#1E447E]"
                      >
                        <Check className="h-3 w-3" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setAddingHeaderFor(null);
                          setNewHeaderTitle('');
                        }}
                        title="Cancel"
                        aria-label="Cancel section header"
                        className="flex h-5 w-5 shrink-0 items-center justify-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] hover:bg-[#F3F2F1]"
                      >
                        <X className="h-3 w-3" />
                      </button>
                    </div>
                  )}
                  {masters.length > 0 ? (
                    masters.map((master, idx) =>
                      renderMasterCard(stencil.id, master, idx, stencil.id),
                    )
                  ) : (
                    <p className="col-span-2 px-1 py-2 text-center text-[10px] italic text-[#8A8886]">
                      Empty stencil. Select a shape and use More Shapes → Add Selected Shape.
                    </p>
                  )}
                </div>
              )}
            </div>
          );
        })}

        {isSearching && totalVisibleMatches === 0 && (
          <div className="px-3 py-6 text-center text-[11px] text-[#605E5C]">
            No shapes matching &ldquo;{trimmedSearch}&rdquo;.
          </div>
        )}
      </div>

      {contextMenu && (
        <ContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          items={contextMenuItems}
          onClose={() => setContextMenu(null)}
        />
      )}
    </aside>
  );
}
