import { useEffect, useRef, useState } from 'react';
import { FilePlus2, Layers, Pencil, Plus, Trash2 } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import type { VPage } from '@/types/visio';

interface ContextMenuState {
  pageId: number;
  x: number;
  y: number;
}

export function PageTabs() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const pages = useEditorStore((s) => s.doc.pages);
  const activePageId = useEditorStore((s) => s.activePageId);
  const setActivePage = useEditorStore((s) => s.setActivePage);
  const addPage = useEditorStore((s) => s.addPage);
  const renamePage = useEditorStore((s) => s.renamePage);
  const deletePage = useEditorStore((s) => s.deletePage);

  const [editingPageId, setEditingPageId] = useState<number | null>(null);
  const [draftName, setDraftName] = useState('');
  const [menu, setMenu] = useState<ContextMenuState | null>(null);

  const inputRef = useRef<HTMLInputElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  const foregroundPages = pages.filter((p) => !p.isBackground);
  const backgroundPages = pages.filter((p) => p.isBackground);

  useEffect(() => {
    if (editingPageId !== null) {
      inputRef.current?.focus();
      inputRef.current?.select();
    }
  }, [editingPageId]);

  useEffect(() => {
    if (!menu) return;
    const onDown = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenu(null);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMenu(null);
    };
    window.addEventListener('mousedown', onDown);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onDown);
      window.removeEventListener('keydown', onKey);
    };
  }, [menu]);

  const startRename = (page: VPage) => {
    setMenu(null);
    setEditingPageId(page.id);
    setDraftName(page.name);
  };

  const commitRename = () => {
    if (editingPageId === null) return;
    const trimmed = draftName.trim();
    if (trimmed) {
      renamePage(editingPageId, trimmed);
    }
    setEditingPageId(null);
  };

  const openContextMenu = (e: React.MouseEvent, pageId: number) => {
    e.preventDefault();
    e.stopPropagation();
    const x = Math.min(e.clientX, window.innerWidth - 190);
    const y = Math.max(8, e.clientY - 120);
    setMenu({ pageId, x, y });
  };

  const renderTab = (page: VPage) => {
    const isActive = page.id === activePageId;
    const isEditing = editingPageId === page.id;

    if (isEditing) {
      return (
        <input
          key={page.id}
          ref={inputRef}
          type="text"
          value={draftName}
          onChange={(e) => setDraftName(e.target.value)}
          onBlur={commitRename}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              commitRename();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              setEditingPageId(null);
            }
          }}
          className="h-5 w-28 rounded-b border border-[#2B579A] bg-white px-2 text-[11px] font-medium text-[#201F1E] outline-none"
        />
      );
    }

    return (
      <button
        key={page.id}
        type="button"
        onClick={() => setActivePage(page.id)}
        onDoubleClick={() => startRename(page)}
        onContextMenu={(e) => openContextMenu(e, page.id)}
        title={
          page.isBackground
            ? `${page.name} (Background page — double-click to rename, right-click for options)`
            : `${page.name} (Double-click to rename, right-click for options)`
        }
        className={`flex h-full items-center gap-1 rounded-b px-3 text-[11px] transition-colors ${
          isActive
            ? 'border-x border-b border-[#D2D0CE] bg-white font-semibold text-[#2B579A]'
            : page.isBackground
              ? 'text-[#7A7876] hover:bg-[#E1DFDD]'
              : 'text-[#605E5C] hover:bg-[#E1DFDD]'
        } ${page.isBackground ? 'italic' : ''}`}
      >
        {page.isBackground && <Layers className="h-2.5 w-2.5 opacity-70" />}
        <span className="max-w-[140px] truncate">{page.name}</span>
      </button>
    );
  };

  const menuPage = menu ? pages.find((p) => p.id === menu.pageId) : undefined;
  const canDeleteMenuPage =
    menuPage !== undefined &&
    pages.length > 1 &&
    (menuPage.isBackground || foregroundPages.length > 1);

  if (!hasOpenDocument) {
    return (
      <div
        aria-disabled="true"
        className="no-print flex h-[26px] shrink-0 items-center border-t border-[#D2D0CE] bg-[#F3F2F1] px-3 text-[11px] text-[#A19F9D] select-none"
      >
        No sheet open
      </div>
    );
  }

  return (
    <div className="no-print relative flex h-[26px] shrink-0 items-center border-t border-[#D2D0CE] bg-[#F3F2F1] px-2 select-none">
      <div className="flex h-full items-center gap-0.5 overflow-x-auto">
        {foregroundPages.map(renderTab)}

        {backgroundPages.length > 0 && (
          <>
            <div className="mx-1 h-3.5 w-px bg-[#C8C6C4]" title="Background Pages" />
            {backgroundPages.map(renderTab)}
          </>
        )}

        <button
          type="button"
          onClick={() => addPage()}
          title="Insert Page"
          className="ml-1 flex h-5 w-5 shrink-0 items-center justify-center rounded text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#2B579A]"
        >
          <Plus className="h-3.5 w-3.5" />
        </button>
      </div>

      {menu && menuPage && (
        <div
          ref={menuRef}
          style={{ left: menu.x, top: menu.y }}
          className="fixed z-50 w-48 overflow-hidden rounded border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#201F1E] shadow-xl"
        >
          <button
            type="button"
            onClick={() => startRename(menuPage)}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-[#E1ECFA] hover:text-[#2B579A]"
          >
            <Pencil className="h-3.5 w-3.5" />
            Rename
          </button>
          <button
            type="button"
            onClick={() => {
              addPage();
              setMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-[#E1ECFA] hover:text-[#2B579A]"
          >
            <FilePlus2 className="h-3.5 w-3.5" />
            Insert Page
          </button>
          <button
            type="button"
            onClick={() => {
              addPage({
                isBackground: true,
                name: `VBackground-${backgroundPages.length + 1}`,
              });
              setMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-[#E1ECFA] hover:text-[#2B579A]"
          >
            <Layers className="h-3.5 w-3.5" />
            Insert Background Page
          </button>
          <div className="my-1 h-px bg-[#EDEBE9]" />
          <button
            type="button"
            disabled={!canDeleteMenuPage}
            onClick={() => {
              deletePage(menuPage.id);
              setMenu(null);
            }}
            className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-[#A4262C] hover:bg-[#FEE2E2] disabled:cursor-not-allowed disabled:opacity-40 disabled:hover:bg-transparent"
          >
            <Trash2 className="h-3.5 w-3.5" />
            Delete Page
          </button>
        </div>
      )}
    </div>
  );
}
