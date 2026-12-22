import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type JSX,
  type ReactNode,
} from 'react';
import { Check, ChevronRight } from 'lucide-react';

export interface ContextMenuItem {
  id: string;
  label?: string;
  shortcut?: string;
  icon?: ReactNode;
  checked?: boolean;
  disabled?: boolean;
  danger?: boolean;
  separator?: boolean;
  submenu?: ContextMenuItem[];
  onSelect?: () => void;
}

export interface ContextMenuProps {
  x: number;
  y: number;
  items: ContextMenuItem[];
  onClose: () => void;
}

const VIEWPORT_MARGIN = 6;

interface MenuListProps {
  items: ContextMenuItem[];
  onClose: () => void;
  depth: number;
}

interface SubmenuPopupProps {
  items: ContextMenuItem[];
  onClose: () => void;
  depth: number;
  anchorEl: HTMLDivElement | null;
}

function SubmenuPopup({ items, onClose, depth, anchorEl }: SubmenuPopupProps): JSX.Element {
  const panelRef = useRef<HTMLDivElement>(null);
  const [coords, setCoords] = useState<{ left: number; top: number }>({ left: 0, top: 0 });
  const [positioned, setPositioned] = useState(false);

  useLayoutEffect(() => {
    const panel = panelRef.current;
    if (!panel || !anchorEl) return;

    const anchorRect = anchorEl.getBoundingClientRect();
    const panelRect = panel.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;

    let left = anchorRect.right - 2;
    if (left + panelRect.width > vw - VIEWPORT_MARGIN) {
      left = anchorRect.left - panelRect.width + 2;
    }
    if (left < VIEWPORT_MARGIN) {
      left = Math.max(VIEWPORT_MARGIN, vw - panelRect.width - VIEWPORT_MARGIN);
    }

    let top = anchorRect.top - 4;
    if (top + panelRect.height > vh - VIEWPORT_MARGIN) {
      top = vh - panelRect.height - VIEWPORT_MARGIN;
    }
    if (top < VIEWPORT_MARGIN) {
      top = VIEWPORT_MARGIN;
    }

    setCoords({ left, top });
    setPositioned(true);
  }, [anchorEl, items]);

  return (
    <div
      ref={panelRef}
      role="menu"
      style={{
        position: 'fixed',
        left: coords.left,
        top: coords.top,
        zIndex: 60 + depth,
        visibility: positioned ? 'visible' : 'hidden',
      }}
      className="min-w-[196px] rounded-[2px] border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#201F1E] shadow-[0_6px_20px_rgba(0,0,0,0.14),0_1px_4px_rgba(0,0,0,0.08)] select-none"
      onContextMenu={(e) => e.preventDefault()}
    >
      <MenuList items={items} onClose={onClose} depth={depth + 1} />
    </div>
  );
}

function MenuList({ items, onClose, depth }: MenuListProps): JSX.Element {
  const [activeSubmenuId, setActiveSubmenuId] = useState<string | null>(null);
  const rowRefs = useRef<Record<string, HTMLDivElement | null>>({});

  return (
    <>
      {items.map((item) => {
        if (item.separator) {
          return <div key={item.id} role="separator" className="my-1 h-px bg-[#EDEBE9]" />;
        }

        const hasSubmenu = Boolean(item.submenu && item.submenu.length > 0);
        const isDisabled = Boolean(item.disabled);
        const isSubmenuOpen = !isDisabled && hasSubmenu && activeSubmenuId === item.id;

        const rowClass = isDisabled
          ? 'text-[#A19F9D] cursor-default'
          : item.danger
            ? 'text-[#201F1E] hover:bg-[#FDE7E9] hover:text-[#A4262C] cursor-pointer'
            : isSubmenuOpen
              ? 'bg-[#E1ECFA] text-[#2B579A] cursor-pointer'
              : 'text-[#201F1E] hover:bg-[#E1ECFA] hover:text-[#2B579A] cursor-pointer';

        return (
          <div
            key={item.id}
            ref={(el) => {
              rowRefs.current[item.id] = el;
            }}
            role="menuitem"
            aria-disabled={isDisabled}
            aria-haspopup={hasSubmenu || undefined}
            aria-expanded={hasSubmenu ? isSubmenuOpen : undefined}
            className={`relative flex h-[24px] items-center px-2 transition-colors ${rowClass}`}
            onMouseEnter={() => {
              if (!isDisabled && hasSubmenu) {
                setActiveSubmenuId(item.id);
              } else {
                setActiveSubmenuId(null);
              }
            }}
            onClick={(e) => {
              e.stopPropagation();
              if (isDisabled) return;
              if (hasSubmenu) {
                setActiveSubmenuId(item.id);
                return;
              }
              onClose();
              item.onSelect?.();
            }}
          >
            <span className="mr-1.5 flex w-4 shrink-0 items-center justify-center">
              {item.checked ? (
                <Check size={12} strokeWidth={2.25} className={isDisabled ? 'text-[#A19F9D]' : 'text-[#2B579A]'} />
              ) : (
                item.icon ?? null
              )}
            </span>

            <span className="flex-1 truncate pr-4 leading-none">{item.label ?? ''}</span>

            {hasSubmenu ? (
              <ChevronRight size={12} className="shrink-0 opacity-75" />
            ) : item.shortcut ? (
              <span
                className={`ml-2 shrink-0 text-[10px] tabular-nums leading-none ${
                  isDisabled ? 'text-[#C8C6C4]' : 'text-[#605E5C]'
                }`}
              >
                {item.shortcut}
              </span>
            ) : null}

            {isSubmenuOpen && item.submenu && (
              <SubmenuPopup
                items={item.submenu}
                onClose={onClose}
                depth={depth}
                anchorEl={rowRefs.current[item.id] ?? null}
              />
            )}
          </div>
        );
      })}
    </>
  );
}

export function ContextMenu({ x, y, items, onClose }: ContextMenuProps): JSX.Element {
  const rootRef = useRef<HTMLDivElement>(null);
  const [coords, setCoords] = useState<{ left: number; top: number }>({ left: x, top: y });
  const [positioned, setPositioned] = useState(false);

  useLayoutEffect(() => {
    const el = rootRef.current;
    if (!el) return;

    const rect = el.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;

    let left = x;
    if (left + rect.width > vw - VIEWPORT_MARGIN) {
      left = Math.max(VIEWPORT_MARGIN, vw - rect.width - VIEWPORT_MARGIN);
    }
    if (left < VIEWPORT_MARGIN) {
      left = VIEWPORT_MARGIN;
    }

    let top = y;
    if (top + rect.height > vh - VIEWPORT_MARGIN) {
      top = Math.max(VIEWPORT_MARGIN, vh - rect.height - VIEWPORT_MARGIN);
    }
    if (top < VIEWPORT_MARGIN) {
      top = VIEWPORT_MARGIN;
    }

    setCoords({ left, top });
    setPositioned(true);
  }, [x, y, items]);

  useEffect(() => {
    const handleMouseDown = (e: MouseEvent) => {
      const target = e.target;
      if (target instanceof Node && rootRef.current?.contains(target)) {
        return;
      }
      onClose();
    };

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };

    const handleResize = () => {
      onClose();
    };

    window.addEventListener('mousedown', handleMouseDown);
    window.addEventListener('keydown', handleKeyDown, true);
    window.addEventListener('resize', handleResize);
    return () => {
      window.removeEventListener('mousedown', handleMouseDown);
      window.removeEventListener('keydown', handleKeyDown, true);
      window.removeEventListener('resize', handleResize);
    };
  }, [onClose]);

  return (
    <div
      ref={rootRef}
      role="menu"
      style={{
        position: 'fixed',
        left: coords.left,
        top: coords.top,
        zIndex: 60,
        visibility: positioned ? 'visible' : 'hidden',
      }}
      className="min-w-[196px] rounded-[2px] border border-[#C8C6C4] bg-white py-1 text-[11px] text-[#201F1E] shadow-[0_6px_20px_rgba(0,0,0,0.14),0_1px_4px_rgba(0,0,0,0.08)] select-none"
      onPointerDown={(e) => e.stopPropagation()}
      onMouseDown={(e) => e.stopPropagation()}
      onContextMenu={(e) => e.preventDefault()}
    >
      <MenuList items={items} onClose={onClose} depth={1} />
    </div>
  );
}
