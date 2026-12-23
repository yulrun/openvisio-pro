import { useEffect, type ComponentType } from 'react';
import { ChevronsRight, FileText, Map, SlidersHorizontal } from 'lucide-react';
import { DetailsPane } from '@/components/Inspectors/DetailsPane';
import { PanExplorerPane } from '@/components/Inspectors/PanExplorerPane';
import { ShapeDetailsPane } from '@/components/Inspectors/ShapeDetailsPane';
import { useEditorStore } from '@/store/useEditorStore';
import type { InspectorTabId } from '@/types/visio';

interface InspectorTabMeta {
  id: InspectorTabId;
  label: string;
  icon: ComponentType<{ className?: string }>;
}

const INSPECTOR_TABS: readonly InspectorTabMeta[] = [
  { id: 'details', label: 'Details', icon: FileText },
  { id: 'shapeDetails', label: 'Shape Details', icon: SlidersHorizontal },
  { id: 'panExplorer', label: 'Pan & Explorer', icon: Map },
];

export function InspectorDock() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const activeTab = useEditorStore((s) => s.activeInspectorTab);
  const setActiveTab = useEditorStore((s) => s.setActiveInspectorTab);
  const toggleViewOption = useEditorStore((s) => s.toggleViewOption);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const hasSelection = selectedShapeIds.length > 0;

  useEffect(() => {
    if (activeTab === 'shapeDetails' && !hasSelection) {
      setActiveTab('details');
    }
  }, [activeTab, hasSelection, setActiveTab]);

  return (
    <aside
      aria-disabled={!hasOpenDocument}
      className={`no-print flex w-[312px] shrink-0 flex-col border-l border-[#D2D0CE] bg-[#FAF9F8] ${
        !hasOpenDocument ? 'pointer-events-none select-none opacity-45 grayscale' : ''
      }`}
    >
      <div
        role="tablist"
        aria-label="Inspector Panes"
        className="flex shrink-0 border-b border-[#D2D0CE] bg-[#F3F2F1]"
      >
        {INSPECTOR_TABS.map(({ id, label, icon: Icon }) => {
          const isDisabled = id === 'shapeDetails' && !hasSelection;
          const active = activeTab === id && !isDisabled;
          return (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={active}
              aria-disabled={isDisabled}
              disabled={isDisabled}
              title={isDisabled ? 'Select a shape to view Shape Details' : label}
              onClick={() => {
                if (isDisabled) return;
                setActiveTab(id);
              }}
              className={`flex min-w-0 flex-1 flex-col items-center justify-center gap-0.5 border-b-2 px-1 py-1.5 text-[10px] font-medium leading-tight whitespace-nowrap transition-colors ${
                isDisabled
                  ? 'cursor-not-allowed border-transparent text-[#A19F9D] opacity-45'
                  : active
                    ? 'border-[#2B579A] bg-white text-[#2B579A]'
                    : 'border-transparent text-[#605E5C] hover:bg-[#EDEBE9] hover:text-[#201F1E]'
              }`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" />
              <span className="truncate">{label}</span>
            </button>
          );
        })}
        <button
          type="button"
          title="Collapse Inspector Pane"
          aria-label="Collapse Inspector Pane"
          onClick={() => toggleViewOption('showInspectorPane')}
          className="m-1 flex h-6 w-6 shrink-0 items-center justify-center self-center rounded-[2px] border border-[#C8C6C4] bg-white text-[#605E5C] transition-colors hover:border-[#2B579A]/50 hover:bg-[#E1ECFA] hover:text-[#2B579A]"
        >
          <ChevronsRight className="h-3.5 w-3.5" />
        </button>
      </div>

      <div className="min-h-0 flex-1 overflow-hidden">
        {activeTab === 'details' && <DetailsPane />}
        {activeTab === 'shapeDetails' && hasSelection && <ShapeDetailsPane />}
        {activeTab === 'panExplorer' && <PanExplorerPane />}
      </div>
    </aside>
  );
}
