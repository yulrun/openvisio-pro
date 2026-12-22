import { useEffect, type ComponentType } from 'react';
import { FileText, FolderTree, Map, Paintbrush, SlidersHorizontal } from 'lucide-react';
import { DetailsPane } from '@/components/Inspectors/DetailsPane';
import { DrawingExplorerPane } from '@/components/Inspectors/DrawingExplorerPane';
import { FormatShapePane } from '@/components/Inspectors/FormatShapePane';
import { PanZoomPane } from '@/components/Inspectors/PanZoomPane';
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
  { id: 'formatShape', label: 'Format', icon: Paintbrush },
  { id: 'panZoom', label: 'Pan & Zoom', icon: Map },
  { id: 'drawingExplorer', label: 'Explorer', icon: FolderTree },
];

export function InspectorDock() {
  const activeTab = useEditorStore((s) => s.activeInspectorTab);
  const setActiveTab = useEditorStore((s) => s.setActiveInspectorTab);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const hasSelection = selectedShapeIds.length > 0;

  useEffect(() => {
    if (activeTab === 'shapeDetails' && !hasSelection) {
      setActiveTab('details');
    }
  }, [activeTab, hasSelection, setActiveTab]);

  return (
    <aside className="no-print flex w-[312px] shrink-0 flex-col border-l border-[#D2D0CE] bg-[#FAF9F8]">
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
              className={`flex min-w-0 flex-1 flex-col items-center justify-center gap-0.5 border-b-2 px-0.5 py-1.5 text-[9px] font-medium leading-tight whitespace-nowrap transition-colors ${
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
      </div>

      <div className="min-h-0 flex-1 overflow-hidden">
        {activeTab === 'details' && <DetailsPane />}
        {activeTab === 'shapeDetails' && hasSelection && <ShapeDetailsPane />}
        {activeTab === 'formatShape' && <FormatShapePane />}
        {activeTab === 'panZoom' && <PanZoomPane />}
        {activeTab === 'drawingExplorer' && <DrawingExplorerPane />}
      </div>
    </aside>
  );
}
