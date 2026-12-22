import type { ComponentType } from 'react';
import { Database, FileText, FolderTree, Map, Paintbrush, Ruler } from 'lucide-react';
import { DetailsPane } from '@/components/Inspectors/DetailsPane';
import { DrawingExplorerPane } from '@/components/Inspectors/DrawingExplorerPane';
import { FormatShapePane } from '@/components/Inspectors/FormatShapePane';
import { PanZoomPane } from '@/components/Inspectors/PanZoomPane';
import { ShapeDataPane } from '@/components/Inspectors/ShapeDataPane';
import { SizePositionPane } from '@/components/Inspectors/SizePositionPane';
import { useEditorStore } from '@/store/useEditorStore';
import type { InspectorTabId } from '@/types/visio';

interface InspectorTabMeta {
  id: InspectorTabId;
  label: string;
  icon: ComponentType<{ className?: string }>;
}

const INSPECTOR_TABS: readonly InspectorTabMeta[] = [
  { id: 'details', label: 'Details', icon: FileText },
  { id: 'shapeData', label: 'Shape Data', icon: Database },
  { id: 'sizePosition', label: 'Size & Pos', icon: Ruler },
  { id: 'formatShape', label: 'Format', icon: Paintbrush },
  { id: 'panZoom', label: 'Pan & Zoom', icon: Map },
  { id: 'drawingExplorer', label: 'Explorer', icon: FolderTree },
];

export function InspectorDock() {
  const activeTab = useEditorStore((s) => s.activeInspectorTab);
  const setActiveTab = useEditorStore((s) => s.setActiveInspectorTab);

  return (
    <aside className="no-print flex w-[312px] shrink-0 flex-col border-l border-[#D2D0CE] bg-[#FAF9F8]">
      <div
        role="tablist"
        aria-label="Inspector Panes"
        className="flex shrink-0 border-b border-[#D2D0CE] bg-[#F3F2F1]"
      >
        {INSPECTOR_TABS.map(({ id, label, icon: Icon }) => {
          const active = activeTab === id;
          return (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={active}
              title={label}
              onClick={() => setActiveTab(id)}
              className={`flex min-w-0 flex-1 flex-col items-center justify-center gap-0.5 border-b-2 px-0.5 py-1.5 text-[9px] font-medium leading-tight whitespace-nowrap transition-colors ${
                active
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
        {activeTab === 'shapeData' && <ShapeDataPane />}
        {activeTab === 'sizePosition' && <SizePositionPane />}
        {activeTab === 'formatShape' && <FormatShapePane />}
        {activeTab === 'panZoom' && <PanZoomPane />}
        {activeTab === 'drawingExplorer' && <DrawingExplorerPane />}
      </div>
    </aside>
  );
}
