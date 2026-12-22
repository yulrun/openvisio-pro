import { useEffect, useState } from 'react';
import { ChevronDown, ChevronRight, FolderTree } from 'lucide-react';
import { DrawingExplorerPane } from '@/components/Inspectors/DrawingExplorerPane';
import { PanZoomPane } from '@/components/Inspectors/PanZoomPane';

const EMBEDDED_PANE_CLASS =
  '[&>div]:h-auto [&>div]:overflow-visible [&>div>.flex-1]:flex-none [&>div>.flex-1]:overflow-visible';

export function PanExplorerPane() {
  const [explorerOpen, setExplorerOpen] = useState(false);

  useEffect(() => {
    const handleExpandExplorer = () => {
      setExplorerOpen(true);
    };
    window.addEventListener('openvisio:expand-explorer', handleExpandExplorer);
    return () => {
      window.removeEventListener('openvisio:expand-explorer', handleExpandExplorer);
    };
  }, []);

  return (
    <div className="h-full overflow-y-auto bg-[#FAF9F8] text-[11px]">
      <div className={EMBEDDED_PANE_CLASS}>
        <PanZoomPane />
      </div>

      <section className="border-y border-[#D2D0CE]">
        <button
          type="button"
          onClick={() => setExplorerOpen((v) => !v)}
          aria-expanded={explorerOpen}
          className="flex h-7 w-full items-center gap-1.5 border-b border-[#E1DFDD] bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
        >
          {explorerOpen ? (
            <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          ) : (
            <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          )}
          <FolderTree className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <span>Drawing Explorer</span>
        </button>
        {explorerOpen && (
          <div className={EMBEDDED_PANE_CLASS}>
            <DrawingExplorerPane />
          </div>
        )}
      </section>
    </div>
  );
}
