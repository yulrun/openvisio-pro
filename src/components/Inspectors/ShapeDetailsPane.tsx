import { useState } from 'react';
import { ChevronDown, ChevronRight, Database, Ruler } from 'lucide-react';
import { ShapeDataPane } from '@/components/Inspectors/ShapeDataPane';
import { SizePositionPane } from '@/components/Inspectors/SizePositionPane';

const EMBEDDED_PANE_CLASS =
  '[&>div]:h-auto [&>div]:overflow-visible [&>div>.flex-1]:flex-none [&>div>.flex-1]:overflow-visible';

export function ShapeDetailsPane() {
  const [dataOpen, setDataOpen] = useState(true);
  const [sizeOpen, setSizeOpen] = useState(true);

  return (
    <div className="h-full overflow-y-auto bg-[#FAF9F8] text-[11px]">
      <section className="border-b border-[#D2D0CE]">
        <button
          type="button"
          onClick={() => setDataOpen((v) => !v)}
          aria-expanded={dataOpen}
          className="flex h-7 w-full items-center gap-1.5 border-b border-[#E1DFDD] bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
        >
          {dataOpen ? (
            <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          ) : (
            <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          )}
          <Database className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <span>Shape Data</span>
        </button>
        {dataOpen && (
          <div className={EMBEDDED_PANE_CLASS}>
            <ShapeDataPane />
          </div>
        )}
      </section>

      <section className="border-b border-[#D2D0CE]">
        <button
          type="button"
          onClick={() => setSizeOpen((v) => !v)}
          aria-expanded={sizeOpen}
          className="flex h-7 w-full items-center gap-1.5 border-b border-[#E1DFDD] bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
        >
          {sizeOpen ? (
            <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          ) : (
            <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          )}
          <Ruler className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <span>Size &amp; Position</span>
        </button>
        {sizeOpen && (
          <div className={EMBEDDED_PANE_CLASS}>
            <SizePositionPane />
          </div>
        )}
      </section>
    </div>
  );
}
