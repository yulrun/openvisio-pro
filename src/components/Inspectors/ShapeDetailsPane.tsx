import { useMemo, useState } from 'react';
import { ChevronDown, ChevronRight, Database, Paintbrush, Ruler } from 'lucide-react';
import { FormatShapePane } from '@/components/Inspectors/FormatShapePane';
import { ShapeDataPane } from '@/components/Inspectors/ShapeDataPane';
import { SizePositionPane } from '@/components/Inspectors/SizePositionPane';
import { useEditorStore } from '@/store/useEditorStore';
import type { VShape } from '@/types/visio';

const EMBEDDED_PANE_CLASS =
  '[&>div]:h-auto [&>div]:overflow-visible [&>div>.flex-1]:flex-none [&>div>.flex-1]:overflow-visible';

function findShapeRecursive(shapes: readonly VShape[], shapeId: number): VShape | undefined {
  for (const shape of shapes) {
    if (shape.id === shapeId) return shape;
    if (shape.shapes.length > 0) {
      const nested = findShapeRecursive(shape.shapes, shapeId);
      if (nested) return nested;
    }
  }
  return undefined;
}

export function ShapeDetailsPane() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);

  const [dataOpen, setDataOpen] = useState(false);
  const [sizeOpen, setSizeOpen] = useState(false);
  const [formatOpen, setFormatOpen] = useState(false);

  const selectionSummary = useMemo(() => {
    if (selectedShapeIds.length === 0) return 'No shape selected';
    if (selectedShapeIds.length > 1) return `${selectedShapeIds.length} shapes selected`;
    const page = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];
    const shape = page ? findShapeRecursive(page.shapes, selectedShapeIds[0]) : undefined;
    return shape?.name || '1 shape selected';
  }, [doc.pages, activePageId, selectedShapeIds]);

  return (
    <div className="h-full overflow-y-auto bg-[#FAF9F8] text-[11px]">
      <div className="flex h-7 items-center border-b border-[#D2D0CE] bg-[#EDEBE9] px-2.5 text-[11px] font-semibold text-[#323130]">
        <span className="truncate" title={selectionSummary}>
          {selectionSummary}
        </span>
      </div>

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
            <ShapeDataPane embedded />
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

      <section className="border-b border-[#D2D0CE]">
        <button
          type="button"
          onClick={() => setFormatOpen((v) => !v)}
          aria-expanded={formatOpen}
          className="flex h-7 w-full items-center gap-1.5 border-b border-[#E1DFDD] bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
        >
          {formatOpen ? (
            <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          ) : (
            <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
          )}
          <Paintbrush className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <span>Format</span>
        </button>
        {formatOpen && (
          <div className={EMBEDDED_PANE_CLASS}>
            <FormatShapePane embedded />
          </div>
        )}
      </section>
    </div>
  );
}
