import { useMemo } from 'react';
import { FileText, Info } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';

export function DetailsPane() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const updateDocumentMetadata = useEditorStore((s) => s.updateDocumentMetadata);

  const location = doc.metadata.category ?? '';
  const name = doc.metadata.title ?? '';
  const figure = doc.metadata.subject ?? '';

  const { pageNumber, pageCount, pageName } = useMemo(() => {
    const activePage = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];
    if (!activePage) {
      return { pageNumber: 1, pageCount: 1, pageName: '' };
    }
    const foregroundPages = doc.pages.filter((p) => !p.isBackground);
    if (!activePage.isBackground && foregroundPages.length > 0) {
      const idx = foregroundPages.indexOf(activePage);
      return {
        pageNumber: idx >= 0 ? idx + 1 : 1,
        pageCount: foregroundPages.length,
        pageName: activePage.name,
      };
    }
    const idx = doc.pages.indexOf(activePage);
    return {
      pageNumber: idx >= 0 ? idx + 1 : 1,
      pageCount: doc.pages.length || 1,
      pageName: activePage.name,
    };
  }, [doc.pages, activePageId]);

  const inputClass =
    'h-7 w-full rounded-[2px] border border-[#C8C6C4] bg-white px-2 text-[11px] text-[#201F1E] outline-none placeholder:text-[#A19F9D] focus:border-[#2B579A]';

  return (
    <div className="flex h-full flex-col text-[11px]">
      {/* Header */}
      <div className="flex shrink-0 items-center justify-between gap-1 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5">
        <div className="flex min-w-0 items-center gap-1 font-semibold text-[#323130]">
          <FileText className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <span className="truncate">Details</span>
        </div>
      </div>

      {/* Body */}
      <div className="flex-1 space-y-3 overflow-y-auto p-2.5">
        <div className="space-y-2.5 border border-[#D2D0CE] bg-white p-2.5">
          <div className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
            Sheet Info Fields
          </div>

          <div className="space-y-1">
            <label
              htmlFor="details-location"
              className="flex items-baseline justify-between gap-2 text-[#323130]"
            >
              <span className="font-semibold">Location</span>
              <span className="text-[10px] text-[#605E5C]">Document Category</span>
            </label>
            <input
              id="details-location"
              type="text"
              value={location}
              onChange={(e) => updateDocumentMetadata({ category: e.target.value })}
              placeholder="e.g. Site / Building / Room"
              className={inputClass}
            />
          </div>

          <div className="space-y-1">
            <label
              htmlFor="details-name"
              className="flex items-baseline justify-between gap-2 text-[#323130]"
            >
              <span className="font-semibold">Name</span>
              <span className="text-[10px] text-[#605E5C]">Document Title</span>
            </label>
            <input
              id="details-name"
              type="text"
              value={name}
              onChange={(e) => updateDocumentMetadata({ title: e.target.value })}
              placeholder="e.g. Main Audio Schematic"
              className={inputClass}
            />
          </div>

          <div className="space-y-1">
            <label
              htmlFor="details-figure"
              className="flex items-baseline justify-between gap-2 text-[#323130]"
            >
              <span className="font-semibold">Figure</span>
              <span className="text-[10px] text-[#605E5C]">Document Subject</span>
            </label>
            <input
              id="details-figure"
              type="text"
              value={figure}
              onChange={(e) => updateDocumentMetadata({ subject: e.target.value })}
              placeholder="e.g. Fig. 1.0"
              className={inputClass}
            />
          </div>
        </div>

        <div className="flex items-start gap-1.5 rounded-[2px] border border-[#D2D0CE] bg-[#F3F2F1] px-2.5 py-2 text-[10px] leading-relaxed text-[#605E5C]">
          <Info className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <div className="space-y-1">
            <p>
              Edits sync directly with Document Properties (
              <span className="font-medium text-[#323130]">File → Info</span>) and the{' '}
              <span className="font-medium text-[#323130]">Sheet Info</span> block (
              <code className="rounded bg-white px-0.5 font-mono text-[9.5px] text-[#2B579A]">
                CATEGORY()
              </code>
              ,{' '}
              <code className="rounded bg-white px-0.5 font-mono text-[9.5px] text-[#2B579A]">
                TITLE()
              </code>
              ,{' '}
              <code className="rounded bg-white px-0.5 font-mono text-[9.5px] text-[#2B579A]">
                SUBJECT()
              </code>
              ).
            </p>
            <p className="border-t border-[#E1DFDD] pt-1 font-mono text-[10px] font-medium text-[#323130]">
              SHEET {pageNumber} OF {pageCount}
              {pageName ? <span className="font-sans font-normal text-[#605E5C]"> — {pageName}</span> : null}
            </p>
          </div>
        </div>
      </div>
    </div>
  );
}
