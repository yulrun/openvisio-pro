import { Plus, X } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';

export function DocumentTabs() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  const openDocuments = useEditorStore((s) => s.openDocuments);
  const activeDocumentId = useEditorStore((s) => s.activeDocumentId);
  const doc = useEditorStore((s) => s.doc);
  const hasUnsavedChanges = useEditorStore((s) => s.hasUnsavedChanges);
  const switchDocument = useEditorStore((s) => s.switchDocument);
  const requestCloseDocument = useEditorStore((s) => s.requestCloseDocument);
  const newDocument = useEditorStore((s) => s.newDocument);

  if (!hasOpenDocument || openDocuments.length === 0) {
    return null;
  }

  return (
    <div
      role="tablist"
      aria-label="Open Documents"
      className="no-print flex h-[30px] shrink-0 items-end gap-0.5 overflow-x-auto overflow-y-hidden border-b border-[#D2D0CE] bg-[#E8E6E4] px-1 pt-[3px] select-none"
    >
      {openDocuments.map((session) => {
        const isActive = session.id === activeDocumentId;
        const sessionDoc = isActive ? doc : session.doc;
        const isDirty = isActive ? hasUnsavedChanges : session.hasUnsavedChanges;
        const fileName = sessionDoc.metadata.fileName;

        return (
          <div
            key={session.id}
            role="tab"
            tabIndex={0}
            aria-selected={isActive}
            title={`${fileName}${isDirty ? ' (unsaved changes)' : ''}`}
            onClick={() => {
              if (!isActive) switchDocument(session.id);
            }}
            onAuxClick={(e) => {
              if (e.button === 1) {
                e.preventDefault();
                requestCloseDocument(session.id);
              }
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                if (!isActive) switchDocument(session.id);
              }
            }}
            className={`group relative flex h-[26px] max-w-[210px] min-w-[110px] shrink-0 cursor-pointer items-center gap-1.5 rounded-t-[4px] border-x border-t px-2 text-[11px] transition-colors ${
              isActive
                ? 'z-10 border-[#D2D0CE] border-t-[#2B579A] bg-white font-semibold text-[#201F1E] shadow-[0_-1px_0_0_#2B579A_inset]'
                : 'border-transparent bg-[#DFDDDB]/80 text-[#605E5C] hover:border-[#D2D0CE] hover:bg-[#F3F2F1] hover:text-[#201F1E]'
            }`}
          >
            <img
              src="/assets/icons/icon-32.png"
              alt=""
              width={14}
              height={14}
              draggable={false}
              className="h-3.5 w-3.5 shrink-0 rounded-[2px] object-contain"
            />
            <span className="min-w-0 flex-1 truncate">
              {fileName}
              {isDirty ? ' *' : ''}
            </span>
            <button
              type="button"
              title={`Close ${fileName}`}
              aria-label={`Close ${fileName}`}
              onClick={(e) => {
                e.stopPropagation();
                requestCloseDocument(session.id);
              }}
              className={`flex h-4 w-4 shrink-0 items-center justify-center rounded-[2px] transition-colors ${
                isActive
                  ? 'text-[#605E5C] hover:bg-[#FDE7E9] hover:text-[#A4262C]'
                  : 'text-[#605E5C]/80 opacity-75 hover:bg-[#FDE7E9] hover:text-[#A4262C] group-hover:opacity-100'
              }`}
            >
              <X className="h-3 w-3" />
            </button>
          </div>
        );
      })}

      <button
        type="button"
        title="New Blank Sheet"
        aria-label="New Blank Sheet"
        onClick={() => newDocument('blank')}
        className="mb-0.5 ml-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-[3px] text-[#605E5C] transition-colors hover:bg-[#D2D0CE]/70 hover:text-[#201F1E]"
      >
        <Plus className="h-3.5 w-3.5" />
      </button>
    </div>
  );
}
