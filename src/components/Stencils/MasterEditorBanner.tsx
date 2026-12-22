import { Check, Pencil, X } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';

export function MasterEditorBanner() {
  const editingMaster = useEditorStore((s) => s.editingMaster);
  const stencils = useEditorStore((s) => s.stencils);
  const docMasters = useEditorStore((s) => s.doc.masters);
  const finishEditMaster = useEditorStore((s) => s.finishEditMaster);

  if (!editingMaster) {
    return null;
  }

  const stencil = stencils.find((s) => s.id === editingMaster.stencilId);
  const master =
    stencil?.masters.find((m) => m.id === editingMaster.masterId) ??
    docMasters[editingMaster.masterId];

  const masterName = master?.name ?? `Master #${editingMaster.masterId}`;
  const stencilTitle = stencil?.title ?? 'Document Stencil';

  return (
    <div
      role="region"
      aria-label="Master Shape Editor"
      className="no-print flex h-8 shrink-0 items-center justify-between border-b border-[#D9A300] border-l-[3px] border-l-[#2B579A] bg-[#FFF4CE] px-3 text-[11px] text-[#323130]"
    >
      <div className="flex min-w-0 items-center gap-2">
        <Pencil className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
        <span className="truncate font-semibold">
          Editing Master Shape: {masterName} ({stencilTitle})
        </span>
      </div>

      <div className="flex shrink-0 items-center gap-1.5">
        <button
          type="button"
          onClick={() => finishEditMaster(true)}
          className="flex h-[22px] items-center gap-1 rounded-[2px] bg-[#2B579A] px-2.5 text-[11px] font-medium text-white hover:bg-[#1E447E] focus:outline-none focus:ring-1 focus:ring-[#2B579A]"
        >
          <Check className="h-3 w-3" />
          Save Master
        </button>
        <button
          type="button"
          onClick={() => finishEditMaster(false)}
          className="flex h-[22px] items-center gap-1 rounded-[2px] border border-[#C8C6C4] bg-white px-2 text-[11px] font-medium text-[#323130] hover:bg-[#F3F2F1] focus:outline-none focus:ring-1 focus:ring-[#2B579A]"
        >
          <X className="h-3 w-3" />
          Cancel
        </button>
      </div>
    </div>
  );
}
