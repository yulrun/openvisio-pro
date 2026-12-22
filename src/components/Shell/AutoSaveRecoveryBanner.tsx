import { useEffect, useState } from 'react';
import { Download, RotateCcw, Trash2, X } from 'lucide-react';
import { formatAutoSaveFileName } from '@/core/formats/autoSave';
import { useEditorStore } from '@/store/useEditorStore';
import {
  deleteAutoSaveSnapshot,
  listAutoSaveSnapshots,
  type AutoSaveSnapshotRecord,
} from '@/utils/autoSaveStorage';
import { clearActiveFileHandle, triggerFallbackDownload } from '@/utils/fileSystemAccess';

function formatSavedTime(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  return date.toLocaleString();
}

export function AutoSaveRecoveryBanner() {
  const openFileBytes = useEditorStore((s) => s.openFileBytes);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [snapshots, setSnapshots] = useState<AutoSaveSnapshotRecord[]>([]);
  const [selectedId, setSelectedId] = useState<string>('');
  const [dismissed, setDismissed] = useState(false);

  // Load startup recovery snapshots once so live autosaves during this session never pop up the banner.
  useEffect(() => {
    let cancelled = false;
    void listAutoSaveSnapshots().then((records) => {
      if (cancelled) return;
      setSnapshots(records);
      if (records.length > 0) {
        setSelectedId(records[0].id);
      }
    });
    return () => {
      cancelled = true;
    };
  }, []);

  if (dismissed || snapshots.length === 0) return null;

  const selected = snapshots.find((s) => s.id === selectedId) ?? snapshots[0];

  const handleRestore = async () => {
    clearActiveFileHandle();
    await openFileBytes(selected.bytes, selected.fileName);
    setStatusMessage(`Recovered "${selected.fileName}" from browser AutoSave.`);
    setDismissed(true);
  };

  const handleDownload = () => {
    const outName = formatAutoSaveFileName(selected.fileName, 'vsdx');
    triggerFallbackDownload(selected.bytes, outName, 'application/octet-stream');
    setStatusMessage(`Downloaded recovery copy "${outName}".`);
  };

  const handleDiscard = async () => {
    await deleteAutoSaveSnapshot(selected.id);
    const remaining = snapshots.filter((s) => s.id !== selected.id);
    setSnapshots(remaining);
    setSelectedId(remaining[0]?.id ?? '');
    setStatusMessage(`Discarded recovery snapshot for "${selected.fileName}".`);
  };

  return (
    <div
      role="status"
      className="no-print flex items-center justify-between gap-2 border-b border-[#F2C811] bg-[#FFF4CE] px-3 py-1 text-[11px] text-[#323130]"
    >
      <div className="flex min-w-0 items-center gap-2">
        <span className="shrink-0 font-semibold text-[#7A5D00]">Recovery available:</span>
        {snapshots.length > 1 ? (
          <select
            aria-label="Select recovery snapshot"
            value={selected.id}
            onChange={(e) => setSelectedId(e.target.value)}
            className="max-w-[260px] rounded border border-[#E0B700] bg-white px-1.5 py-0.5 text-[11px] text-[#323130] outline-none"
          >
            {snapshots.map((snap) => (
              <option key={snap.id} value={snap.id}>
                {snap.fileName} ({formatSavedTime(snap.savedAt)})
              </option>
            ))}
          </select>
        ) : (
          <span className="truncate">
            <strong className="font-semibold">{selected.fileName}</strong>{' '}
            <span className="text-[#605E5C]">({formatSavedTime(selected.savedAt)})</span>
          </span>
        )}
        {snapshots.length > 1 && (
          <span className="shrink-0 rounded bg-[#F2C811]/40 px-1.5 py-0.5 text-[10px] font-semibold text-[#7A5D00]">
            {snapshots.length} snapshots
          </span>
        )}
      </div>

      <div className="flex shrink-0 items-center gap-1.5">
        <button
          type="button"
          onClick={() => void handleRestore()}
          className="inline-flex items-center gap-1 rounded bg-[#2B579A] px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-[#1E447E]"
        >
          <RotateCcw className="h-3 w-3" />
          Restore
        </button>
        <button
          type="button"
          onClick={handleDownload}
          className="inline-flex items-center gap-1 rounded border border-[#C8A400] bg-white px-2 py-0.5 text-[11px] font-medium text-[#323130] hover:bg-[#FFF9E6]"
        >
          <Download className="h-3 w-3" />
          Download .vsdx
        </button>
        <button
          type="button"
          onClick={() => void handleDiscard()}
          className="inline-flex items-center gap-1 rounded border border-transparent px-1.5 py-0.5 text-[11px] font-medium text-[#A4262C] hover:border-[#D13438]/40 hover:bg-[#FDE7E9]"
        >
          <Trash2 className="h-3 w-3" />
          Discard
        </button>
        <button
          type="button"
          onClick={() => setDismissed(true)}
          title="Dismiss banner (snapshots remain in File → Save / Save As)"
          aria-label="Dismiss recovery banner"
          className="rounded p-0.5 text-[#605E5C] hover:bg-[#F2C811]/40 hover:text-[#201F1E]"
        >
          <X className="h-3.5 w-3.5" />
        </button>
      </div>
    </div>
  );
}
