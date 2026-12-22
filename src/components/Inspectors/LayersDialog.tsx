import { useEffect, useMemo, useState } from 'react';
import { Layers, Plus, Trash2, X } from 'lucide-react';
import { useEditorStore } from '@/store/useEditorStore';
import type { VRow, VShape } from '@/types/visio';

const DEFAULT_LAYER_COLORS: readonly string[] = [
  '#2B579A',
  '#107C10',
  '#D13438',
  '#B45309',
  '#0F766E',
  '#6B21A8',
  '#475569',
];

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

function getBoolCell(row: VRow, key: string, fallback = false): boolean {
  const cell = row.cells[key];
  if (!cell) return fallback;
  const num = typeof cell.numericValue === 'number' ? cell.numericValue : Number(cell.value);
  if (Number.isFinite(num)) return num !== 0;
  return cell.value.trim().toLowerCase() === 'true';
}

function getColorHex(row: VRow, colors: Record<number, string>): string {
  const raw = row.cells.Color?.value?.trim() ?? '';
  if (/^#[0-9a-fA-F]{6}$/.test(raw)) return raw;
  const idx = Number(raw);
  if (Number.isInteger(idx) && colors[idx]) return colors[idx];
  return '#2B579A';
}

function getTransparencyPct(row: VRow): number {
  const cell = row.cells.ColorTrans;
  if (!cell) return 0;
  const num = typeof cell.numericValue === 'number' ? cell.numericValue : Number(cell.value);
  if (!Number.isFinite(num)) return 0;
  // Support either 0..1 fraction or 0..100 integer stored value
  const pct = num > 1 ? num : num * 100;
  return Math.max(0, Math.min(100, Math.round(pct)));
}

function parseLayerMemberIndices(shape: VShape | undefined): number[] {
  const raw = shape?.sheet.cells.LayerMember?.value?.trim() ?? '';
  if (!raw) return [];
  return raw
    .split(';')
    .map((p) => Number(p.trim()))
    .filter((n) => Number.isInteger(n) && n >= 0);
}

export function LayersDialog() {
  const showLayersDialog = useEditorStore((s) => s.showLayersDialog);
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const addLayer = useEditorStore((s) => s.addLayer);
  const updateLayer = useEditorStore((s) => s.updateLayer);
  const deleteLayer = useEditorStore((s) => s.deleteLayer);
  const assignSelectedToLayers = useEditorStore((s) => s.assignSelectedToLayers);

  const [newName, setNewName] = useState('');
  const [newColor, setNewColor] = useState('#2B579A');
  const [showNewRow, setShowNewRow] = useState(false);

  useEffect(() => {
    if (!showLayersDialog) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setDialogOpen('layers', false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [showLayersDialog, setDialogOpen]);

  const page = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );

  const layers = page?.sheet.sections.Layer?.rows ?? [];

  const firstSelectedShape = useMemo(
    () =>
      page && selectedShapeIds[0] !== undefined
        ? findShapeRecursive(page.shapes, selectedShapeIds[0])
        : undefined,
    [page, selectedShapeIds],
  );

  const selectedLayerIndices = useMemo(
    () => parseLayerMemberIndices(firstSelectedShape),
    [firstSelectedShape],
  );

  if (!showLayersDialog) {
    return null;
  }

  const handleCreateLayer = () => {
    const clean = newName.trim();
    if (!clean) return;
    addLayer(clean, newColor);
    setNewName('');
    setNewColor(DEFAULT_LAYER_COLORS[(layers.length + 1) % DEFAULT_LAYER_COLORS.length]);
    setShowNewRow(false);
  };

  const handleToggleShapeLayer = (layerIdx: number, checked: boolean) => {
    const next = checked
      ? Array.from(new Set([...selectedLayerIndices, layerIdx]))
      : selectedLayerIndices.filter((i) => i !== layerIdx);
    assignSelectedToLayers(next);
  };

  const close = () => setDialogOpen('layers', false);

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Layer Properties"
      onClick={(e) => {
        if (e.target === e.currentTarget) close();
      }}
    >
      <div className="flex max-h-[85vh] w-full max-w-[780px] flex-col border border-[#8A8886] bg-[#FAF9F8] shadow-xl">
        {/* Title Bar */}
        <div className="flex h-8 shrink-0 items-center justify-between bg-[#2B579A] px-3 text-white">
          <div className="flex items-center gap-1.5 text-[12px] font-semibold">
            <Layers className="h-3.5 w-3.5" />
            Layer Properties — {page?.name ?? 'Page-1'}
          </div>
          <button
            type="button"
            onClick={close}
            className="rounded p-0.5 hover:bg-[#1E447E]"
            aria-label="Close Layer Properties"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>

        {/* Toolbar */}
        <div className="flex shrink-0 items-center justify-between gap-2 border-b border-[#D2D0CE] bg-[#F3F2F1] px-3 py-1.5 text-[11px]">
          <div className="text-[#605E5C]">
            {layers.length} layer(s) on active page
          </div>
          <button
            type="button"
            onClick={() => {
              setNewColor(DEFAULT_LAYER_COLORS[layers.length % DEFAULT_LAYER_COLORS.length]);
              setShowNewRow((v) => !v);
            }}
            className="flex h-6 items-center gap-1 rounded-[2px] border border-[#2B579A] bg-[#2B579A] px-2.5 text-[11px] font-medium text-white hover:bg-[#1E447E]"
          >
            <Plus className="h-3 w-3" />
            New Layer...
          </button>
        </div>

        {/* New Layer Inline Bar */}
        {showNewRow && (
          <div className="flex shrink-0 items-center gap-2 border-b border-[#C7E0F4] bg-[#E1ECFA] px-3 py-2 text-[11px]">
            <label className="font-medium text-[#1E447E]" htmlFor="new-layer-name">
              Name:
            </label>
            <input
              id="new-layer-name"
              type="text"
              value={newName}
              onChange={(e) => setNewName(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleCreateLayer();
              }}
              placeholder="e.g. Annotations, Wiring, Walls"
              className="h-6 flex-1 rounded-[2px] border border-[#2B579A] bg-white px-2 text-[11px] outline-none"
              autoFocus
            />
            <label className="font-medium text-[#1E447E]" htmlFor="new-layer-color">
              Color:
            </label>
            <input
              id="new-layer-color"
              type="color"
              value={newColor}
              onChange={(e) => setNewColor(e.target.value.toUpperCase())}
              className="h-6 w-8 cursor-pointer rounded-[2px] border border-[#C8C6C4] bg-white p-0.5"
            />
            <button
              type="button"
              onClick={handleCreateLayer}
              disabled={!newName.trim()}
              className="h-6 rounded-[2px] bg-[#2B579A] px-2.5 font-medium text-white hover:bg-[#1E447E] disabled:opacity-50"
            >
              Add
            </button>
            <button
              type="button"
              onClick={() => setShowNewRow(false)}
              className="h-6 rounded-[2px] border border-[#8A8886] bg-white px-2 text-[#201F1E] hover:bg-[#EDEBE9]"
            >
              Cancel
            </button>
          </div>
        )}

        {/* Body */}
        <div className="flex-1 space-y-3 overflow-auto p-3">
          <div className="overflow-x-auto border border-[#D2D0CE] bg-white">
            <table className="w-full min-w-[680px] border-collapse text-[11px]">
              <thead className="bg-[#F3F2F1] text-[#323130]">
                <tr>
                  <th className="w-8 border-b border-r border-[#D2D0CE] px-1.5 py-1.5 text-center font-semibold">
                    #
                  </th>
                  <th className="border-b border-r border-[#D2D0CE] px-2 py-1.5 text-left font-semibold">
                    Name
                  </th>
                  <th className="w-12 border-b border-r border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Visible
                  </th>
                  <th className="w-11 border-b border-r border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Print
                  </th>
                  <th className="w-11 border-b border-r border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Active
                  </th>
                  <th className="w-10 border-b border-r border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Lock
                  </th>
                  <th className="w-10 border-b border-r border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Snap
                  </th>
                  <th className="w-10 border-b border-r border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Glue
                  </th>
                  <th className="w-20 border-b border-r border-[#D2D0CE] px-1.5 py-1.5 text-center font-semibold">
                    Color
                  </th>
                  <th className="w-24 border-b border-r border-[#D2D0CE] px-1.5 py-1.5 text-center font-semibold">
                    Transp. %
                  </th>
                  <th className="w-10 border-b border-[#D2D0CE] px-1 py-1.5 text-center font-semibold">
                    Del
                  </th>
                </tr>
              </thead>
              <tbody>
                {layers.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="px-3 py-5 text-center text-[#605E5C]">
                      No layers defined. Click <strong>New Layer...</strong> to create one.
                    </td>
                  </tr>
                ) : (
                  layers.map((row, arrIdx) => {
                    const idx = row.index ?? arrIdx;
                    const layerName = row.cells.Name?.value ?? row.name ?? `Layer ${idx}`;
                    const colorHex = getColorHex(row, doc.colors);
                    const transPct = getTransparencyPct(row);
                    const visible = getBoolCell(row, 'Visible', true);
                    const print = getBoolCell(row, 'Print', true);
                    const active = getBoolCell(row, 'Active', false);
                    const lock = getBoolCell(row, 'Lock', false);
                    const snap = getBoolCell(row, 'Snap', true);
                    const glue = getBoolCell(row, 'Glue', true);

                    return (
                      <tr key={idx} className="hover:bg-[#FAF9F8]">
                        <td className="border-b border-r border-[#EDEBE9] px-1.5 py-1 text-center font-mono text-[10px] text-[#605E5C]">
                          {idx}
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] px-1.5 py-1">
                          <input
                            type="text"
                            value={layerName}
                            onChange={(e) => updateLayer(idx, { Name: e.target.value })}
                            className="h-5 w-full rounded-[2px] border border-transparent bg-transparent px-1 text-[11px] outline-none hover:border-[#C8C6C4] focus:border-[#2B579A] focus:bg-white"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] text-center">
                          <input
                            type="checkbox"
                            checked={visible}
                            onChange={(e) => updateLayer(idx, { Visible: e.target.checked ? '1' : '0' })}
                            className="h-3.5 w-3.5 accent-[#2B579A]"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] text-center">
                          <input
                            type="checkbox"
                            checked={print}
                            onChange={(e) => updateLayer(idx, { Print: e.target.checked ? '1' : '0' })}
                            className="h-3.5 w-3.5 accent-[#2B579A]"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] text-center">
                          <input
                            type="checkbox"
                            checked={active}
                            onChange={(e) => updateLayer(idx, { Active: e.target.checked ? '1' : '0' })}
                            className="h-3.5 w-3.5 accent-[#2B579A]"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] text-center">
                          <input
                            type="checkbox"
                            checked={lock}
                            onChange={(e) => updateLayer(idx, { Lock: e.target.checked ? '1' : '0' })}
                            className="h-3.5 w-3.5 accent-[#2B579A]"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] text-center">
                          <input
                            type="checkbox"
                            checked={snap}
                            onChange={(e) => updateLayer(idx, { Snap: e.target.checked ? '1' : '0' })}
                            className="h-3.5 w-3.5 accent-[#2B579A]"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] text-center">
                          <input
                            type="checkbox"
                            checked={glue}
                            onChange={(e) => updateLayer(idx, { Glue: e.target.checked ? '1' : '0' })}
                            className="h-3.5 w-3.5 accent-[#2B579A]"
                          />
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] px-1.5 py-1 text-center">
                          <label className="inline-flex cursor-pointer items-center gap-1">
                            <input
                              type="color"
                              value={colorHex}
                              onChange={(e) =>
                                updateLayer(idx, { Color: e.target.value.toUpperCase() })
                              }
                              className="h-4 w-6 cursor-pointer rounded-[2px] border border-[#C8C6C4] bg-white p-0"
                            />
                            <span className="font-mono text-[9px] text-[#605E5C]">{colorHex}</span>
                          </label>
                        </td>
                        <td className="border-b border-r border-[#EDEBE9] px-1.5 py-1">
                          <div className="flex items-center gap-1">
                            <input
                              type="number"
                              min={0}
                              max={100}
                              value={transPct}
                              onChange={(e) => {
                                const pct = Math.max(0, Math.min(100, Number(e.target.value)));
                                if (!Number.isFinite(pct)) return;
                                updateLayer(idx, { ColorTrans: String(pct / 100) });
                              }}
                              className="h-5 w-12 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-right font-mono text-[10px] outline-none focus:border-[#2B579A]"
                            />
                            <span className="text-[10px] text-[#605E5C]">%</span>
                          </div>
                        </td>
                        <td className="border-b border-[#EDEBE9] text-center">
                          <button
                            type="button"
                            onClick={() => deleteLayer(idx)}
                            className="rounded p-0.5 text-[#A4262C] hover:bg-[#FDE7E9]"
                            title={`Delete layer "${layerName}"`}
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {/* Assign Selected Shapes */}
          <div className="space-y-2 border border-[#D2D0CE] bg-white p-2.5 text-[11px]">
            <div className="flex items-center justify-between">
              <span className="font-semibold text-[#323130]">Assign Selected Shapes</span>
              <span className="text-[10px] text-[#605E5C]">
                {selectedShapeIds.length === 0
                  ? 'No shapes selected'
                  : `${selectedShapeIds.length} shape(s) selected`}
              </span>
            </div>

            {selectedShapeIds.length === 0 ? (
              <p className="text-[10px] text-[#8A8886]">
                Select one or more shapes on the canvas to assign layer membership.
              </p>
            ) : layers.length === 0 ? (
              <p className="text-[10px] text-[#8A8886]">
                Create at least one layer above to assign the selected shape(s).
              </p>
            ) : (
              <div className="flex flex-wrap gap-2">
                {layers.map((row, arrIdx) => {
                  const idx = row.index ?? arrIdx;
                  const layerName = row.cells.Name?.value ?? row.name ?? `Layer ${idx}`;
                  const checked = selectedLayerIndices.includes(idx);
                  return (
                    <label
                      key={idx}
                      className={`flex cursor-pointer items-center gap-1.5 rounded-[2px] border px-2 py-1 ${
                        checked
                          ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                          : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={(e) => handleToggleShapeLayer(idx, e.target.checked)}
                        className="h-3.5 w-3.5 accent-[#2B579A]"
                      />
                      <span>{layerName}</span>
                    </label>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="flex shrink-0 items-center justify-end gap-2 border-t border-[#D2D0CE] bg-[#F3F2F1] px-3 py-2">
          <button
            type="button"
            onClick={close}
            className="h-6 rounded-[2px] bg-[#2B579A] px-4 text-[11px] font-medium text-white hover:bg-[#1E447E]"
          >
            OK
          </button>
          <button
            type="button"
            onClick={close}
            className="h-6 rounded-[2px] border border-[#8A8886] bg-white px-3 text-[11px] text-[#201F1E] hover:bg-[#EDEBE9]"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
}
