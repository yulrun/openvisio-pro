import { useEffect, useState } from 'react';
import { Lock, Magnet, Ruler, X } from 'lucide-react';
import {
  computePrintTiles,
  PAPER_SIZES,
  resolvePaperKindForSize,
  type PaperSizeId,
} from '@/core/formats/print/tiling';
import { useEditorStore } from '@/store/useEditorStore';
import type { VShape } from '@/types/visio';

const DRAWING_SCALE_PRESETS: Array<{
  id: string;
  label: string;
  pageScale: number;
  drawingScale: number;
  drawingUnit: string;
}> = [
  { id: '1:1', label: '1:1 (No scale)', pageScale: 1, drawingScale: 1, drawingUnit: 'in' },
  { id: '1:2', label: '1:2 (Half size)', pageScale: 0.5, drawingScale: 1, drawingUnit: 'in' },
  { id: '1/4in=1ft', label: '1/4" = 1\' (Architectural)', pageScale: 0.25, drawingScale: 12, drawingUnit: 'in' },
  { id: '1in=10ft', label: '1" = 10\' (Site plan)', pageScale: 1, drawingScale: 120, drawingUnit: 'in' },
  { id: '1:50', label: '1:50 (Metric / Eng)', pageScale: 1, drawingScale: 50, drawingUnit: 'in' },
  { id: '1:100', label: '1:100 (Campus)', pageScale: 1, drawingScale: 100, drawingUnit: 'in' },
];

const PAPER_ID_BY_KIND: Record<number, PaperSizeId> = {
  1: 'letter',
  3: 'tabloid',
  4: 'tabloid',
  5: 'legal',
  8: 'a3',
  9: 'a4',
  25: 'archD',
  26: 'archE',
  66: 'archD',
  67: 'archE',
};

const PROTECTION_LOCKS: Array<{ key: string; label: string; desc: string }> = [
  { key: 'LockWidth', label: 'Width', desc: 'Prevent horizontal resizing' },
  { key: 'LockHeight', label: 'Height', desc: 'Prevent vertical resizing' },
  { key: 'LockMoveX', label: 'X position', desc: 'Prevent horizontal dragging' },
  { key: 'LockMoveY', label: 'Y position', desc: 'Prevent vertical dragging' },
  { key: 'LockAspect', label: 'Aspect ratio', desc: 'Keep width/height proportional' },
  { key: 'LockDelete', label: 'Deletion', desc: 'Prevent deleting this shape' },
  { key: 'LockRotate', label: 'Rotation', desc: 'Prevent changing angle' },
  { key: 'LockTextEdit', label: 'Text', desc: 'Prevent editing shape label' },
  { key: 'LockFormat', label: 'Format', desc: 'Protect line/fill formatting' },
  { key: 'LockBegin', label: 'Begin point', desc: 'Lock connector start handle' },
  { key: 'LockEnd', label: 'End point', desc: 'Lock connector end handle' },
  { key: 'LockSelect', label: 'Selection', desc: 'Prevent selecting on canvas' },
];

function findShapeRecursive(shapes: readonly VShape[], id: number): VShape | undefined {
  for (const s of shapes) {
    if (s.id === id) return s;
    if (s.shapes.length > 0) {
      const found = findShapeRecursive(s.shapes, id);
      if (found) return found;
    }
  }
  return undefined;
}

function readNum(raw: number | undefined, valueStr: string | undefined, fallback: number): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  const parsed = Number(valueStr);
  return Number.isFinite(parsed) ? parsed : fallback;
}

export function VisioDialogs() {
  return (
    <>
      <PageSetupDialog />
      <ProtectionDialog />
      <VisualAidsDialog />
    </>
  );
}

export function PageSetupDialog() {
  const open = useEditorStore((s) => s.showPageSetupDialog);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const updatePageCell = useEditorStore((s) => s.updatePageCell);
  const setPageBackground = useEditorStore((s) => s.setPageBackground);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const page = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];
  const backgroundPages = doc.pages.filter((p) => p.isBackground && p.id !== page?.id);

  const [paperSize, setPaperSize] = useState<PaperSizeId>('letter');
  const [orientation, setOrientation] = useState<'portrait' | 'landscape'>('portrait');
  const [pageW, setPageW] = useState('8.5');
  const [pageH, setPageH] = useState('11');
  const [scalePreset, setScalePreset] = useState('1:1');
  const [marginL, setMarginL] = useState('0.25');
  const [marginR, setMarginR] = useState('0.25');
  const [marginT, setMarginT] = useState('0.25');
  const [marginB, setMarginB] = useState('0.25');
  const [fitToPages, setFitToPages] = useState(false);
  const [fitAcross, setFitAcross] = useState('1');
  const [fitDown, setFitDown] = useState('1');
  const [backPageId, setBackPageId] = useState<string>('');
  const [autoSize, setAutoSize] = useState(false);

  useEffect(() => {
    if (!open || !page) return;
    const cells = page.sheet.cells;
    const w = readNum(cells.PageWidth?.numericValue, cells.PageWidth?.value, 8.5);
    const h = readNum(cells.PageHeight?.numericValue, cells.PageHeight?.value, 11);
    const kindVal = Math.round(readNum(cells.PaperKind?.numericValue, cells.PaperKind?.value, 1));
    const orientVal = Math.round(
      readNum(
        cells.PrintPageOrientation?.numericValue,
        cells.PrintPageOrientation?.value,
        kindVal === 4 || w > h ? 2 : 1,
      ),
    );
    setPaperSize(PAPER_ID_BY_KIND[kindVal] ?? 'letter');
    setOrientation(kindVal === 4 || orientVal === 2 ? 'landscape' : 'portrait');
    setPageW(String(Number(w.toFixed(3))));
    setPageH(String(Number(h.toFixed(3))));

    const ps = readNum(cells.PageScale?.numericValue, cells.PageScale?.value, 1);
    const ds = readNum(cells.DrawingScale?.numericValue, cells.DrawingScale?.value, 1);
    const matched = DRAWING_SCALE_PRESETS.find(
      (p) => Math.abs(p.pageScale - ps) < 1e-4 && Math.abs(p.drawingScale - ds) < 1e-2,
    );
    setScalePreset(matched?.id ?? '1:1');

    setMarginL(String(readNum(cells.PageLeftMargin?.numericValue, cells.PageLeftMargin?.value, 0.25)));
    setMarginR(String(readNum(cells.PageRightMargin?.numericValue, cells.PageRightMargin?.value, 0.25)));
    setMarginT(String(readNum(cells.PageTopMargin?.numericValue, cells.PageTopMargin?.value, 0.25)));
    setMarginB(String(readNum(cells.PageBottomMargin?.numericValue, cells.PageBottomMargin?.value, 0.25)));

    setFitToPages(readNum(cells.PrintFitOnPages?.numericValue, cells.PrintFitOnPages?.value, 0) !== 0);
    setFitAcross(String(Math.max(1, Math.round(readNum(cells.PrintPagesAcross?.numericValue, cells.PrintPagesAcross?.value, 1)))));
    setFitDown(String(Math.max(1, Math.round(readNum(cells.PrintPagesDown?.numericValue, cells.PrintPagesDown?.value, 1)))));
    setBackPageId(page.backPageId !== undefined ? String(page.backPageId) : '');
    setAutoSize(readNum(cells.DrawingResizeType?.numericValue, cells.DrawingResizeType?.value, 2) === 1);
  }, [open, page]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setDialogOpen('pageSetup', false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, setDialogOpen]);

  if (!open || !page) return null;

  const handlePaperChange = (id: PaperSizeId) => {
    setPaperSize(id);
    const spec = PAPER_SIZES[id];
    if (orientation === 'landscape') {
      setPageW(String(Math.max(spec.widthIn, spec.heightIn)));
      setPageH(String(Math.min(spec.widthIn, spec.heightIn)));
    } else {
      setPageW(String(Math.min(spec.widthIn, spec.heightIn)));
      setPageH(String(Math.max(spec.widthIn, spec.heightIn)));
    }
  };

  const handleOrientationChange = (next: 'portrait' | 'landscape') => {
    if (next === orientation) return;
    setOrientation(next);
    setPageW(pageH);
    setPageH(pageW);
  };

  const parsedW = Math.max(0.5, Number(pageW) || 8.5);
  const parsedH = Math.max(0.5, Number(pageH) || 11);
  const previewPlan = computePrintTiles(
    {
      ...page,
      sheet: {
        ...page.sheet,
        cells: {
          ...page.sheet.cells,
          PageWidth: { name: 'PageWidth', value: String(parsedW), numericValue: parsedW },
          PageHeight: { name: 'PageHeight', value: String(parsedH), numericValue: parsedH },
        },
      },
    },
    {
      paperSize,
      orientation,
      marginLeftIn: Math.max(0, Number(marginL) || 0),
      marginRightIn: Math.max(0, Number(marginR) || 0),
      marginTopIn: Math.max(0, Number(marginT) || 0),
      marginBottomIn: Math.max(0, Number(marginB) || 0),
      fitToPages,
      fitAcross: Math.max(1, Number(fitAcross) || 1),
      fitDown: Math.max(1, Number(fitDown) || 1),
    },
  );

  const handleApply = () => {
    const preset = DRAWING_SCALE_PRESETS.find((p) => p.id === scalePreset) ?? DRAWING_SCALE_PRESETS[0];
    const paperKind = resolvePaperKindForSize(paperSize, orientation);
    const resizeTypeVal = autoSize ? '1' : '2';
    updatePageCell(page.id, 'PageWidth', String(parsedW), `${parsedW} in`);
    updatePageCell(page.id, 'PageHeight', String(parsedH), `${parsedH} in`);
    updatePageCell(page.id, 'PaperKind', String(paperKind), String(paperKind));
    updatePageCell(page.id, 'PrintPageOrientation', orientation === 'landscape' ? '2' : '1', orientation === 'landscape' ? '2' : '1');
    updatePageCell(page.id, 'DrawingSizeType', '2', '2');
    updatePageCell(page.id, 'DrawingResizeType', resizeTypeVal, resizeTypeVal);
    updatePageCell(page.id, 'PageScale', String(preset.pageScale), `${preset.pageScale} in`);
    updatePageCell(page.id, 'DrawingScale', String(preset.drawingScale), `${preset.drawingScale} ${preset.drawingUnit}`);
    updatePageCell(page.id, 'PageLeftMargin', String(Math.max(0, Number(marginL) || 0)), `${Math.max(0, Number(marginL) || 0)} in`);
    updatePageCell(page.id, 'PageRightMargin', String(Math.max(0, Number(marginR) || 0)), `${Math.max(0, Number(marginR) || 0)} in`);
    updatePageCell(page.id, 'PageTopMargin', String(Math.max(0, Number(marginT) || 0)), `${Math.max(0, Number(marginT) || 0)} in`);
    updatePageCell(page.id, 'PageBottomMargin', String(Math.max(0, Number(marginB) || 0)), `${Math.max(0, Number(marginB) || 0)} in`);
    updatePageCell(page.id, 'PrintFitOnPages', fitToPages ? '1' : '0', fitToPages ? '1' : '0');
    updatePageCell(page.id, 'PrintPagesAcross', String(Math.max(1, Math.round(Number(fitAcross) || 1))));
    updatePageCell(page.id, 'PrintPagesDown', String(Math.max(1, Math.round(Number(fitDown) || 1))));
    setPageBackground(page.id, backPageId === '' ? undefined : Number(backPageId));
    setStatusMessage(`Updated Page Setup for "${page.name}".`);
    setDialogOpen('pageSetup', false);
  };

  return (
    <DialogShell
      title={`Page Setup — ${page.name}`}
      icon={<Ruler className="h-4 w-4 text-[#2B579A]" />}
      onClose={() => setDialogOpen('pageSetup', false)}
      onSubmit={handleApply}
      submitLabel="OK"
      widthClass="w-[460px]"
    >
      <div className="space-y-3 text-[11px]">
        {/* Paper Size & Orientation */}
        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="mb-1 block font-semibold text-[#323130]">Paper size</label>
            <select
              value={paperSize}
              onChange={(e) => handlePaperChange(e.target.value as PaperSizeId)}
              className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] outline-none focus:border-[#2B579A]"
            >
              {(Object.keys(PAPER_SIZES) as PaperSizeId[]).map((id) => {
                const spec = PAPER_SIZES[id];
                return (
                  <option key={id} value={id}>
                    {spec.name} ({spec.widthIn}" × {spec.heightIn}")
                  </option>
                );
              })}
            </select>
          </div>
          <div>
            <label className="mb-1 block font-semibold text-[#323130]">Orientation</label>
            <div className="flex gap-1.5">
              <button
                type="button"
                onClick={() => handleOrientationChange('portrait')}
                className={`flex-1 rounded border py-1 text-[11px] ${
                  orientation === 'portrait'
                    ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                    : 'border-[#C8C6C4] bg-white hover:bg-[#F3F2F1]'
                }`}
              >
                Portrait
              </button>
              <button
                type="button"
                onClick={() => handleOrientationChange('landscape')}
                className={`flex-1 rounded border py-1 text-[11px] ${
                  orientation === 'landscape'
                    ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#2B579A]'
                    : 'border-[#C8C6C4] bg-white hover:bg-[#F3F2F1]'
                }`}
              >
                Landscape
              </button>
            </div>
          </div>
        </div>

        {/* Custom Dimensions */}
        <div className="grid grid-cols-2 gap-3">
          <NumberField label="Page Width (in)" value={pageW} onChange={setPageW} step="0.25" min="0.5" />
          <NumberField label="Page Height (in)" value={pageH} onChange={setPageH} step="0.25" min="0.5" />
        </div>

        {/* Drawing Scale */}
        <div>
          <label className="mb-1 block font-semibold text-[#323130]">Drawing scale</label>
          <select
            value={scalePreset}
            onChange={(e) => setScalePreset(e.target.value)}
            className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] outline-none focus:border-[#2B579A]"
          >
            {DRAWING_SCALE_PRESETS.map((preset) => (
              <option key={preset.id} value={preset.id}>
                {preset.label}
              </option>
            ))}
          </select>
        </div>

        {/* Auto-Size */}
        <CheckRow
          label="Auto-Size (automatically expand page when shapes approach edges)"
          checked={autoSize}
          onChange={setAutoSize}
        />

        {/* Margins */}
        <fieldset className="rounded border border-[#D2D0CE] px-3 py-2">
          <legend className="px-1 text-[10px] font-semibold text-[#605E5C]">Print Margins (in)</legend>
          <div className="grid grid-cols-4 gap-2">
            <NumberField label="Left" value={marginL} onChange={setMarginL} step="0.05" min="0" />
            <NumberField label="Right" value={marginR} onChange={setMarginR} step="0.05" min="0" />
            <NumberField label="Top" value={marginT} onChange={setMarginT} step="0.05" min="0" />
            <NumberField label="Bottom" value={marginB} onChange={setMarginB} step="0.05" min="0" />
          </div>
        </fieldset>

        {/* Fit to Pages */}
        <fieldset className="rounded border border-[#D2D0CE] px-3 py-2">
          <legend className="px-1 text-[10px] font-semibold text-[#605E5C]">Print Tiling</legend>
          <div className="flex items-center justify-between gap-3">
            <label className="flex items-center gap-1.5 text-[#323130]">
              <input
                type="checkbox"
                checked={fitToPages}
                onChange={(e) => setFitToPages(e.target.checked)}
                className="accent-[#2B579A]"
              />
              Fit to sheets:
            </label>
            <div className="flex items-center gap-1.5">
              <input
                type="number"
                min={1}
                max={20}
                disabled={!fitToPages}
                value={fitAcross}
                onChange={(e) => setFitAcross(e.target.value)}
                className="w-12 rounded border border-[#C8C6C4] px-1.5 py-0.5 text-[11px] disabled:bg-[#F3F2F1] disabled:text-[#A19F9D]"
              />
              <span className="text-[#605E5C]">×</span>
              <input
                type="number"
                min={1}
                max={20}
                disabled={!fitToPages}
                value={fitDown}
                onChange={(e) => setFitDown(e.target.value)}
                className="w-12 rounded border border-[#C8C6C4] px-1.5 py-0.5 text-[11px] disabled:bg-[#F3F2F1] disabled:text-[#A19F9D]"
              />
              <span className="text-[10px] text-[#605E5C]">
                ({previewPlan.cols}×{previewPlan.rows} = {previewPlan.tiles.length} sheet
                {previewPlan.tiles.length === 1 ? '' : 's'})
              </span>
            </div>
          </div>
        </fieldset>

        {/* Background Page */}
        <div>
          <label className="mb-1 block font-semibold text-[#323130]">Background page</label>
          <select
            value={backPageId}
            onChange={(e) => setBackPageId(e.target.value)}
            className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] outline-none focus:border-[#2B579A]"
          >
            <option value="">None</option>
            {backgroundPages.map((bp) => (
              <option key={bp.id} value={String(bp.id)}>
                {bp.name}
              </option>
            ))}
          </select>
        </div>
      </div>
    </DialogShell>
  );
}

export function ProtectionDialog() {
  const open = useEditorStore((s) => s.showProtectionDialog);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const updateShapeCell = useEditorStore((s) => s.updateShapeCell);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const page = doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0];
  const shape = selectedShapeIds.length > 0 && page ? findShapeRecursive(page.shapes, selectedShapeIds[0]) : undefined;

  const [locks, setLocks] = useState<Record<string, boolean>>({});

  useEffect(() => {
    if (!open || !shape) return;
    const next: Record<string, boolean> = {};
    for (const item of PROTECTION_LOCKS) {
      const cell = shape.sheet.cells[item.key];
      const numeric = cell?.numericValue ?? Number(cell?.value ?? 0);
      next[item.key] = Number.isFinite(numeric) && numeric !== 0;
    }
    setLocks(next);
  }, [open, shape]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setDialogOpen('protection', false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, setDialogOpen]);

  if (!open) return null;

  const handleApply = () => {
    if (!shape) {
      setDialogOpen('protection', false);
      return;
    }
    for (const item of PROTECTION_LOCKS) {
      const checked = Boolean(locks[item.key]);
      updateShapeCell(shape.id, item.key, checked ? '1' : '0', {
        unit: 'BOOL',
        formula: checked ? '1' : '0',
      });
    }
    setStatusMessage(`Updated protection locks for "${shape.name}".`);
    setDialogOpen('protection', false);
  };

  const setAll = (val: boolean) => {
    const next: Record<string, boolean> = {};
    for (const item of PROTECTION_LOCKS) {
      next[item.key] = val;
    }
    setLocks(next);
  };

  return (
    <DialogShell
      title={shape ? `Protection — ${shape.name}` : 'Protection'}
      icon={<Lock className="h-4 w-4 text-[#2B579A]" />}
      onClose={() => setDialogOpen('protection', false)}
      onSubmit={handleApply}
      submitLabel="OK"
      widthClass="w-[420px]"
    >
      {!shape ? (
        <p className="py-4 text-[12px] text-[#605E5C]">
          Select a shape on the canvas first to configure its ShapeSheet Protection locks.
        </p>
      ) : (
        <div className="space-y-3 text-[11px]">
          <div className="flex items-center justify-between text-[#605E5C]">
            <span>Prevent accidental changes to selected shape attributes:</span>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => setAll(true)}
                className="font-medium text-[#2B579A] hover:underline"
              >
                All
              </button>
              <button
                type="button"
                onClick={() => setAll(false)}
                className="font-medium text-[#2B579A] hover:underline"
              >
                None
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-1.5">
            {PROTECTION_LOCKS.map((item) => (
              <label
                key={item.key}
                title={item.desc}
                className="flex cursor-pointer items-center gap-2 rounded border border-[#EDEBE9] bg-[#FAF9F8] px-2.5 py-1.5 hover:bg-[#E1ECFA]/40"
              >
                <input
                  type="checkbox"
                  checked={Boolean(locks[item.key])}
                  onChange={(e) =>
                    setLocks((prev) => ({
                      ...prev,
                      [item.key]: e.target.checked,
                    }))
                  }
                  className="accent-[#2B579A]"
                />
                <span className="truncate font-medium text-[#201F1E]">{item.label}</span>
              </label>
            ))}
          </div>
        </div>
      )}
    </DialogShell>
  );
}

export function VisualAidsDialog() {
  const open = useEditorStore((s) => s.showVisualAidsDialog);
  const setDialogOpen = useEditorStore((s) => s.setDialogOpen);
  const snapOptions = useEditorStore((s) => s.snapOptions);
  const updateSnapOptions = useEditorStore((s) => s.updateSnapOptions);
  const setStatusMessage = useEditorStore((s) => s.setStatusMessage);

  const [snapGrid, setSnapGrid] = useState<boolean>(snapOptions.snapGrid ?? true);
  const [snapGuides, setSnapGuides] = useState<boolean>(snapOptions.snapGuides ?? true);
  const [snapConnectionPoints, setSnapConnectionPoints] = useState<boolean>(
    snapOptions.snapConnectionPoints ?? true,
  );
  const [snapAlignmentBox, setSnapAlignmentBox] = useState<boolean>(
    snapOptions.snapAlignmentBox ?? true,
  );
  const [snapDynamicGuides, setSnapDynamicGuides] = useState<boolean>(
    snapOptions.snapDynamicGuides ?? true,
  );
  const [gridSpacing, setGridSpacing] = useState(String(snapOptions.gridSpacing ?? 0.25));
  const [threshold, setThreshold] = useState(String(snapOptions.threshold ?? 0.12));

  useEffect(() => {
    if (!open) return;
    setSnapGrid(snapOptions.snapGrid ?? true);
    setSnapGuides(snapOptions.snapGuides ?? true);
    setSnapConnectionPoints(snapOptions.snapConnectionPoints ?? true);
    setSnapAlignmentBox(snapOptions.snapAlignmentBox ?? true);
    setSnapDynamicGuides(snapOptions.snapDynamicGuides ?? true);
    setGridSpacing(String(snapOptions.gridSpacing ?? 0.25));
    setThreshold(String(snapOptions.threshold ?? 0.12));
  }, [open, snapOptions]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setDialogOpen('visualAids', false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, setDialogOpen]);

  if (!open) return null;

  const handleApply = () => {
    updateSnapOptions({
      snapGrid,
      snapGuides,
      snapConnectionPoints,
      snapAlignmentBox,
      snapDynamicGuides,
      gridSpacing: Math.max(0.05, Number(gridSpacing) || 0.25),
      threshold: Math.max(0.02, Number(threshold) || 0.12),
    });
    setStatusMessage('Updated Snap & Glue settings.');
    setDialogOpen('visualAids', false);
  };

  return (
    <DialogShell
      title="Snap & Glue (Visual Aids)"
      icon={<Magnet className="h-4 w-4 text-[#2B579A]" />}
      onClose={() => setDialogOpen('visualAids', false)}
      onSubmit={handleApply}
      submitLabel="OK"
      widthClass="w-[380px]"
    >
      <div className="space-y-3 text-[11px]">
        <fieldset className="space-y-1.5 rounded border border-[#D2D0CE] px-3 py-2">
          <legend className="px-1 text-[10px] font-semibold text-[#605E5C]">Snap Targets</legend>
          <CheckRow label="Grid lines" checked={snapGrid} onChange={setSnapGrid} />
          <CheckRow label="Guides" checked={snapGuides} onChange={setSnapGuides} />
          <CheckRow
            label="Connection points (glue)"
            checked={snapConnectionPoints}
            onChange={setSnapConnectionPoints}
          />
          <CheckRow
            label="Shape alignment boxes"
            checked={snapAlignmentBox}
            onChange={setSnapAlignmentBox}
          />
          <CheckRow
            label="Dynamic guides (smart spacing)"
            checked={snapDynamicGuides}
            onChange={setSnapDynamicGuides}
          />
        </fieldset>

        <div className="grid grid-cols-2 gap-3">
          <NumberField
            label="Grid spacing (in)"
            value={gridSpacing}
            onChange={setGridSpacing}
            step="0.05"
            min="0.05"
          />
          <NumberField
            label="Snap threshold (in)"
            value={threshold}
            onChange={setThreshold}
            step="0.02"
            min="0.02"
          />
        </div>
      </div>
    </DialogShell>
  );
}

function DialogShell({
  title,
  icon,
  widthClass,
  submitLabel,
  onClose,
  onSubmit,
  children,
}: {
  title: string;
  icon: React.ReactNode;
  widthClass: string;
  submitLabel: string;
  onClose: () => void;
  onSubmit: () => void;
  children: React.ReactNode;
}) {
  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/30 select-none"
      onClick={onClose}
    >
      <div
        className={`${widthClass} max-w-[92vw] overflow-hidden rounded border border-[#C8C6C4] bg-white shadow-xl`}
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label={title}
      >
        <div className="flex h-9 items-center justify-between border-b border-[#D2D0CE] bg-[#F3F2F1] px-3">
          <div className="flex items-center gap-2 text-[12px] font-semibold text-[#201F1E]">
            {icon}
            <span className="truncate">{title}</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1 text-[#605E5C] hover:bg-[#E1DFDD] hover:text-[#201F1E]"
            title="Close"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>

        <div className="max-h-[75vh] overflow-auto px-4 py-3">{children}</div>

        <div className="flex items-center justify-end gap-2 border-t border-[#D2D0CE] bg-[#F3F2F1] px-4 py-2">
          <button
            type="button"
            onClick={onClose}
            className="rounded border border-[#C8C6C4] bg-white px-3.5 py-1 text-[11px] text-[#323130] hover:bg-[#EDEBE9]"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={onSubmit}
            className="rounded bg-[#2B579A] px-4 py-1 text-[11px] font-semibold text-white hover:bg-[#1E447E]"
          >
            {submitLabel}
          </button>
        </div>
      </div>
    </div>
  );
}

function NumberField({
  label,
  value,
  onChange,
  step,
  min,
}: {
  label: string;
  value: string;
  onChange: (next: string) => void;
  step: string;
  min: string;
}) {
  return (
    <div>
      <label className="mb-1 block text-[10px] font-semibold text-[#605E5C]">{label}</label>
      <input
        type="number"
        step={step}
        min={min}
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="w-full rounded border border-[#C8C6C4] bg-white px-2 py-1 text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]"
      />
    </div>
  );
}

function CheckRow({
  label,
  checked,
  onChange,
}: {
  label: string;
  checked: boolean;
  onChange: (next: boolean) => void;
}) {
  return (
    <label className="flex cursor-pointer items-center gap-2 text-[#201F1E]">
      <input
        type="checkbox"
        checked={checked}
        onChange={(e) => onChange(e.target.checked)}
        className="accent-[#2B579A]"
      />
      <span>{label}</span>
    </label>
  );
}
