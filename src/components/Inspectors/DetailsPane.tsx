import { useEffect, useMemo, useState } from 'react';
import { FileText, Info } from 'lucide-react';
import {
  PAPER_SIZES,
  resolvePaperKindForSize,
  type PaperSizeId,
} from '@/core/formats/print/tiling';
import {
  detectPageMeasurementSystem,
  DRAWING_SCALE_PRESETS,
  formatCustomScaleEquation,
  matchDrawingScalePreset,
  parseCustomDrawingScale,
  type DrawingScalePreset,
  type MeasurementSystem,
} from '@/core/units/drawingScale';
import { useEditorStore } from '@/store/useEditorStore';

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

const SHEET_SIZE_OPTIONS: ReadonlyArray<{ id: PaperSizeId; label: string }> = [
  { id: 'tabloid', label: 'Tabloid — 11" × 17"' },
  { id: 'letter', label: 'Letter — 8.5" × 11"' },
  { id: 'legal', label: 'Legal — 8.5" × 14"' },
  { id: 'a4', label: 'A4 — 210 × 297 mm' },
  { id: 'a3', label: 'A3 — 297 × 420 mm' },
  { id: 'archD', label: 'Arch D — 24" × 36"' },
  { id: 'archE', label: 'Arch E — 36" × 48"' },
];

function dimsMatchPaperSize(w: number, h: number, id: PaperSizeId, tolerance = 0.15): boolean {
  const spec = PAPER_SIZES[id];
  const shortPage = Math.min(w, h);
  const longPage = Math.max(w, h);
  const shortSpec = Math.min(spec.widthIn, spec.heightIn);
  const longSpec = Math.max(spec.widthIn, spec.heightIn);
  return Math.abs(shortPage - shortSpec) <= tolerance && Math.abs(longPage - longSpec) <= tolerance;
}

function resolveSheetSizeId(paperKindNum: number, pageWidth: number, pageHeight: number): PaperSizeId | 'custom' {
  const byKind = PAPER_ID_BY_KIND[paperKindNum];
  if (byKind && dimsMatchPaperSize(pageWidth, pageHeight, byKind)) {
    return byKind;
  }
  for (const option of SHEET_SIZE_OPTIONS) {
    if (dimsMatchPaperSize(pageWidth, pageHeight, option.id)) {
      return option.id;
    }
  }
  return 'custom';
}

function formatInches(inches: number): string {
  return String(Number(inches.toFixed(2)));
}

function formatCm(inches: number): string {
  return String(Number((inches * 2.54).toFixed(1)));
}

function formatScaleRatio(drawingScaleIn: number, pageScaleIn: number): string {
  const ratio = pageScaleIn > 0 ? drawingScaleIn / pageScaleIn : 1;
  if (!Number.isFinite(ratio) || ratio <= 0) return '1:1';
  if (Math.abs(ratio - 1) < 1e-3) return '1:1';
  if (ratio > 1) return `1:${Number(ratio.toFixed(2))}`;
  return `${Number((1 / ratio).toFixed(2))}:1`;
}

function findBestPresetForSystem(
  currentPageScaleIn: number,
  currentDrawingScaleIn: number,
  targetSystem: MeasurementSystem,
): DrawingScalePreset | undefined {
  const candidates = DRAWING_SCALE_PRESETS.filter((p) => p.system === targetSystem);
  if (candidates.length === 0) return undefined;
  const currentRatio =
    currentPageScaleIn > 0 && currentDrawingScaleIn > 0
      ? currentDrawingScaleIn / currentPageScaleIn
      : 1;
  if (Math.abs(currentRatio - 1) < 1e-3) {
    const oneToOne = candidates.find(
      (p) => Math.abs(p.drawingScaleIn / p.pageScaleIn - 1) < 1e-3,
    );
    if (oneToOne) return oneToOne;
  }
  let best = candidates[0];
  let bestDist = Infinity;
  for (const preset of candidates) {
    const ratio = preset.drawingScaleIn / preset.pageScaleIn;
    if (ratio <= 0) continue;
    const dist = Math.abs(Math.log(ratio / currentRatio));
    if (dist < bestDist) {
      bestDist = dist;
      best = preset;
    }
  }
  return best;
}

export function DetailsPane() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const updateDocumentMetadata = useEditorStore((s) => s.updateDocumentMetadata);
  const updatePageDocumentSetup = useEditorStore((s) => s.updatePageDocumentSetup);
  const scaleGridWithDrawing = useEditorStore((s) => s.scaleGridWithDrawing);
  const setScaleGridWithDrawing = useEditorStore((s) => s.setScaleGridWithDrawing);

  const location = doc.metadata.category ?? '';
  const name = doc.metadata.title ?? '';
  const figure = doc.metadata.subject ?? '';

  const activePage = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );

  const { pageNumber, pageCount, pageName } = useMemo(() => {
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
  }, [doc.pages, activePage]);

  const pageWidth = activePage?.sheet.cells.PageWidth?.numericValue ?? 17;
  const pageHeight = activePage?.sheet.cells.PageHeight?.numericValue ?? 11;
  const orientNum = Math.round(
    activePage?.sheet.cells.PrintPageOrientation?.numericValue ??
      (pageWidth > pageHeight ? 2 : 1),
  );
  const orientation: 'portrait' | 'landscape' = orientNum === 2 ? 'landscape' : 'portrait';
  const paperKindNum = Math.round(activePage?.sheet.cells.PaperKind?.numericValue ?? 4);
  const sheetSizeId = resolveSheetSizeId(paperKindNum, pageWidth, pageHeight);
  const uom: MeasurementSystem = activePage ? detectPageMeasurementSystem(activePage) : 'imperial';
  const matchedPreset = activePage ? matchDrawingScalePreset(activePage) : null;
  const filteredPresets = useMemo(
    () => DRAWING_SCALE_PRESETS.filter((p) => p.system === uom),
    [uom],
  );
  const pageScaleIn = activePage?.sheet.cells.PageScale?.numericValue ?? 1;
  const drawingScaleIn = activePage?.sheet.cells.DrawingScale?.numericValue ?? 1;
  const pageScaleUnit = activePage?.sheet.cells.PageScale?.unit;
  const drawingScaleUnit = activePage?.sheet.cells.DrawingScale?.unit;
  const ratioLabel = formatScaleRatio(drawingScaleIn, pageScaleIn);
  const currentEquation = useMemo(
    () =>
      formatCustomScaleEquation(
        pageScaleIn,
        pageScaleUnit,
        drawingScaleIn,
        drawingScaleUnit,
        uom,
      ),
    [pageScaleIn, pageScaleUnit, drawingScaleIn, drawingScaleUnit, uom],
  );
  const [customOpen, setCustomOpen] = useState(false);
  const [customScaleText, setCustomScaleText] = useState(currentEquation);
  const [customScaleError, setCustomScaleError] = useState<string | null>(null);

  useEffect(() => {
    setCustomScaleText(currentEquation);
    setCustomScaleError(null);
    if (matchedPreset !== null) {
      setCustomOpen(false);
    }
  }, [activePage?.id, currentEquation, matchedPreset]);

  const showCustomInput = customOpen || matchedPreset === null;
  const dimsSummary =
    uom === 'metric'
      ? `${formatCm(pageWidth)} × ${formatCm(pageHeight)} cm`
      : `${formatInches(pageWidth)}" × ${formatInches(pageHeight)}"`;

  const handleOrientationChange = (next: 'portrait' | 'landscape') => {
    if (!activePage || next === orientation) return;
    updatePageDocumentSetup(activePage.id, {
      pageWidthIn: pageHeight,
      pageHeightIn: pageWidth,
      orientation: next === 'landscape' ? 2 : 1,
      drawingSizeType: 2,
      ...(sheetSizeId !== 'custom'
        ? { paperKind: resolvePaperKindForSize(sheetSizeId, next) }
        : {}),
    });
  };

  const handleSheetSizeChange = (nextSize: PaperSizeId) => {
    if (!activePage) return;
    const spec = PAPER_SIZES[nextSize];
    const shortDim = Math.min(spec.widthIn, spec.heightIn);
    const longDim = Math.max(spec.widthIn, spec.heightIn);
    updatePageDocumentSetup(activePage.id, {
      pageWidthIn: orientation === 'landscape' ? longDim : shortDim,
      pageHeightIn: orientation === 'landscape' ? shortDim : longDim,
      paperKind: resolvePaperKindForSize(nextSize, orientation),
      orientation: orientation === 'landscape' ? 2 : 1,
      drawingSizeType: 2,
    });
  };

  const handleUomChange = (targetSystem: MeasurementSystem) => {
    if (!activePage || targetSystem === uom) return;
    const targetPreset = findBestPresetForSystem(pageScaleIn, drawingScaleIn, targetSystem);
    if (!targetPreset) return;
    updatePageDocumentSetup(activePage.id, {
      pageScaleIn: targetPreset.pageScaleIn,
      pageScaleFormula: targetPreset.pageScaleFormula,
      pageScaleUnit: targetPreset.pageScaleUnit,
      drawingScaleIn: targetPreset.drawingScaleIn,
      drawingScaleFormula: targetPreset.drawingScaleFormula,
      drawingScaleUnit: targetPreset.drawingScaleUnit,
      drawingScaleType: targetPreset.drawingScaleType,
      syncDimensionUnits: targetPreset.defaultDimensionUnit,
    });
  };

  const handleScalePresetChange = (presetId: string) => {
    if (!activePage) return;
    if (presetId === '__custom__') {
      setCustomOpen(true);
      setCustomScaleText(currentEquation);
      setCustomScaleError(null);
      return;
    }
    const preset = filteredPresets.find((p) => p.id === presetId);
    if (!preset) return;
    setCustomOpen(false);
    setCustomScaleError(null);
    if (preset.defaultScaleGridWithDrawing !== undefined) {
      setScaleGridWithDrawing(preset.defaultScaleGridWithDrawing);
    }
    updatePageDocumentSetup(activePage.id, {
      pageScaleIn: preset.pageScaleIn,
      pageScaleFormula: preset.pageScaleFormula,
      pageScaleUnit: preset.pageScaleUnit,
      drawingScaleIn: preset.drawingScaleIn,
      drawingScaleFormula: preset.drawingScaleFormula,
      drawingScaleUnit: preset.drawingScaleUnit,
      drawingScaleType: preset.drawingScaleType,
      syncDimensionUnits: preset.defaultDimensionUnit,
    });
  };

  const handleApplyCustomScale = () => {
    if (!activePage) return;
    const parsed = parseCustomDrawingScale(customScaleText, uom);
    if (!parsed) {
      setCustomScaleError('Use e.g. "1 in = 25 in" or "1 1/2 inch = 1.25 ft"');
      return;
    }
    setCustomScaleError(null);
    setCustomOpen(false);
    updatePageDocumentSetup(activePage.id, {
      pageScaleIn: parsed.pageScaleIn,
      pageScaleFormula: parsed.pageScaleFormula,
      pageScaleUnit: parsed.pageScaleUnit,
      drawingScaleIn: parsed.drawingScaleIn,
      drawingScaleFormula: parsed.drawingScaleFormula,
      drawingScaleUnit: parsed.drawingScaleUnit,
      drawingScaleType: parsed.drawingScaleType,
      syncDimensionUnits: parsed.defaultDimensionUnit,
    });
  };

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
              placeholder="SITE NAME"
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
              placeholder="SHEET NAME"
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
              placeholder="FIG 0-00"
              className={inputClass}
            />
          </div>
        </div>

        {activePage && (
          <div className="space-y-2.5 border border-[#D2D0CE] bg-white p-2.5">
            <div className="text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
              Document Setup
            </div>

            {/* Orientation */}
            <div className="space-y-1">
              <span className="block font-semibold text-[#323130]">Orientation</span>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  aria-pressed={orientation === 'portrait'}
                  onClick={() => handleOrientationChange('portrait')}
                  className={`flex flex-col items-center justify-center gap-1 rounded-[2px] border px-2 py-2 text-[10.5px] transition-colors ${
                    orientation === 'portrait'
                      ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <svg width="22" height="28" viewBox="0 0 22 28" aria-hidden="true">
                    <path
                      d="M1 1 H15 L21 7 V27 H1 Z"
                      fill="#FFFFFF"
                      stroke={orientation === 'portrait' ? '#2B579A' : '#8A8886'}
                      strokeWidth="1.25"
                      strokeLinejoin="round"
                    />
                    <path
                      d="M15 1 V7 H21"
                      fill={orientation === 'portrait' ? '#D6E4F7' : '#EDEBE9'}
                      stroke={orientation === 'portrait' ? '#2B579A' : '#8A8886'}
                      strokeWidth="1.1"
                      strokeLinejoin="round"
                    />
                    <line
                      x1="5"
                      y1="11"
                      x2="17"
                      y2="11"
                      stroke={orientation === 'portrait' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                    <line
                      x1="5"
                      y1="15"
                      x2="17"
                      y2="15"
                      stroke={orientation === 'portrait' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                    <line
                      x1="5"
                      y1="19"
                      x2="14"
                      y2="19"
                      stroke={orientation === 'portrait' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                    <line
                      x1="5"
                      y1="23"
                      x2="12"
                      y2="23"
                      stroke={orientation === 'portrait' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                  </svg>
                  <span>Portrait</span>
                </button>

                <button
                  type="button"
                  aria-pressed={orientation === 'landscape'}
                  onClick={() => handleOrientationChange('landscape')}
                  className={`flex flex-col items-center justify-center gap-1 rounded-[2px] border px-2 py-2 text-[10.5px] transition-colors ${
                    orientation === 'landscape'
                      ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <svg width="28" height="20" viewBox="0 0 28 20" aria-hidden="true">
                    <path
                      d="M1 1 H21 L27 7 V19 H1 Z"
                      fill="#FFFFFF"
                      stroke={orientation === 'landscape' ? '#2B579A' : '#8A8886'}
                      strokeWidth="1.25"
                      strokeLinejoin="round"
                    />
                    <path
                      d="M21 1 V7 H27"
                      fill={orientation === 'landscape' ? '#D6E4F7' : '#EDEBE9'}
                      stroke={orientation === 'landscape' ? '#2B579A' : '#8A8886'}
                      strokeWidth="1.1"
                      strokeLinejoin="round"
                    />
                    <line
                      x1="5"
                      y1="8"
                      x2="19"
                      y2="8"
                      stroke={orientation === 'landscape' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                    <line
                      x1="5"
                      y1="12"
                      x2="23"
                      y2="12"
                      stroke={orientation === 'landscape' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                    <line
                      x1="5"
                      y1="15.5"
                      x2="16"
                      y2="15.5"
                      stroke={orientation === 'landscape' ? '#7EA3D1' : '#C8C6C4'}
                      strokeWidth="1.1"
                    />
                  </svg>
                  <span>Landscape</span>
                </button>
              </div>
            </div>

            {/* Sheet Size */}
            <div className="space-y-1">
              <label htmlFor="details-sheet-size" className="block font-semibold text-[#323130]">
                Sheet Size
              </label>
              <select
                id="details-sheet-size"
                value={sheetSizeId}
                onChange={(e) => {
                  const value = e.target.value;
                  if (value !== 'custom') {
                    handleSheetSizeChange(value as PaperSizeId);
                  }
                }}
                className={inputClass}
              >
                {SHEET_SIZE_OPTIONS.map((opt) => (
                  <option key={opt.id} value={opt.id}>
                    {opt.label}
                  </option>
                ))}
                {sheetSizeId === 'custom' && (
                  <option value="custom" disabled>
                    Custom ({dimsSummary})
                  </option>
                )}
              </select>
            </div>

            {/* Units / UoM */}
            <div className="space-y-1">
              <span className="block font-semibold text-[#323130]">Units</span>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  aria-pressed={uom === 'imperial'}
                  onClick={() => handleUomChange('imperial')}
                  className={`flex h-7 items-center justify-center gap-1 rounded-[2px] border text-[10.5px] transition-colors ${
                    uom === 'imperial'
                      ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <span>Imperial</span>
                  <span className="text-[9.5px] font-normal opacity-80">(in / ft)</span>
                </button>
                <button
                  type="button"
                  aria-pressed={uom === 'metric'}
                  onClick={() => handleUomChange('metric')}
                  className={`flex h-7 items-center justify-center gap-1 rounded-[2px] border text-[10.5px] transition-colors ${
                    uom === 'metric'
                      ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                  }`}
                >
                  <span>Metric</span>
                  <span className="text-[9.5px] font-normal opacity-80">(cm / m)</span>
                </button>
              </div>
            </div>

            {/* Drawing Scale */}
            <div className="space-y-1">
              <label htmlFor="details-drawing-scale" className="block font-semibold text-[#323130]">
                Drawing Scale
              </label>
              <select
                id="details-drawing-scale"
                value={showCustomInput ? '__custom__' : matchedPreset!.id}
                onChange={(e) => handleScalePresetChange(e.target.value)}
                className={inputClass}
              >
                {filteredPresets.map((preset) => (
                  <option key={preset.id} value={preset.id}>
                    {preset.label}
                  </option>
                ))}
                <option value="__custom__">
                  {matchedPreset === null ? `Custom (${ratioLabel})` : 'Custom…'}
                </option>
              </select>

              {showCustomInput && (
                <div className="space-y-1 pt-1">
                  <div className="flex items-center gap-1">
                    <input
                      id="details-custom-scale-input"
                      type="text"
                      value={customScaleText}
                      onChange={(e) => {
                        setCustomScaleText(e.target.value);
                        if (customScaleError) setCustomScaleError(null);
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          handleApplyCustomScale();
                        }
                      }}
                      placeholder="1 in = 25 in or 1 1/2 inch = 1.25 ft"
                      aria-label="Custom drawing scale equation"
                      className={inputClass}
                    />
                    <button
                      type="button"
                      onClick={handleApplyCustomScale}
                      className="h-7 shrink-0 rounded-[2px] border border-[#2B579A] bg-[#2B579A] px-2 text-[10.5px] font-semibold text-white hover:bg-[#1E447E]"
                    >
                      Apply
                    </button>
                  </div>
                  {customScaleError ? (
                    <div className="text-[10px] text-[#A4262C]">{customScaleError}</div>
                  ) : (
                    <div className="text-[9.5px] text-[#605E5C]">
                      Example: <code className="font-mono">1 in = 25 in</code> or{' '}
                      <code className="font-mono">1 1/2 inch = 1.25 ft</code>
                    </div>
                  )}
                </div>
              )}

              <label className="flex cursor-pointer items-center gap-1.5 pt-1 text-[10.5px] text-[#323130] select-none">
                <input
                  id="details-scale-grid-checkbox"
                  type="checkbox"
                  checked={scaleGridWithDrawing}
                  onChange={(e) => setScaleGridWithDrawing(e.target.checked)}
                  className="h-3.5 w-3.5 rounded-[2px] border-[#8A8886] accent-[#2B579A]"
                />
                <span>Scale dynamic grid &amp; snap to drawing scale</span>
              </label>
            </div>

            {/* Summary */}
            <div className="border-t border-[#E1DFDD] pt-1.5 font-mono text-[10px] text-[#605E5C]">
              {dimsSummary} • {ratioLabel} • {uom === 'metric' ? 'Metric' : 'Imperial'}
            </div>
          </div>
        )}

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
