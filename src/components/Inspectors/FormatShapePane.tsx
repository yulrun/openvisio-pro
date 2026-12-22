import { useMemo, useState, type ReactNode } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  Bold,
  ChevronDown,
  ChevronRight,
  Italic,
  Lock,
  Paintbrush,
  Underline,
} from 'lucide-react';
import { isDimensionShape } from '@/core/document/dimensions';
import { VISIO_STANDARD_COLORS } from '@/core/document/factory';
import { resolveShapeCell } from '@/core/shapesheet/inheritance';
import { useEditorStore, type TextDirectionMode } from '@/store/useEditorStore';
import type { VDocument, VShape } from '@/types/visio';

const PT_PER_IN = 72;

const COLOR_SWATCHES: readonly string[] = [
  '#FFFFFF',
  '#E1ECFA',
  '#D0E2F2',
  '#C7E0F4',
  '#2B579A',
  '#1E447E',
  '#107C10',
  '#0F766E',
  '#FEF3C7',
  '#F59E0B',
  '#D13438',
  '#A4262C',
  '#64748B',
  '#323130',
  '#000000',
];

const DASH_PATTERNS: ReadonlyArray<{ value: number; label: string }> = [
  { value: 1, label: 'Solid' },
  { value: 2, label: 'Dash' },
  { value: 9, label: 'Short Dash' },
  { value: 23, label: 'Fine Dash' },
  { value: 3, label: 'Dot' },
  { value: 4, label: 'Dash-Dot' },
];

function hexToRgbFormula(hex: string): string {
  const cleaned = hex.trim();
  const m6 = /^#([0-9a-fA-F]{6})$/.exec(cleaned);
  if (m6) {
    const v = m6[1];
    return `RGB(${parseInt(v.slice(0, 2), 16)},${parseInt(v.slice(2, 4), 16)},${parseInt(v.slice(4, 6), 16)})`;
  }
  const m3 = /^#([0-9a-fA-F]{3})$/.exec(cleaned);
  if (m3) {
    const v = m3[1];
    return `RGB(${parseInt(v[0] + v[0], 16)},${parseInt(v[1] + v[1], 16)},${parseInt(v[2] + v[2], 16)})`;
  }
  return cleaned;
}

const ARROW_OPTIONS: ReadonlyArray<{ value: number; label: string }> = [
  { value: 0, label: 'None' },
  { value: 1, label: 'Open' },
  { value: 4, label: 'Filled Triangle' },
  { value: 5, label: 'Stealth' },
  { value: 10, label: 'Circle' },
  { value: 11, label: 'Diamond' },
];

const ARROW_SIZE_OPTIONS: ReadonlyArray<{ value: number; label: string }> = [
  { value: 0, label: 'Very Small' },
  { value: 1, label: 'Small' },
  { value: 2, label: 'Medium' },
  { value: 3, label: 'Large' },
  { value: 4, label: 'Very Large' },
];

const ROUNDING_PRESETS_IN: ReadonlyArray<{ value: number; label: string }> = [
  { value: 0, label: '0' },
  { value: 0.06, label: '0.06' },
  { value: 0.125, label: '0.125' },
  { value: 0.25, label: '0.25' },
  { value: 0.375, label: '0.375' },
  { value: 0.5, label: '0.5' },
];

const LINE_JUMP_OPTIONS: ReadonlyArray<{
  id: 'arc' | 'gap' | 'none';
  label: string;
}> = [
  { id: 'arc', label: "Arc ('u' bump)" },
  { id: 'gap', label: 'Gap' },
  { id: 'none', label: 'None' },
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

function readNum(
  doc: VDocument,
  shape: VShape,
  cellName: string,
  fallback: number,
  sectionKey?: string,
  rowKey?: string | number,
): number {
  const resolved = resolveShapeCell(doc, shape, cellName, sectionKey, rowKey);
  if (!resolved) return fallback;
  if (typeof resolved.cell.numericValue === 'number' && Number.isFinite(resolved.cell.numericValue)) {
    return resolved.cell.numericValue;
  }
  const n = Number(resolved.cell.value);
  return Number.isFinite(n) ? n : fallback;
}

function readColor(
  doc: VDocument,
  shape: VShape,
  cellName: string,
  fallback: string,
  sectionKey?: string,
  rowKey?: string | number,
): string {
  const resolved = resolveShapeCell(doc, shape, cellName, sectionKey, rowKey);
  const raw = resolved?.cell.value?.trim() ?? '';
  if (/^#[0-9a-fA-F]{6}$/.test(raw)) return raw;
  if (/^#[0-9a-fA-F]{3}$/.test(raw)) {
    return `#${raw[1]}${raw[1]}${raw[2]}${raw[2]}${raw[3]}${raw[3]}`;
  }
  const idx = Number(raw);
  if (Number.isInteger(idx) && doc.colors[idx]) {
    return doc.colors[idx];
  }
  return fallback;
}

function readBool(doc: VDocument, shape: VShape, cellName: string): boolean {
  const val = readNum(doc, shape, cellName, 0);
  return val !== 0;
}

interface AccordionSectionProps {
  title: string;
  open: boolean;
  onToggle: () => void;
  children: ReactNode;
}

function AccordionSection({ title, open, onToggle, children }: AccordionSectionProps) {
  return (
    <div className="border-b border-[#D2D0CE] bg-white">
      <button
        type="button"
        onClick={onToggle}
        className="flex h-7 w-full items-center gap-1 bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
      >
        {open ? (
          <ChevronDown className="h-3.5 w-3.5 text-[#605E5C]" />
        ) : (
          <ChevronRight className="h-3.5 w-3.5 text-[#605E5C]" />
        )}
        {title}
      </button>
      {open && <div className="space-y-2 p-2.5">{children}</div>}
    </div>
  );
}

interface SwatchPickerProps {
  value: string;
  disabled?: boolean;
  onChange: (color: string) => void;
}

function SwatchPicker({ value, disabled, onChange }: SwatchPickerProps) {
  return (
    <div className="space-y-1.5">
      <div className="flex items-center gap-1.5">
        <input
          type="color"
          value={value}
          disabled={disabled}
          onChange={(e) => onChange(e.target.value.toUpperCase())}
          className="h-6 w-8 cursor-pointer rounded-[2px] border border-[#C8C6C4] bg-white p-0.5 disabled:cursor-not-allowed disabled:opacity-50"
        />
        <input
          type="text"
          value={value.toUpperCase()}
          disabled={disabled}
          onChange={(e) => {
            const next = e.target.value.trim();
            if (/^#[0-9a-fA-F]{6}$/.test(next)) {
              onChange(next.toUpperCase());
            }
          }}
          className="h-6 flex-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A] disabled:bg-[#F3F2F1]"
        />
      </div>
      <div className="flex flex-wrap gap-1">
        {COLOR_SWATCHES.map((hex) => (
          <button
            key={hex}
            type="button"
            disabled={disabled}
            onClick={() => onChange(hex)}
            title={hex}
            style={{ backgroundColor: hex }}
            className={`h-4 w-4 rounded-[2px] border transition-transform hover:scale-110 disabled:opacity-40 ${
              value.toUpperCase() === hex ? 'border-[#2B579A] ring-1 ring-[#2B579A]' : 'border-[#A19F9D]'
            }`}
          />
        ))}
      </div>
    </div>
  );
}

export interface FormatShapePaneProps {
  embedded?: boolean;
}

export function FormatShapePane({ embedded = false }: FormatShapePaneProps) {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const updateShapeCell = useEditorStore((s) => s.updateShapeCell);
  const setSelectedTextDirection = useEditorStore((s) => s.setSelectedTextDirection);
  const setSelectedTextBackground = useEditorStore((s) => s.setSelectedTextBackground);
  const beginTransaction = useEditorStore((s) => s.beginTransaction);
  const commitTransaction = useEditorStore((s) => s.commitTransaction);

  const [openFill, setOpenFill] = useState(false);
  const [openLine, setOpenLine] = useState(false);
  const [openShadow, setOpenShadow] = useState(false);
  const [openText, setOpenText] = useState(false);
  const [customTextAngleInput, setCustomTextAngleInput] = useState<string | null>(null);

  const page = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );

  const shape = useMemo(
    () => (page && selectedShapeIds[0] !== undefined ? findShapeRecursive(page.shapes, selectedShapeIds[0]) : undefined),
    [page, selectedShapeIds],
  );

  if (!shape) {
    return (
      <div className="flex h-full flex-col text-[11px]">
        {!embedded && (
          <div className="flex shrink-0 items-center gap-1 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5 font-semibold text-[#323130]">
            <Paintbrush className="h-3.5 w-3.5 text-[#2B579A]" />
            Format Shape
          </div>
        )}
        <div className="p-3 text-center text-[#605E5C]">
          Select a shape to format its fill, line, shadow, and text style.
        </div>
      </div>
    );
  }

  const lockFormat = readBool(doc, shape, 'LockFormat');

  // Fill cells
  const fillPattern = readNum(doc, shape, 'FillPattern', 1);
  const isNoFill = fillPattern === 0;
  const fillColor = readColor(doc, shape, 'FillForegnd', '#FFFFFF');
  const fillTransFrac = Math.min(1, Math.max(0, readNum(doc, shape, 'FillForegndTrans', 0)));
  const fillTransPct = Math.round(fillTransFrac * 100);

  // Line cells
  const linePattern = readNum(doc, shape, 'LinePattern', 1);
  const isNoLine = linePattern === 0;
  const lineColor = readColor(doc, shape, 'LineColor', '#000000');
  const lineWeightIn = readNum(doc, shape, 'LineWeight', 0.75 / PT_PER_IN);
  const lineWeightPt = Number((lineWeightIn * PT_PER_IN).toFixed(2));
  const roundingIn = readNum(doc, shape, 'Rounding', 0);
  const lineJumpCode = Math.round(readNum(doc, shape, 'ConLineJumpCode', 0));
  const lineJumpStyle = Math.round(readNum(doc, shape, 'ConLineJumpStyle', 1));
  const activeLineJumpMode: 'arc' | 'gap' | 'none' =
    lineJumpCode === 1 ? 'none' : lineJumpStyle === 2 ? 'gap' : 'arc';
  const beginArrow = readNum(doc, shape, 'BeginArrow', 0);
  const endArrow = readNum(doc, shape, 'EndArrow', 0);
  const endArrowSize = readNum(doc, shape, 'EndArrowSize', 2);

  const applyToSelectedShapes = (label: string, fn: (shapeId: number) => void) => {
    const targets = selectedShapeIds.length > 0 ? selectedShapeIds : [shape.id];
    beginTransaction(label);
    try {
      for (const id of targets) {
        fn(id);
      }
    } finally {
      commitTransaction();
    }
  };

  const applyRounding = (val: number) => {
    const clamped = Math.max(0, val);
    if (!Number.isFinite(clamped)) return;
    applyToSelectedShapes('Corner Rounding', (id) => {
      updateShapeCell(id, 'Rounding', String(clamped), {
        unit: 'IN',
        formula: `${clamped} in`,
      });
    });
  };

  const applyLineJumpMode = (mode: 'arc' | 'gap' | 'none') => {
    const label =
      mode === 'arc'
        ? "Line Jumps: Arc ('u' bump)"
        : mode === 'gap'
          ? 'Line Jumps: Gap'
          : 'Line Jumps: None';
    applyToSelectedShapes(label, (id) => {
      if (mode === 'none') {
        updateShapeCell(id, 'ConLineJumpCode', '1', { unit: 'NUM', formula: '1' });
      } else {
        const styleVal = mode === 'gap' ? '2' : '1';
        updateShapeCell(id, 'ConLineJumpCode', '0', { unit: 'NUM', formula: '0' });
        updateShapeCell(id, 'ConLineJumpStyle', styleVal, { unit: 'NUM', formula: styleVal });
      }
    });
  };

  // Shadow cells
  const shdwPattern = readNum(doc, shape, 'ShdwPattern', 0);
  const hasShadow = shdwPattern !== 0;
  const shdwColor = readColor(doc, shape, 'ShdwForegnd', '#000000');
  const shdwOffsetX = readNum(doc, shape, 'ShapeShdwOffsetX', 0.05);
  const shdwOffsetY = readNum(doc, shape, 'ShapeShdwOffsetY', -0.05);
  const shdwBlur = readNum(doc, shape, 'ShapeShdwBlur', 0.08);

  // Text cells (Character row 0, Paragraph row 0)
  const faceEntries = Object.entries(doc.faceNames);
  const fontId = readNum(doc, shape, 'Font', 1, 'Character', 0);
  const fontSizeIn = readNum(doc, shape, 'Size', 12 / PT_PER_IN, 'Character', 0);
  const fontSizePt = Number((fontSizeIn * PT_PER_IN).toFixed(1));
  const textColor = readColor(doc, shape, 'Color', '#201F1E', 'Character', 0);
  const charStyle = readNum(doc, shape, 'Style', 0, 'Character', 0);
  const isBold = (charStyle & 1) !== 0;
  const isItalic = (charStyle & 2) !== 0;
  const isUnderline = (charStyle & 4) !== 0;
  const horzAlign = readNum(doc, shape, 'HorzAlign', 1, 'Paragraph', 0);
  const vertAlign = readNum(doc, shape, 'VerticalAlign', 1);

  const isOneD =
    Math.round(readNum(doc, shape, 'ObjType', 1)) === 2 || isDimensionShape(shape);
  const resolvedTextBkgnd = resolveShapeCell(doc, shape, 'TextBkgnd');
  const { isNoTextBkgnd, textBkgndColor } = (() => {
    if (!resolvedTextBkgnd || resolvedTextBkgnd.origin === 'default') {
      return { isNoTextBkgnd: !isOneD, textBkgndColor: '#FFFFFF' };
    }
    const raw = resolvedTextBkgnd.cell.value?.trim() ?? '';
    const lower = raw.toLowerCase();
    if (!raw || raw === '0' || lower === 'none' || lower === 'transparent') {
      return { isNoTextBkgnd: true, textBkgndColor: '#FFFFFF' };
    }
    if (lower === 'themed' || lower === 'inh') {
      return { isNoTextBkgnd: !isOneD, textBkgndColor: '#FFFFFF' };
    }
    if (/^\d+$/.test(raw)) {
      const idx = Number(raw);
      if (idx <= 0) {
        return { isNoTextBkgnd: true, textBkgndColor: '#FFFFFF' };
      }
      const entry = doc.colors[idx - 1] ?? VISIO_STANDARD_COLORS[idx - 1];
      if (!entry || entry.toLowerCase() === 'themed') {
        return { isNoTextBkgnd: !isOneD, textBkgndColor: '#FFFFFF' };
      }
      if (/^#[0-9a-fA-F]{6}$/.test(entry)) {
        return { isNoTextBkgnd: false, textBkgndColor: entry.toUpperCase() };
      }
      if (/^#[0-9a-fA-F]{3}$/.test(entry)) {
        return {
          isNoTextBkgnd: false,
          textBkgndColor: `#${entry[1]}${entry[1]}${entry[2]}${entry[2]}${entry[3]}${entry[3]}`.toUpperCase(),
        };
      }
      return { isNoTextBkgnd: false, textBkgndColor: '#FFFFFF' };
    }
    if (/^#[0-9a-fA-F]{6}$/.test(raw)) {
      return { isNoTextBkgnd: false, textBkgndColor: raw.toUpperCase() };
    }
    if (/^#[0-9a-fA-F]{3}$/.test(raw)) {
      return {
        isNoTextBkgnd: false,
        textBkgndColor: `#${raw[1]}${raw[1]}${raw[2]}${raw[2]}${raw[3]}${raw[3]}`.toUpperCase(),
      };
    }
    return { isNoTextBkgnd: false, textBkgndColor: readColor(doc, shape, 'TextBkgnd', '#FFFFFF') };
  })();
  const textBkgndTransFrac = Math.min(1, Math.max(0, readNum(doc, shape, 'TextBkgndTrans', 0)));
  const textBkgndTransPct = Math.round(textBkgndTransFrac * 100);
  const txtAngleRad = readNum(doc, shape, 'TxtAngle', 0);
  const txtAngleDeg = Number(((txtAngleRad * 180) / Math.PI).toFixed(1));
  const normTxtAngleDeg = ((txtAngleDeg % 360) + 360) % 360;
  const shapeAngleDeg = (readNum(doc, shape, 'Angle', 0) * 180) / Math.PI;
  const normShapeNegAngleDeg = ((-shapeAngleDeg % 360) + 360) % 360;
  const textDirUserVal = (
    resolveShapeCell(doc, shape, 'Value', 'User', 'TextDirection')?.cell.value ?? ''
  )
    .trim()
    .toLowerCase();
  const angleClose = (a: number, b: number) => {
    const d = Math.abs(a - b) % 360;
    return Math.min(d, 360 - d) < 1;
  };
  const activeTextDirMode: TextDirectionMode =
    textDirUserVal === 'stacked'
      ? 'stacked'
      : isOneD && angleClose(normTxtAngleDeg, 0)
        ? 'followLine'
        : isOneD && angleClose(normTxtAngleDeg, normShapeNegAngleDeg)
          ? 'horizontal'
          : angleClose(normTxtAngleDeg, 0)
            ? 'horizontal'
            : angleClose(normTxtAngleDeg, 90)
              ? 'rot90'
              : angleClose(normTxtAngleDeg, 270)
                ? 'rot270'
                : angleClose(normTxtAngleDeg, 180)
                  ? 'rot180'
                  : 'custom';
  const displayedAngleInput = customTextAngleInput ?? String(txtAngleDeg);

  const toggleStyleBit = (bit: number) => {
    const next = charStyle ^ bit;
    updateShapeCell(shape.id, 'Style', String(next), {
      sectionKey: 'Character',
      rowKey: 0,
      unit: 'NUM',
    });
  };

  return (
    <div className="flex h-full flex-col text-[11px]">
      {!embedded && (
        <div className="flex shrink-0 items-center justify-between gap-1 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5">
          <div className="flex min-w-0 items-center gap-1 font-semibold text-[#323130]">
            <Paintbrush className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
            <span className="truncate">{shape.name}</span>
          </div>
          {lockFormat && (
            <span className="flex items-center gap-0.5 rounded-[2px] bg-[#FEF3C7] px-1 py-0.5 text-[10px] font-medium text-[#92400E]">
              <Lock className="h-2.5 w-2.5" />
              Locked
            </span>
          )}
        </div>
      )}
      {embedded && lockFormat && (
        <div className="flex shrink-0 items-center gap-1 border-b border-[#F3D9A4] bg-[#FEF3C7] px-2 py-1 text-[10px] font-medium text-[#92400E]">
          <Lock className="h-2.5 w-2.5 shrink-0" />
          <span>Formatting is locked on this shape</span>
        </div>
      )}

      <div className="flex-1 overflow-y-auto">
        {/* FILL */}
        <AccordionSection title="Fill" open={openFill} onToggle={() => setOpenFill((v) => !v)}>
          <div className="flex items-center gap-2">
            <label className="flex cursor-pointer items-center gap-1 text-[#323130]">
              <input
                type="radio"
                name={`fill-mode-${shape.id}`}
                checked={isNoFill}
                disabled={lockFormat}
                onChange={() => updateShapeCell(shape.id, 'FillPattern', '0', { unit: 'NUM' })}
                className="accent-[#2B579A]"
              />
              No Fill
            </label>
            <label className="flex cursor-pointer items-center gap-1 text-[#323130]">
              <input
                type="radio"
                name={`fill-mode-${shape.id}`}
                checked={!isNoFill}
                disabled={lockFormat}
                onChange={() => updateShapeCell(shape.id, 'FillPattern', '1', { unit: 'NUM' })}
                className="accent-[#2B579A]"
              />
              Solid Fill
            </label>
          </div>

          {!isNoFill && (
            <>
              <SwatchPicker
                value={fillColor}
                disabled={lockFormat}
                onChange={(hex) => {
                  updateShapeCell(shape.id, 'FillForegnd', hex, { unit: 'COLOR' });
                }}
              />

              <div className="space-y-0.5 pt-1">
                <div className="flex items-center justify-between text-[10px] text-[#605E5C]">
                  <span>Transparency</span>
                  <span className="font-mono text-[#201F1E]">{fillTransPct}%</span>
                </div>
                <input
                  type="range"
                  min={0}
                  max={100}
                  value={fillTransPct}
                  disabled={lockFormat}
                  onChange={(e) => {
                    const pct = Number(e.target.value);
                    const frac = pct / 100;
                    updateShapeCell(shape.id, 'FillForegndTrans', String(frac), {
                      unit: 'PER',
                      formula: `${pct}%`,
                      mergeKey: `fill-trans-${shape.id}`,
                    });
                  }}
                  className="h-1.5 w-full cursor-pointer accent-[#2B579A]"
                />
              </div>
            </>
          )}
        </AccordionSection>

        {/* LINE */}
        <AccordionSection title="Line" open={openLine} onToggle={() => setOpenLine((v) => !v)}>
          <div className="flex items-center gap-2">
            <label className="flex cursor-pointer items-center gap-1 text-[#323130]">
              <input
                type="radio"
                name={`line-mode-${shape.id}`}
                checked={isNoLine}
                disabled={lockFormat}
                onChange={() => updateShapeCell(shape.id, 'LinePattern', '0', { unit: 'NUM' })}
                className="accent-[#2B579A]"
              />
              No Line
            </label>
            <label className="flex cursor-pointer items-center gap-1 text-[#323130]">
              <input
                type="radio"
                name={`line-mode-${shape.id}`}
                checked={!isNoLine}
                disabled={lockFormat}
                onChange={() => updateShapeCell(shape.id, 'LinePattern', '1', { unit: 'NUM' })}
                className="accent-[#2B579A]"
              />
              Solid / Styled
            </label>
          </div>

          {!isNoLine && (
            <>
              <SwatchPicker
                value={lineColor}
                disabled={lockFormat}
                onChange={(hex) =>
                  updateShapeCell(shape.id, 'LineColor', hex, {
                    unit: 'COLOR',
                    formula: hexToRgbFormula(hex),
                  })
                }
              />

              <div className="grid grid-cols-[84px_1fr] items-center gap-x-2 gap-y-1.5 pt-1">
                <label className="text-[#605E5C]">Weight (pt)</label>
                <input
                  type="number"
                  min={0}
                  max={24}
                  step={0.25}
                  value={lineWeightPt}
                  disabled={lockFormat}
                  onChange={(e) => {
                    const pt = Math.max(0, Number(e.target.value));
                    if (!Number.isFinite(pt)) return;
                    updateShapeCell(shape.id, 'LineWeight', String(pt / PT_PER_IN), {
                      unit: 'PT',
                      formula: `${pt}PT`,
                    });
                  }}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
                />

                <label className="text-[#605E5C]">Dash Type</label>
                <select
                  value={DASH_PATTERNS.some((d) => d.value === linePattern) ? linePattern : 1}
                  disabled={lockFormat}
                  onChange={(e) =>
                    updateShapeCell(shape.id, 'LinePattern', e.target.value, { unit: 'NUM' })
                  }
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
                >
                  {DASH_PATTERNS.map((d) => (
                    <option key={d.value} value={d.value}>
                      {d.label}
                    </option>
                  ))}
                </select>

                <label className="text-[#605E5C]">Rounding (in)</label>
                <div className="space-y-1">
                  <input
                    type="number"
                    min={0}
                    max={4}
                    step={0.05}
                    value={Number(roundingIn.toFixed(3))}
                    disabled={lockFormat}
                    onChange={(e) => {
                      const val = Math.max(0, Number(e.target.value));
                      if (!Number.isFinite(val)) return;
                      applyRounding(val);
                    }}
                    className="h-6 w-full rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
                  />
                  <div className="grid grid-cols-3 gap-1">
                    {ROUNDING_PRESETS_IN.map((preset) => (
                      <button
                        key={preset.value}
                        type="button"
                        disabled={lockFormat}
                        onClick={() => applyRounding(preset.value)}
                        title={`Set corner rounding to ${preset.label} in`}
                        className={`h-5 rounded-[2px] border font-mono text-[10px] transition-colors disabled:opacity-40 ${
                          Math.abs(roundingIn - preset.value) < 0.005
                            ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                            : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                        }`}
                      >
                        {preset.label}&quot;
                      </button>
                    ))}
                  </div>
                </div>

                <label className="text-[#605E5C]">Line Jumps</label>
                <div className="flex flex-wrap gap-1">
                  {LINE_JUMP_OPTIONS.map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      disabled={lockFormat}
                      onClick={() => applyLineJumpMode(opt.id)}
                      className={`h-5 flex-1 whitespace-nowrap rounded-[2px] border px-1.5 text-[10px] transition-colors disabled:opacity-40 ${
                        activeLineJumpMode === opt.id
                          ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                          : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>

                <label className="text-[#605E5C]">Begin Arrow</label>
                <select
                  value={beginArrow}
                  disabled={lockFormat}
                  onChange={(e) =>
                    updateShapeCell(shape.id, 'BeginArrow', e.target.value, { unit: 'NUM' })
                  }
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
                >
                  {ARROW_OPTIONS.map((a) => (
                    <option key={a.value} value={a.value}>
                      {a.label}
                    </option>
                  ))}
                </select>

                <label className="text-[#605E5C]">End Arrow</label>
                <select
                  value={endArrow}
                  disabled={lockFormat}
                  onChange={(e) =>
                    updateShapeCell(shape.id, 'EndArrow', e.target.value, { unit: 'NUM' })
                  }
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
                >
                  {ARROW_OPTIONS.map((a) => (
                    <option key={a.value} value={a.value}>
                      {a.label}
                    </option>
                  ))}
                </select>

                <label className="text-[#605E5C]">Arrow Size</label>
                <select
                  value={endArrowSize}
                  disabled={lockFormat}
                  onChange={(e) => {
                    updateShapeCell(shape.id, 'EndArrowSize', e.target.value, { unit: 'NUM' });
                    updateShapeCell(shape.id, 'BeginArrowSize', e.target.value, { unit: 'NUM' });
                  }}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
                >
                  {ARROW_SIZE_OPTIONS.map((sz) => (
                    <option key={sz.value} value={sz.value}>
                      {sz.label}
                    </option>
                  ))}
                </select>
              </div>
            </>
          )}
        </AccordionSection>

        {/* SHADOW */}
        <AccordionSection
          title="Shadow"
          open={openShadow}
          onToggle={() => setOpenShadow((v) => !v)}
        >
          <label className="flex cursor-pointer items-center gap-1.5 font-medium text-[#323130]">
            <input
              type="checkbox"
              checked={hasShadow}
              disabled={lockFormat}
              onChange={(e) => {
                const enabled = e.target.checked;
                updateShapeCell(shape.id, 'ShdwPattern', enabled ? '1' : '0', { unit: 'NUM' });
                if (enabled && shdwOffsetX === 0 && shdwOffsetY === 0) {
                  updateShapeCell(shape.id, 'ShapeShdwOffsetX', '0.05', {
                    unit: 'IN',
                    formula: '0.05 in',
                  });
                  updateShapeCell(shape.id, 'ShapeShdwOffsetY', '-0.05', {
                    unit: 'IN',
                    formula: '-0.05 in',
                  });
                  updateShapeCell(shape.id, 'ShapeShdwBlur', '0.08', {
                    unit: 'IN',
                    formula: '0.08 in',
                  });
                }
              }}
              className="h-3.5 w-3.5 accent-[#2B579A]"
            />
            Enable Shape Shadow
          </label>

          {hasShadow && (
            <>
              <SwatchPicker
                value={shdwColor}
                disabled={lockFormat}
                onChange={(hex) => updateShapeCell(shape.id, 'ShdwForegnd', hex, { unit: 'COLOR' })}
              />

              <div className="grid grid-cols-[84px_1fr] items-center gap-x-2 gap-y-1.5 pt-1">
                <label className="text-[#605E5C]">Offset X (in)</label>
                <input
                  type="number"
                  step={0.01}
                  value={Number(shdwOffsetX.toFixed(3))}
                  disabled={lockFormat}
                  onChange={(e) => {
                    const val = Number(e.target.value);
                    if (!Number.isFinite(val)) return;
                    updateShapeCell(shape.id, 'ShapeShdwOffsetX', String(val), {
                      unit: 'IN',
                      formula: `${val} in`,
                    });
                  }}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
                />

                <label className="text-[#605E5C]">Offset Y (in)</label>
                <input
                  type="number"
                  step={0.01}
                  value={Number(shdwOffsetY.toFixed(3))}
                  disabled={lockFormat}
                  onChange={(e) => {
                    const val = Number(e.target.value);
                    if (!Number.isFinite(val)) return;
                    updateShapeCell(shape.id, 'ShapeShdwOffsetY', String(val), {
                      unit: 'IN',
                      formula: `${val} in`,
                    });
                  }}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
                />

                <label className="text-[#605E5C]">Blur (in)</label>
                <input
                  type="number"
                  min={0}
                  max={2}
                  step={0.01}
                  value={Number(shdwBlur.toFixed(3))}
                  disabled={lockFormat}
                  onChange={(e) => {
                    const val = Math.max(0, Number(e.target.value));
                    if (!Number.isFinite(val)) return;
                    updateShapeCell(shape.id, 'ShapeShdwBlur', String(val), {
                      unit: 'IN',
                      formula: `${val} in`,
                    });
                  }}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
                />
              </div>
            </>
          )}
        </AccordionSection>

        {/* TEXT */}
        <AccordionSection title="Text" open={openText} onToggle={() => setOpenText((v) => !v)}>
          <div className="grid grid-cols-[64px_1fr] items-center gap-x-2 gap-y-1.5">
            <label className="text-[#605E5C]">Font</label>
            <select
              value={fontId}
              disabled={lockFormat}
              onChange={(e) =>
                updateShapeCell(shape.id, 'Font', e.target.value, {
                  sectionKey: 'Character',
                  rowKey: 0,
                  unit: 'NUM',
                })
              }
              className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
            >
              {faceEntries.map(([id, faceName]) => (
                <option key={id} value={Number(id)}>
                  {faceName}
                </option>
              ))}
            </select>

            <label className="text-[#605E5C]">Size (pt)</label>
            <input
              type="number"
              min={4}
              max={144}
              step={0.5}
              value={fontSizePt}
              disabled={lockFormat}
              onChange={(e) => {
                const pt = Math.max(4, Number(e.target.value));
                if (!Number.isFinite(pt)) return;
                updateShapeCell(shape.id, 'Size', String(pt / PT_PER_IN), {
                  sectionKey: 'Character',
                  rowKey: 0,
                  unit: 'PT',
                  formula: `${pt} pt`,
                });
              }}
              className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
            />

            <label className="text-[#605E5C]">Style</label>
            <div className="flex items-center gap-1">
              <button
                type="button"
                disabled={lockFormat}
                onClick={() => toggleStyleBit(1)}
                title="Bold"
                className={`flex h-6 w-7 items-center justify-center rounded-[2px] border ${
                  isBold
                    ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                    : 'border-[#C8C6C4] bg-white text-[#323130] hover:bg-[#F3F2F1]'
                }`}
              >
                <Bold className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                disabled={lockFormat}
                onClick={() => toggleStyleBit(2)}
                title="Italic"
                className={`flex h-6 w-7 items-center justify-center rounded-[2px] border ${
                  isItalic
                    ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                    : 'border-[#C8C6C4] bg-white text-[#323130] hover:bg-[#F3F2F1]'
                }`}
              >
                <Italic className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                disabled={lockFormat}
                onClick={() => toggleStyleBit(4)}
                title="Underline"
                className={`flex h-6 w-7 items-center justify-center rounded-[2px] border ${
                  isUnderline
                    ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                    : 'border-[#C8C6C4] bg-white text-[#323130] hover:bg-[#F3F2F1]'
                }`}
              >
                <Underline className="h-3.5 w-3.5" />
              </button>
            </div>

            <label className="text-[#605E5C]">H-Align</label>
            <div className="flex items-center gap-1">
              {(
                [
                  { code: 0, label: 'Left', icon: AlignLeft },
                  { code: 1, label: 'Center', icon: AlignCenter },
                  { code: 2, label: 'Right', icon: AlignRight },
                ] as const
              ).map(({ code, label, icon: Icon }) => (
                <button
                  key={code}
                  type="button"
                  disabled={lockFormat}
                  onClick={() =>
                    updateShapeCell(shape.id, 'HorzAlign', String(code), {
                      sectionKey: 'Paragraph',
                      rowKey: 0,
                      unit: 'NUM',
                    })
                  }
                  title={`Align ${label}`}
                  className={`flex h-6 flex-1 items-center justify-center rounded-[2px] border ${
                    horzAlign === code
                      ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-white text-[#323130] hover:bg-[#F3F2F1]'
                  }`}
                >
                  <Icon className="h-3.5 w-3.5" />
                </button>
              ))}
            </div>

            <label className="text-[#605E5C]">V-Align</label>
            <div className="flex items-center gap-1">
              {(
                [
                  { code: 0, label: 'Top', icon: AlignVerticalJustifyStart },
                  { code: 1, label: 'Middle', icon: AlignVerticalJustifyCenter },
                  { code: 2, label: 'Bottom', icon: AlignVerticalJustifyEnd },
                ] as const
              ).map(({ code, label, icon: Icon }) => (
                <button
                  key={code}
                  type="button"
                  disabled={lockFormat}
                  onClick={() =>
                    updateShapeCell(shape.id, 'VerticalAlign', String(code), { unit: 'NUM' })
                  }
                  title={`Vertical ${label}`}
                  className={`flex h-6 flex-1 items-center justify-center rounded-[2px] border ${
                    vertAlign === code
                      ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E]'
                      : 'border-[#C8C6C4] bg-white text-[#323130] hover:bg-[#F3F2F1]'
                  }`}
                >
                  <Icon className="h-3.5 w-3.5" />
                </button>
              ))}
            </div>

            <label className="self-start pt-1 text-[#605E5C]">Direction</label>
            <div className="space-y-1">
              <div className="grid grid-cols-3 gap-1">
                {(
                  [
                    { mode: 'horizontal', label: 'Horiz', title: 'Horizontal (Left to Right)' },
                    { mode: 'rot90', label: '90° Up', title: 'Vertical Up (90°)' },
                    { mode: 'rot270', label: '270° Dn', title: 'Vertical Down (270°)' },
                    { mode: 'rot180', label: '180°', title: 'Upside Down (180°)' },
                    { mode: 'stacked', label: 'Stacked', title: 'Stacked Vertical' },
                    { mode: 'followLine', label: 'Line', title: 'Follow Line Angle' },
                  ] as const
                ).map((item) => (
                  <button
                    key={item.mode}
                    type="button"
                    disabled={lockFormat}
                    title={item.title}
                    onClick={() => {
                      setCustomTextAngleInput(null);
                      setSelectedTextDirection(item.mode);
                    }}
                    className={`h-5 rounded-[2px] border px-1 text-[10px] transition-colors disabled:opacity-40 ${
                      activeTextDirMode === item.mode
                        ? 'border-[#2B579A] bg-[#E1ECFA] font-semibold text-[#1E447E]'
                        : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#323130] hover:border-[#2B579A] hover:bg-[#EDEBE9]'
                    }`}
                  >
                    {item.label}
                  </button>
                ))}
              </div>
              <form
                className="flex items-center gap-1"
                onSubmit={(e) => {
                  e.preventDefault();
                  const parsed = Number(displayedAngleInput);
                  if (!Number.isFinite(parsed)) return;
                  setSelectedTextDirection('custom', parsed);
                  setCustomTextAngleInput(null);
                }}
              >
                <input
                  type="number"
                  step={1}
                  disabled={lockFormat}
                  value={displayedAngleInput}
                  onChange={(e) => setCustomTextAngleInput(e.target.value)}
                  aria-label="Custom text angle in degrees"
                  className="h-5 w-full rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[10px] outline-none focus:border-[#2B579A] disabled:bg-[#F3F2F1]"
                />
                <span className="text-[10px] text-[#605E5C]">°</span>
                <button
                  type="submit"
                  disabled={lockFormat}
                  className="h-5 shrink-0 rounded-[2px] border border-[#2B579A] bg-[#2B579A] px-2 text-[10px] font-medium text-white hover:bg-[#1E447E] disabled:opacity-40"
                >
                  Apply
                </button>
              </form>
            </div>
          </div>

          <div className="space-y-1 pt-1">
            <div className="text-[10px] text-[#605E5C]">Text Color</div>
            <SwatchPicker
              value={textColor}
              disabled={lockFormat}
              onChange={(hex) =>
                updateShapeCell(shape.id, 'Color', hex, {
                  sectionKey: 'Character',
                  rowKey: 0,
                  unit: 'COLOR',
                })
              }
            />
          </div>

          <div className="space-y-1.5 border-t border-[#EDEBE9] pt-2">
            <div className="text-[10px] text-[#605E5C]">Text Background</div>
            <div className="flex items-center gap-2">
              <label className="flex cursor-pointer items-center gap-1 text-[#323130]">
                <input
                  type="radio"
                  name={`txt-bkgnd-mode-${shape.id}`}
                  checked={isNoTextBkgnd}
                  disabled={lockFormat}
                  onChange={() => setSelectedTextBackground(null)}
                  className="accent-[#2B579A]"
                />
                No Fill
              </label>
              <label className="flex cursor-pointer items-center gap-1 text-[#323130]">
                <input
                  type="radio"
                  name={`txt-bkgnd-mode-${shape.id}`}
                  checked={!isNoTextBkgnd}
                  disabled={lockFormat}
                  onChange={() => setSelectedTextBackground(textBkgndColor, textBkgndTransPct)}
                  className="accent-[#2B579A]"
                />
                Solid Fill
              </label>
            </div>

            {!isNoTextBkgnd && (
              <>
                <SwatchPicker
                  value={textBkgndColor}
                  disabled={lockFormat}
                  onChange={(hex) => setSelectedTextBackground(hex, textBkgndTransPct)}
                />

                <div className="space-y-0.5 pt-1">
                  <div className="flex items-center justify-between text-[10px] text-[#605E5C]">
                    <span>Transparency</span>
                    <span className="font-mono text-[#201F1E]">{textBkgndTransPct}%</span>
                  </div>
                  <input
                    type="range"
                    min={0}
                    max={100}
                    value={textBkgndTransPct}
                    disabled={lockFormat}
                    onChange={(e) => {
                      const pct = Number(e.target.value);
                      const frac = pct / 100;
                      updateShapeCell(shape.id, 'TextBkgndTrans', String(frac), {
                        unit: 'PER',
                        formula: `${pct}%`,
                        mergeKey: `txt-bkgnd-trans-${shape.id}`,
                      });
                    }}
                    className="h-1.5 w-full cursor-pointer accent-[#2B579A]"
                  />
                </div>
              </>
            )}
          </div>
        </AccordionSection>
      </div>
    </div>
  );
}
