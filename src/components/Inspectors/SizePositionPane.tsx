import { useEffect, useMemo, useState, type KeyboardEvent } from 'react';
import { Lock, Ruler } from 'lucide-react';
import { resolveShapeCell } from '@/core/shapesheet/inheritance';
import { formatMeasurement, parseMeasurement } from '@/core/units/units';
import { useEditorStore } from '@/store/useEditorStore';
import type { VDocument, VShape, VisioUnit } from '@/types/visio';

type LengthDisplayUnit = Extract<VisioUnit, 'IN' | 'FT' | 'F.I' | 'MM' | 'CM' | 'M' | 'PT'>;
type AngleDisplayUnit = Extract<VisioUnit, 'DEG' | 'RAD'>;

const LENGTH_UNIT_OPTIONS: ReadonlyArray<{ value: LengthDisplayUnit; label: string }> = [
  { value: 'IN', label: 'in (Inches)' },
  { value: 'FT', label: 'ft (Feet)' },
  { value: 'F.I', label: 'ft in (Feet & Inches)' },
  { value: 'MM', label: 'mm (Millimeters)' },
  { value: 'CM', label: 'cm (Centimeters)' },
  { value: 'M', label: 'm (Meters)' },
  { value: 'PT', label: 'pt (Points)' },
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

function readResolvedNumber(doc: VDocument, shape: VShape, cellName: string, fallback = 0): number {
  const resolved = resolveShapeCell(doc, shape, cellName);
  if (!resolved) return fallback;
  if (typeof resolved.cell.numericValue === 'number' && Number.isFinite(resolved.cell.numericValue)) {
    return resolved.cell.numericValue;
  }
  const num = Number(resolved.cell.value);
  return Number.isFinite(num) ? num : fallback;
}

function readLockFlag(doc: VDocument, shape: VShape, lockCell: string): boolean {
  const resolved = resolveShapeCell(doc, shape, lockCell);
  if (!resolved) return false;
  const val = resolved.cell.numericValue ?? Number(resolved.cell.value);
  if (Number.isFinite(val)) return val !== 0;
  return resolved.cell.value.trim().toLowerCase() === 'true';
}

interface MeasurementFieldProps {
  label: string;
  cellName: string;
  internalValue: number;
  displayUnit: VisioUnit;
  locked: boolean;
  lockLabel?: string;
  onCommit: (nextInternalValue: number) => void;
}

function MeasurementField({
  label,
  cellName,
  internalValue,
  displayUnit,
  locked,
  lockLabel,
  onCommit,
}: MeasurementFieldProps) {
  const formatted = useMemo(
    () => formatMeasurement(internalValue, displayUnit, { precision: displayUnit === 'MM' ? 2 : 3 }),
    [internalValue, displayUnit],
  );

  const [draft, setDraft] = useState(formatted);
  const [focused, setFocused] = useState(false);
  const [invalid, setInvalid] = useState(false);

  useEffect(() => {
    if (!focused) {
      setDraft(formatted);
      setInvalid(false);
    }
  }, [formatted, focused]);

  const commit = () => {
    const parsed = parseMeasurement(draft, displayUnit);
    if (!Number.isFinite(parsed.value)) {
      setInvalid(true);
      return;
    }
    setInvalid(false);
    onCommit(parsed.value);
  };

  const handleKeyDown = (e: KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      commit();
      e.currentTarget.blur();
    } else if (e.key === 'Escape') {
      setDraft(formatted);
      setInvalid(false);
      e.currentTarget.blur();
    }
  };

  return (
    <div className="grid grid-cols-[78px_1fr] items-center gap-2">
      <label
        htmlFor={`sp-${cellName}`}
        className="flex items-center gap-1 truncate text-[11px] text-[#605E5C]"
        title={`${label} (${cellName})${locked && lockLabel ? ` — Locked by ${lockLabel}` : ''}`}
      >
        <span className="truncate">{label}</span>
        {locked && (
          <Lock
            className="h-3 w-3 shrink-0 text-[#B45309]"
            aria-label={`Locked by ${lockLabel ?? 'protection'}`}
          />
        )}
      </label>
      <input
        id={`sp-${cellName}`}
        type="text"
        value={draft}
        disabled={locked}
        onFocus={() => setFocused(true)}
        onChange={(e) => {
          setDraft(e.target.value);
          setInvalid(false);
        }}
        onBlur={() => {
          setFocused(false);
          if (draft !== formatted) {
            commit();
          }
        }}
        onKeyDown={handleKeyDown}
        placeholder={displayUnit === 'F.I' ? `3' 6"` : `e.g. 2.5 ${displayUnit.toLowerCase()}`}
        className={`h-6 w-full rounded-[2px] border px-1.5 font-mono text-[11px] outline-none ${
          locked
            ? 'cursor-not-allowed border-[#E1DFDD] bg-[#F3F2F1] text-[#8A8886]'
            : invalid
              ? 'border-[#D13438] bg-[#FDE7E9] text-[#A4262C]'
              : 'border-[#C8C6C4] bg-white text-[#201F1E] focus:border-[#2B579A]'
        }`}
      />
    </div>
  );
}

export function SizePositionPane() {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const resizeShape = useEditorStore((s) => s.resizeShape);
  const rotateShape = useEditorStore((s) => s.rotateShape);
  const updateShapeCell = useEditorStore((s) => s.updateShapeCell);

  const [lengthUnit, setLengthUnit] = useState<LengthDisplayUnit>('IN');
  const [angleUnit, setAngleUnit] = useState<AngleDisplayUnit>('DEG');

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
        <div className="flex shrink-0 items-center gap-1 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5 font-semibold text-[#323130]">
          <Ruler className="h-3.5 w-3.5 text-[#2B579A]" />
          Size &amp; Position
        </div>
        <div className="p-3 text-center text-[#605E5C]">
          Select a shape on the page to inspect or edit its size, position, and rotation.
        </div>
      </div>
    );
  }

  const pinX = readResolvedNumber(doc, shape, 'PinX', 0);
  const pinY = readResolvedNumber(doc, shape, 'PinY', 0);
  const width = readResolvedNumber(doc, shape, 'Width', 0);
  const height = readResolvedNumber(doc, shape, 'Height', 0);
  const angle = readResolvedNumber(doc, shape, 'Angle', 0);
  const locPinX = readResolvedNumber(doc, shape, 'LocPinX', width * 0.5);
  const locPinY = readResolvedNumber(doc, shape, 'LocPinY', height * 0.5);

  const lockMoveX = readLockFlag(doc, shape, 'LockMoveX');
  const lockMoveY = readLockFlag(doc, shape, 'LockMoveY');
  const lockWidth = readLockFlag(doc, shape, 'LockWidth');
  const lockHeight = readLockFlag(doc, shape, 'LockHeight');
  const lockRotate = readLockFlag(doc, shape, 'LockRotate');
  const lockAspect = readLockFlag(doc, shape, 'LockAspect');

  const activeLocks = [
    lockMoveX && 'Move X',
    lockMoveY && 'Move Y',
    lockWidth && 'Width',
    lockHeight && 'Height',
    lockRotate && 'Rotate',
    lockAspect && 'Aspect',
  ].filter((x): x is string => Boolean(x));

  return (
    <div className="flex h-full flex-col text-[11px]">
      {/* Header */}
      <div className="flex shrink-0 items-center justify-between gap-1 border-b border-[#D2D0CE] bg-[#F3F2F1] px-2 py-1.5">
        <div className="flex min-w-0 items-center gap-1 font-semibold text-[#323130]">
          <Ruler className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
          <span className="truncate">{shape.name}</span>
        </div>
        <select
          aria-label="Display units"
          value={lengthUnit}
          onChange={(e) => setLengthUnit(e.target.value as LengthDisplayUnit)}
          className="h-5 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[10px] font-medium text-[#201F1E] outline-none focus:border-[#2B579A]"
        >
          {LENGTH_UNIT_OPTIONS.map((opt) => (
            <option key={opt.value} value={opt.value}>
              {opt.value}
            </option>
          ))}
        </select>
      </div>

      <div className="flex-1 space-y-3 overflow-y-auto p-2.5">
        {/* Unit hint */}
        <div className="flex items-center justify-between rounded-[2px] border border-[#EDEBE9] bg-[#F3F2F1] px-2 py-1 text-[10px] text-[#605E5C]">
          <span>Accepts: 2.5 in, 50 mm, 45 deg, 3&apos; 6&quot;</span>
          <button
            type="button"
            onClick={() => setAngleUnit((u) => (u === 'DEG' ? 'RAD' : 'DEG'))}
            className="rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 py-0.5 text-[10px] font-medium text-[#2B579A] hover:bg-[#E1ECFA]"
            title="Toggle angle display unit"
          >
            {angleUnit}
          </button>
        </div>

        {/* Position & Size */}
        <div className="space-y-1.5 border border-[#D2D0CE] bg-white p-2">
          <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
            Position &amp; Dimensions
          </div>
          <MeasurementField
            label="X"
            cellName="PinX"
            internalValue={pinX}
            displayUnit={lengthUnit}
            locked={lockMoveX}
            lockLabel="LockMoveX"
            onCommit={(val) => resizeShape(shape.id, { pinX: val })}
          />
          <MeasurementField
            label="Y"
            cellName="PinY"
            internalValue={pinY}
            displayUnit={lengthUnit}
            locked={lockMoveY}
            lockLabel="LockMoveY"
            onCommit={(val) => resizeShape(shape.id, { pinY: val })}
          />
          <MeasurementField
            label="Width"
            cellName="Width"
            internalValue={width}
            displayUnit={lengthUnit}
            locked={lockWidth}
            lockLabel="LockWidth"
            onCommit={(val) => resizeShape(shape.id, { width: Math.max(0.05, val) })}
          />
          <MeasurementField
            label="Height"
            cellName="Height"
            internalValue={height}
            displayUnit={lengthUnit}
            locked={lockHeight}
            lockLabel="LockHeight"
            onCommit={(val) => resizeShape(shape.id, { height: Math.max(0.05, val) })}
          />
          <MeasurementField
            label="Angle"
            cellName="Angle"
            internalValue={angle}
            displayUnit={angleUnit}
            locked={lockRotate}
            lockLabel="LockRotate"
            onCommit={(val) => rotateShape(shape.id, val)}
          />
        </div>

        {/* Pin Position (Local) */}
        <div className="space-y-1.5 border border-[#D2D0CE] bg-white p-2">
          <div className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-[#605E5C]">
            Pin Position (Local)
          </div>
          <MeasurementField
            label="LocPinX"
            cellName="LocPinX"
            internalValue={locPinX}
            displayUnit={lengthUnit}
            locked={false}
            onCommit={(val) =>
              updateShapeCell(shape.id, 'LocPinX', String(val), {
                unit: 'IN',
                formula: `${Number(val.toFixed(6))} in`,
              })
            }
          />
          <MeasurementField
            label="LocPinY"
            cellName="LocPinY"
            internalValue={locPinY}
            displayUnit={lengthUnit}
            locked={false}
            onCommit={(val) =>
              updateShapeCell(shape.id, 'LocPinY', String(val), {
                unit: 'IN',
                formula: `${Number(val.toFixed(6))} in`,
              })
            }
          />
        </div>

        {/* Lock status */}
        {activeLocks.length > 0 && (
          <div className="flex flex-wrap items-center gap-1 rounded-[2px] border border-[#F2C66D] bg-[#FEF3C7] px-2 py-1.5 text-[10px] text-[#92400E]">
            <Lock className="h-3 w-3 shrink-0" />
            <span className="font-semibold">Protected:</span>
            {activeLocks.map((lockName) => (
              <span
                key={lockName}
                className="rounded-[2px] bg-white/80 px-1 py-0.5 font-medium text-[#78350F]"
              >
                {lockName}
              </span>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}
