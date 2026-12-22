/**
 * Visio Drawing Scale Presets & Measurement System Helpers.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * All internal scale values are stored in Visio inches (IN).
 */

import { resolvePageCell } from '@/core/shapesheet/inheritance';
import {
  fromInternalUnit,
  getUnitSuffix,
  isLengthUnit,
  normalizeUnit,
  parseMeasurement,
} from '@/core/units/units';
import type { VCell, VPage, VisioUnit } from '@/types/visio';

export type MeasurementSystem = 'imperial' | 'metric';
export type DimensionUnitKey = 'in' | 'ft' | 'ft-in' | 'mm' | 'cm' | 'm';

export interface DrawingScalePreset {
  id: string;
  system: MeasurementSystem;
  label: string;
  pageScaleIn: number;
  drawingScaleIn: number;
  pageScaleFormula: string;
  drawingScaleFormula: string;
  pageScaleUnit: VisioUnit;
  drawingScaleUnit: VisioUnit;
  drawingScaleType: number;
  defaultDimensionUnit: DimensionUnitKey;
  defaultScaleGridWithDrawing?: boolean;
}

const CM_IN = 1 / 2.54;
const EPSILON = 1e-6;
const RATIO_TOLERANCE = 1e-3;
const METRIC_UNITS = new Set<string>(['MM', 'CM', 'M']);

export const DRAWING_SCALE_PRESETS: readonly DrawingScalePreset[] = [
  // Imperial presets
  {
    id: '1:1',
    system: 'imperial',
    label: 'Standard (1:1)',
    pageScaleIn: 1,
    drawingScaleIn: 1,
    pageScaleFormula: '1 in',
    drawingScaleFormula: '1 in',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'IN',
    drawingScaleType: 0,
    defaultDimensionUnit: 'in',
  },
  {
    id: 'rack-layouts',
    system: 'imperial',
    label: 'Rack Layouts (1" = 1.5")',
    pageScaleIn: 1,
    drawingScaleIn: 1.5,
    pageScaleFormula: '1 in',
    drawingScaleFormula: '1.5 in',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'IN',
    drawingScaleType: 1,
    defaultDimensionUnit: 'in',
    defaultScaleGridWithDrawing: true,
  },
  {
    id: '1:2',
    system: 'imperial',
    label: '1:2 (Half Size)',
    pageScaleIn: 0.5,
    drawingScaleIn: 1,
    pageScaleFormula: '0.5 in',
    drawingScaleFormula: '1 in',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'IN',
    drawingScaleType: 1,
    defaultDimensionUnit: 'in',
  },
  {
    id: '1in=1ft',
    system: 'imperial',
    label: '1" = 1\' (1:12)',
    pageScaleIn: 1,
    drawingScaleIn: 12,
    pageScaleFormula: '1 in',
    drawingScaleFormula: '1 ft',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'FT',
    drawingScaleType: 1,
    defaultDimensionUnit: 'ft-in',
  },
  {
    id: '1/2in=1ft',
    system: 'imperial',
    label: '1/2" = 1\' (1:24)',
    pageScaleIn: 0.5,
    drawingScaleIn: 12,
    pageScaleFormula: '0.5 in',
    drawingScaleFormula: '1 ft',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'FT',
    drawingScaleType: 1,
    defaultDimensionUnit: 'ft-in',
  },
  {
    id: '1/4in=1ft',
    system: 'imperial',
    label: '1/4" = 1\' (1:48)',
    pageScaleIn: 0.25,
    drawingScaleIn: 12,
    pageScaleFormula: '0.25 in',
    drawingScaleFormula: '1 ft',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'FT',
    drawingScaleType: 1,
    defaultDimensionUnit: 'ft-in',
  },
  {
    id: '1/8in=1ft',
    system: 'imperial',
    label: '1/8" = 1\' (1:96)',
    pageScaleIn: 0.125,
    drawingScaleIn: 12,
    pageScaleFormula: '0.125 in',
    drawingScaleFormula: '1 ft',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'FT',
    drawingScaleType: 1,
    defaultDimensionUnit: 'ft-in',
  },
  {
    id: '1in=10ft',
    system: 'imperial',
    label: '1" = 10\' (1:120)',
    pageScaleIn: 1,
    drawingScaleIn: 120,
    pageScaleFormula: '1 in',
    drawingScaleFormula: '10 ft',
    pageScaleUnit: 'IN',
    drawingScaleUnit: 'FT',
    drawingScaleType: 1,
    defaultDimensionUnit: 'ft',
  },
  // Metric presets
  {
    id: '1:1-metric',
    system: 'metric',
    label: 'Standard (1:1 — cm)',
    pageScaleIn: CM_IN,
    drawingScaleIn: CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '1 cm',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'CM',
    drawingScaleType: 4,
    defaultDimensionUnit: 'cm',
  },
  {
    id: '1:5',
    system: 'metric',
    label: '1:5',
    pageScaleIn: CM_IN,
    drawingScaleIn: 5 * CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '5 cm',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'CM',
    drawingScaleType: 4,
    defaultDimensionUnit: 'cm',
  },
  {
    id: '1:10',
    system: 'metric',
    label: '1:10',
    pageScaleIn: CM_IN,
    drawingScaleIn: 10 * CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '10 cm',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'CM',
    drawingScaleType: 4,
    defaultDimensionUnit: 'cm',
  },
  {
    id: '1:20',
    system: 'metric',
    label: '1:20',
    pageScaleIn: CM_IN,
    drawingScaleIn: 20 * CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '20 cm',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'CM',
    drawingScaleType: 4,
    defaultDimensionUnit: 'cm',
  },
  {
    id: '1:50',
    system: 'metric',
    label: '1:50',
    pageScaleIn: CM_IN,
    drawingScaleIn: 50 * CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '50 cm',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'M',
    drawingScaleType: 4,
    defaultDimensionUnit: 'm',
  },
  {
    id: '1:100',
    system: 'metric',
    label: '1:100 (1 cm = 1 m)',
    pageScaleIn: CM_IN,
    drawingScaleIn: 100 * CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '1 m',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'M',
    drawingScaleType: 4,
    defaultDimensionUnit: 'm',
  },
  {
    id: '1:200',
    system: 'metric',
    label: '1:200 (1 cm = 2 m)',
    pageScaleIn: CM_IN,
    drawingScaleIn: 200 * CM_IN,
    pageScaleFormula: '1 cm',
    drawingScaleFormula: '2 m',
    pageScaleUnit: 'CM',
    drawingScaleUnit: 'M',
    drawingScaleType: 4,
    defaultDimensionUnit: 'm',
  },
];

function readCellNumeric(cell: VCell | undefined, defaultUnit: VisioUnit = 'IN'): number | undefined {
  if (!cell) {
    return undefined;
  }
  if (cell.numericValue !== undefined && Number.isFinite(cell.numericValue)) {
    return cell.numericValue;
  }
  const raw = cell.value.trim();
  if (raw === '') {
    return undefined;
  }
  const parsedNum = Number(raw);
  if (Number.isFinite(parsedNum)) {
    return parsedNum;
  }
  const measured = parseMeasurement(raw, defaultUnit);
  if (Number.isFinite(measured.value)) {
    return measured.value;
  }
  return undefined;
}

function readPageScaleRatio(page: VPage): number {
  const pageScale = readCellNumeric(resolvePageCell(page, 'PageScale')?.cell, 'IN') ?? 1;
  const drawingScale = readCellNumeric(resolvePageCell(page, 'DrawingScale')?.cell, 'IN') ?? 1;
  if (!Number.isFinite(pageScale) || Math.abs(pageScale) < EPSILON) {
    return 1;
  }
  if (!Number.isFinite(drawingScale) || drawingScale <= 0 || pageScale <= 0) {
    return 1;
  }
  return drawingScale / pageScale;
}

/** Detect whether a page uses imperial or metric drawing units. */
export function detectPageMeasurementSystem(page: VPage): MeasurementSystem {
  const unit = page.sheet.cells.DrawingScale?.unit?.trim().toUpperCase();
  if (unit && METRIC_UNITS.has(unit)) {
    return 'metric';
  }
  const scaleTypeRaw = readCellNumeric(resolvePageCell(page, 'DrawingScaleType')?.cell, 'NUM');
  if (scaleTypeRaw !== undefined && Math.round(scaleTypeRaw) === 4) {
    return 'metric';
  }
  return 'imperial';
}

/** Match a page's current scale configuration to one of `DRAWING_SCALE_PRESETS`. */
export function matchDrawingScalePreset(page: VPage): DrawingScalePreset | null {
  const system = detectPageMeasurementSystem(page);
  const ratio = readPageScaleRatio(page);
  const pageDrawingUnit = page.sheet.cells.DrawingScale?.unit?.trim().toUpperCase();

  let ratioMatch: DrawingScalePreset | null = null;
  for (const preset of DRAWING_SCALE_PRESETS) {
    if (preset.system !== system) {
      continue;
    }
    const presetRatio = preset.drawingScaleIn / preset.pageScaleIn;
    const relDiff = Math.abs(ratio - presetRatio) / Math.max(Math.abs(presetRatio), 1e-9);
    if (relDiff <= RATIO_TOLERANCE) {
      if (pageDrawingUnit && pageDrawingUnit === preset.drawingScaleUnit) {
        return preset;
      }
      if (ratioMatch === null) {
        ratioMatch = preset;
      }
    }
  }
  return ratioMatch;
}

/** Determine the default dimensioning unit key for a page based on its scale. */
export function detectPageDefaultDimensionUnit(page: VPage): DimensionUnitKey {
  const preset = matchDrawingScalePreset(page);
  if (preset) {
    return preset.defaultDimensionUnit;
  }
  const ratio = readPageScaleRatio(page);
  if (detectPageMeasurementSystem(page) === 'metric') {
    return ratio >= 25 ? 'm' : 'cm';
  }
  return ratio >= 10 ? 'ft-in' : 'in';
}

/** Compute the ruler unit label and physical page-space inches per unit tick. */
export function detectPageRulerSpec(page: VPage): {
  label: 'in' | 'ft' | 'cm' | 'm';
  inchesPerUnit: number;
} {
  const system = detectPageMeasurementSystem(page);
  const scaleFactor = readPageScaleRatio(page);

  if (system === 'metric') {
    if (scaleFactor >= 25) {
      return { label: 'm', inchesPerUnit: 100 / 2.54 };
    }
    return { label: 'cm', inchesPerUnit: CM_IN };
  }

  if (Math.abs(scaleFactor - 1) > 1e-4 && scaleFactor >= 6) {
    return { label: 'ft', inchesPerUnit: 12 };
  }
  return { label: 'in', inchesPerUnit: 1 };
}

export interface ParsedCustomDrawingScale {
  pageScaleIn: number;
  drawingScaleIn: number;
  pageScaleFormula: string;
  drawingScaleFormula: string;
  pageScaleUnit: VisioUnit;
  drawingScaleUnit: VisioUnit;
  drawingScaleType: number;
  defaultDimensionUnit: DimensionUnitKey;
}

function resolveDefaultDimUnitForScale(
  pageScaleIn: number,
  drawingScaleIn: number,
  drawingUnit: VisioUnit,
): DimensionUnitKey {
  if (METRIC_UNITS.has(drawingUnit)) {
    if (drawingUnit === 'MM') return 'mm';
    if (drawingUnit === 'M') return 'm';
    const ratio = drawingScaleIn / Math.max(pageScaleIn, EPSILON);
    return ratio >= 25 ? 'm' : 'cm';
  }
  if (drawingUnit === 'FT' || drawingUnit === 'F.I') {
    return 'ft-in';
  }
  const ratio = drawingScaleIn / Math.max(pageScaleIn, EPSILON);
  return ratio >= 12 ? 'ft-in' : 'in';
}

function formatScaleSide(inches: number, unit: VisioUnit): string {
  const displayVal = Number(fromInternalUnit(inches, unit).toFixed(6));
  const suffix = getUnitSuffix(unit) || unit.toLowerCase();
  return `${displayVal} ${suffix}`.trim();
}

/** Format a page's current scale as a human-editable equation like "1 in = 25 in". */
export function formatCustomScaleEquation(
  pageScaleIn: number,
  pageScaleUnit: string | undefined,
  drawingScaleIn: number,
  drawingScaleUnit: string | undefined,
  system: MeasurementSystem,
): string {
  const fallbackUnit: VisioUnit = system === 'metric' ? 'CM' : 'IN';
  const normLeft = normalizeUnit(pageScaleUnit);
  const normRight = normalizeUnit(drawingScaleUnit);
  const leftUnit = normLeft && isLengthUnit(normLeft) ? normLeft : fallbackUnit;
  const rightUnit = normRight && isLengthUnit(normRight) ? normRight : fallbackUnit;
  return `${formatScaleSide(pageScaleIn, leftUnit)} = ${formatScaleSide(drawingScaleIn, rightUnit)}`;
}

/**
 * Parse a custom drawing scale equation such as:
 *   "1 in = 25 in"
 *   "1 1/2 inch = 1.25 ft"
 *   "2 cm = 5 m"
 *   "1:25"
 * Returns null if the input is invalid or non-positive.
 */
export function parseCustomDrawingScale(
  input: string,
  system: MeasurementSystem,
): ParsedCustomDrawingScale | null {
  const trimmed = input.trim();
  if (!trimmed) return null;

  const defaultUnit: VisioUnit = system === 'metric' ? 'CM' : 'IN';

  if (trimmed.includes('=')) {
    const parts = trimmed.split('=');
    if (parts.length !== 2) return null;
    const leftRaw = parts[0].trim();
    const rightRaw = parts[1].trim();
    if (!leftRaw || !rightRaw) return null;

    const left = parseMeasurement(leftRaw, defaultUnit);
    const right = parseMeasurement(rightRaw, defaultUnit);
    if (
      !Number.isFinite(left.value) ||
      !Number.isFinite(right.value) ||
      left.value <= 0 ||
      right.value <= 0 ||
      !isLengthUnit(left.unit) ||
      !isLengthUnit(right.unit)
    ) {
      return null;
    }

    const isMetric = METRIC_UNITS.has(left.unit) || METRIC_UNITS.has(right.unit);
    const isOneToOne = Math.abs(right.value / left.value - 1) < 1e-6;
    return {
      pageScaleIn: left.value,
      drawingScaleIn: right.value,
      pageScaleFormula: formatScaleSide(left.value, left.unit),
      drawingScaleFormula: formatScaleSide(right.value, right.unit),
      pageScaleUnit: left.unit,
      drawingScaleUnit: right.unit,
      drawingScaleType: isMetric ? 4 : isOneToOne ? 0 : 1,
      defaultDimensionUnit: resolveDefaultDimUnitForScale(left.value, right.value, right.unit),
    };
  }

  if (trimmed.includes(':')) {
    const parts = trimmed.split(':');
    if (parts.length !== 2) return null;
    const leftNum = Number(parts[0].trim());
    const rightNum = Number(parts[1].trim());
    if (!Number.isFinite(leftNum) || !Number.isFinite(rightNum) || leftNum <= 0 || rightNum <= 0) {
      return null;
    }
    const left = parseMeasurement(`${leftNum} ${getUnitSuffix(defaultUnit)}`, defaultUnit);
    const right = parseMeasurement(`${rightNum} ${getUnitSuffix(defaultUnit)}`, defaultUnit);
    const isMetric = METRIC_UNITS.has(defaultUnit);
    const isOneToOne = Math.abs(right.value / left.value - 1) < 1e-6;
    return {
      pageScaleIn: left.value,
      drawingScaleIn: right.value,
      pageScaleFormula: formatScaleSide(left.value, defaultUnit),
      drawingScaleFormula: formatScaleSide(right.value, defaultUnit),
      pageScaleUnit: defaultUnit,
      drawingScaleUnit: defaultUnit,
      drawingScaleType: isMetric ? 4 : isOneToOne ? 0 : 1,
      defaultDimensionUnit: resolveDefaultDimUnitForScale(left.value, right.value, defaultUnit),
    };
  }

  return null;
}
