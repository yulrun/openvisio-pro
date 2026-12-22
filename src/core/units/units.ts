import type { VisioUnit } from '@/types/visio';

/**
 * Visio uses INCHES (IN) as its internal length unit, RADIANS (RAD) as its internal
 * angle unit, DAYS as its internal duration unit, and OLE Automation serial days since
 * 1899-12-30T00:00:00Z for dates.
 */
export const SCREEN_DPI = 96;
export const MS_PER_DAY = 86_400_000;
export const VISIO_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);

export type VisioUnitCategory =
  | 'length'
  | 'angle'
  | 'percentage'
  | 'duration'
  | 'date'
  | 'currency'
  | 'scalar'
  | 'string'
  | 'boolean'
  | 'color';

export type DurationSubUnit = 'ew' | 'ed' | 'eh' | 'em' | 'es';

export interface UnitConversionOptions {
  drawingLengthUnit?: VisioUnit;
  drawingAngleUnit?: VisioUnit;
}

export interface FormatMeasurementOptions extends UnitConversionOptions {
  precision?: number;
  trimTrailingZeros?: boolean;
  currencySymbol?: string;
  durationUnit?: DurationSubUnit;
  includeUnit?: boolean;
}

export interface ParsedMeasurement {
  value: number;
  unit: VisioUnit;
}

export interface DynamicGridSpec {
  minorStepIn: number;
  majorStepIn: number;
  minorStepPx: number;
  majorStepPx: number;
  subdivisionsPerMajor: number;
}

const DYNAMIC_GRID_LADDER_IN: readonly number[] = [
  1 / 32,
  1 / 16,
  1 / 8,
  1 / 4,
  1 / 2,
  1,
  2,
  4,
  8,
  16,
  32,
];

const SCALED_GRID_LADDER_IN: readonly number[] = [
  ...DYNAMIC_GRID_LADDER_IN,
  64,
  128,
  256,
  512,
  1024,
  2048,
  4096,
];

/**
 * Compute zoom-adaptive Visio dynamic grid spacing in inches and screen pixels.
 * Picks the smallest ladder step where `step * SCREEN_DPI * zoom >= minMinorPx`.
 * When `scaleWithDrawing` is true, ladder steps are evaluated in drawing-scale
 * inches and converted back to page inches so grid lines & snapping match the
 * active drawing scale ratio.
 */
export function computeDynamicGrid(
  zoom: number,
  options?: {
    pageScale?: number;
    drawingScale?: number;
    minMinorPx?: number;
    scaleWithDrawing?: boolean;
  },
): DynamicGridSpec {
  const safeZoom = Number.isFinite(zoom) ? Math.max(0.01, zoom) : 0.01;
  const minMinorPx = options?.minMinorPx ?? 14;
  const pxPerInch = SCREEN_DPI * safeZoom;
  const subdivisionsPerMajor = 4;

  const pageScale = options?.pageScale ?? 1;
  const drawingScale = options?.drawingScale ?? 1;
  const useScaled =
    Boolean(options?.scaleWithDrawing) &&
    Number.isFinite(pageScale) &&
    Number.isFinite(drawingScale) &&
    pageScale > 0 &&
    drawingScale > 0;
  const scaleFactor = useScaled ? drawingScale / pageScale : 1;
  const ladder = useScaled ? SCALED_GRID_LADDER_IN : DYNAMIC_GRID_LADDER_IN;

  const pxPerDrawingInch = pxPerInch / scaleFactor;
  let drawingStepIn = ladder[ladder.length - 1];
  for (const step of ladder) {
    if (step * pxPerDrawingInch >= minMinorPx) {
      drawingStepIn = step;
      break;
    }
  }

  const minorStepIn = drawingStepIn / scaleFactor;
  const majorStepIn = minorStepIn * subdivisionsPerMajor;
  return {
    minorStepIn,
    majorStepIn,
    minorStepPx: minorStepIn * pxPerInch,
    majorStepPx: majorStepIn * pxPerInch,
    subdivisionsPerMajor,
  };
}

const LENGTH_TO_INCHES: Record<string, number> = {
  IN: 1,
  FT: 12,
  'F.I': 12,
  YD: 36,
  MI: 63360,
  MM: 1 / 25.4,
  CM: 1 / 2.54,
  M: 100 / 2.54,
  KM: 100000 / 2.54,
  PT: 1 / 72,
  P: 1 / 6,
  DIDOT: 0.376 / 25.4,
  CICERO: (12 * 0.376) / 25.4,
};

const ANGLE_TO_RADIANS: Record<string, number> = {
  RAD: 1,
  DEG: Math.PI / 180,
};

const DURATION_TO_DAYS: Record<DurationSubUnit, number> = {
  ew: 7,
  ed: 1,
  eh: 1 / 24,
  em: 1 / 1440,
  es: 1 / 86400,
};

const UNIT_ALIAS_MAP: Record<string, VisioUnit> = {
  IN: 'IN',
  'IN.': 'IN',
  INCH: 'IN',
  INCHES: 'IN',
  '"': 'IN',
  FT: 'FT',
  'FT.': 'FT',
  FOOT: 'FT',
  FEET: 'FT',
  "'": 'FT',
  'F.I': 'F.I',
  'F.I.': 'F.I',
  FI: 'F.I',
  YD: 'YD',
  'YD.': 'YD',
  YARD: 'YD',
  YARDS: 'YD',
  MI: 'MI',
  'MI.': 'MI',
  MILE: 'MI',
  MILES: 'MI',
  MM: 'MM',
  'MM.': 'MM',
  MILLIMETER: 'MM',
  MILLIMETERS: 'MM',
  MILLIMETRE: 'MM',
  MILLIMETRES: 'MM',
  CM: 'CM',
  'CM.': 'CM',
  CENTIMETER: 'CM',
  CENTIMETERS: 'CM',
  CENTIMETRE: 'CM',
  CENTIMETRES: 'CM',
  M: 'M',
  'M.': 'M',
  METER: 'M',
  METERS: 'M',
  METRE: 'M',
  METRES: 'M',
  KM: 'KM',
  'KM.': 'KM',
  KILOMETER: 'KM',
  KILOMETERS: 'KM',
  PT: 'PT',
  'PT.': 'PT',
  P: 'P',
  PICA: 'P',
  PICAS: 'P',
  DIDOT: 'DIDOT',
  DD: 'DIDOT',
  CICERO: 'CICERO',
  CC: 'CICERO',
  DL: 'DL',
  DEG: 'DEG',
  'DEG.': 'DEG',
  '°': 'DEG',
  RAD: 'RAD',
  'RAD.': 'RAD',
  DA: 'DA',
  '%': 'PER',
  PER: 'PER',
  PCT: 'PER',
  NUM: 'NUM',
  STR: 'STR',
  BOOL: 'BOOL',
  DATE: 'DATE',
  CY: 'CY',
  USD: 'CY',
  DT: 'DT',
  EW: 'DT',
  'EW.': 'DT',
  'E.W': 'DT',
  ED: 'DT',
  'ED.': 'DT',
  'E.D': 'DT',
  EH: 'DT',
  'EH.': 'DT',
  'E.H': 'DT',
  EM: 'DT',
  'EM.': 'DT',
  'E.M': 'DT',
  ES: 'DT',
  'ES.': 'DT',
  'E.S': 'DT',
  COLOR: 'COLOR',
};

const SUFFIX_DISPLAY_MAP: Record<string, string> = {
  IN: 'in',
  FT: 'ft',
  'F.I': 'ft in',
  YD: 'yd',
  MI: 'mi',
  MM: 'mm',
  CM: 'cm',
  M: 'm',
  KM: 'km',
  PT: 'pt',
  P: 'p',
  DIDOT: 'didot',
  CICERO: 'cicero',
  DEG: 'deg',
  RAD: 'rad',
  PER: '%',
};

/** Normalize a raw Visio unit code or alias into a canonical VisioUnit. */
export function normalizeUnit(unit?: string): VisioUnit | undefined {
  if (!unit) return undefined;
  const cleaned = unit.trim().toUpperCase();
  return UNIT_ALIAS_MAP[cleaned];
}

function resolveConcreteUnit(
  unit: VisioUnit | string | undefined,
  options?: UnitConversionOptions,
): VisioUnit | undefined {
  const normalized = normalizeUnit(unit);
  if (normalized === 'DL') {
    const drawingLen = options?.drawingLengthUnit ? normalizeUnit(options.drawingLengthUnit) : undefined;
    return drawingLen && drawingLen !== 'DL' ? drawingLen : 'IN';
  }
  if (normalized === 'DA') {
    const drawingAng = options?.drawingAngleUnit ? normalizeUnit(options.drawingAngleUnit) : undefined;
    return drawingAng && drawingAng !== 'DA' ? drawingAng : 'DEG';
  }
  return normalized;
}

/** Return the semantic category for a Visio unit code. */
export function getUnitCategory(unit?: VisioUnit | string): VisioUnitCategory {
  const u = normalizeUnit(unit);
  if (!u) return 'scalar';
  if (u === 'DL' || u in LENGTH_TO_INCHES) return 'length';
  if (u === 'DA' || u in ANGLE_TO_RADIANS) return 'angle';
  if (u === 'PER') return 'percentage';
  if (u === 'DT') return 'duration';
  if (u === 'DATE') return 'date';
  if (u === 'CY') return 'currency';
  if (u === 'STR') return 'string';
  if (u === 'BOOL') return 'boolean';
  if (u === 'COLOR') return 'color';
  return 'scalar';
}

export function isLengthUnit(unit?: VisioUnit | string): boolean {
  return getUnitCategory(unit) === 'length';
}

export function isAngleUnit(unit?: VisioUnit | string): boolean {
  return getUnitCategory(unit) === 'angle';
}

/** Return the human-readable display suffix for a Visio unit. */
export function getUnitSuffix(
  unit: VisioUnit | string,
  options?: Pick<FormatMeasurementOptions, 'drawingLengthUnit' | 'drawingAngleUnit' | 'durationUnit'>,
): string {
  const raw = normalizeUnit(unit);
  if (raw === 'DT') {
    return `${options?.durationUnit ?? 'ed'}.`;
  }
  if (raw === 'F.I') {
    return '';
  }
  const resolved = resolveConcreteUnit(raw ?? unit, options);
  if (!resolved) return '';
  if (resolved === 'DT') return `${options?.durationUnit ?? 'ed'}.`;
  return SUFFIX_DISPLAY_MAP[resolved] ?? '';
}

/** Convert a JavaScript Date into a Visio/OLE Automation serial day number. */
export function dateToVisioSerial(date: Date): number {
  return (date.getTime() - VISIO_EPOCH_UTC_MS) / MS_PER_DAY;
}

/** Convert a Visio/OLE Automation serial day number into a JavaScript Date (UTC). */
export function visioSerialToDate(serial: number): Date {
  return new Date(Math.round(VISIO_EPOCH_UTC_MS + serial * MS_PER_DAY));
}

/** Convert a value with a Visio unit into Visio internal base units (IN, RAD, fraction, days, or scalar). */
export function toInternalUnit(
  value: number,
  unit?: VisioUnit | string,
  options?: UnitConversionOptions,
): number {
  if (!unit) return value;
  const resolved = resolveConcreteUnit(unit, options);
  if (!resolved) return value;
  if (resolved in LENGTH_TO_INCHES) return value * LENGTH_TO_INCHES[resolved];
  if (resolved in ANGLE_TO_RADIANS) return value * ANGLE_TO_RADIANS[resolved];
  if (resolved === 'PER') return value / 100;
  return value;
}

/** Convert Visio internal base units (IN, RAD, fraction, days, or scalar) into a display unit value. */
export function fromInternalUnit(
  internalValue: number,
  targetUnit: VisioUnit | string,
  options?: UnitConversionOptions,
): number {
  const resolved = resolveConcreteUnit(targetUnit, options);
  if (!resolved) return internalValue;
  if (resolved in LENGTH_TO_INCHES) return internalValue / LENGTH_TO_INCHES[resolved];
  if (resolved in ANGLE_TO_RADIANS) return internalValue / ANGLE_TO_RADIANS[resolved];
  if (resolved === 'PER') return internalValue * 100;
  return internalValue;
}

function formatNumber(value: number, precision: number, trimTrailingZeros: boolean): string {
  const factor = 10 ** precision;
  let rounded = Math.round(value * factor) / factor;
  if (Object.is(rounded, -0) || rounded === 0) rounded = 0;
  let text = rounded.toFixed(precision);
  if (trimTrailingZeros && precision > 0) {
    text = text.replace(/\.?0+$/, '');
  }
  return text === '-0' ? '0' : text;
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function pad4(n: number): string {
  return String(n).padStart(4, '0');
}

function addThousandsSeparators(numStr: string): string {
  const [intPart, fracPart] = numStr.split('.');
  const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return fracPart !== undefined ? `${withCommas}.${fracPart}` : withCommas;
}

/** Format a Visio internal base value for display in the given unit. */
export function formatMeasurement(
  internalValue: number,
  unit: VisioUnit | string = 'IN',
  options?: FormatMeasurementOptions,
): string {
  if (!Number.isFinite(internalValue)) return '';

  const normalized = normalizeUnit(unit) ?? 'NUM';
  const precision = options?.precision ?? (normalized === 'CY' ? 2 : 4);
  const trim = options?.trimTrailingZeros ?? normalized !== 'CY';
  const includeUnit = options?.includeUnit ?? true;

  if (normalized === 'DATE') {
    const date = visioSerialToDate(internalValue);
    const yyyy = pad4(date.getUTCFullYear());
    const mm = pad2(date.getUTCMonth() + 1);
    const dd = pad2(date.getUTCDate());
    const hh = date.getUTCHours();
    const min = date.getUTCMinutes();
    const sec = date.getUTCSeconds();
    const ms = date.getUTCMilliseconds();
    const msInDay = ((hh * 60 + min) * 60 + sec) * 1000 + ms;
    const isMidnight = msInDay < 500 || MS_PER_DAY - msInDay < 500;
    if (isMidnight) {
      // Round forward one day if within 0.5s of the next midnight.
      const snapped = MS_PER_DAY - msInDay < 500 ? new Date(date.getTime() + 1000) : date;
      return `${pad4(snapped.getUTCFullYear())}-${pad2(snapped.getUTCMonth() + 1)}-${pad2(snapped.getUTCDate())}`;
    }
    return `${yyyy}-${mm}-${dd} ${pad2(hh)}:${pad2(min)}:${pad2(sec)}`;
  }

  if (normalized === 'CY') {
    const symbol = options?.currencySymbol ?? '$';
    const factor = 10 ** precision;
    const rounded = Math.round(internalValue * factor) / factor;
    const isNegative = rounded < 0;
    const absStr = formatNumber(Math.abs(rounded), precision, trim);
    const formatted = addThousandsSeparators(absStr);
    if (!includeUnit) return `${isNegative ? '-' : ''}${formatted}`;
    return `${isNegative ? '-' : ''}${symbol}${formatted}`;
  }

  if (normalized === 'DT') {
    const durUnit: DurationSubUnit = options?.durationUnit ?? 'ed';
    const displayValue = internalValue / DURATION_TO_DAYS[durUnit];
    const numStr = formatNumber(displayValue, precision, trim);
    return includeUnit ? `${numStr} ${durUnit}.` : numStr;
  }

  if (normalized === 'F.I') {
    const factor = 10 ** precision;
    const isNegative = internalValue < 0 && Math.abs(Math.round(internalValue * factor)) > 0;
    const absInches = Math.abs(internalValue);
    let feet = Math.floor(absInches / 12);
    let remInches = Math.round((absInches - feet * 12) * factor) / factor;
    if (remInches >= 12) {
      feet += 1;
      remInches = 0;
    }
    const inchesStr = formatNumber(remInches, precision, trim);
    if (!includeUnit) {
      return formatNumber(internalValue / 12, precision, trim);
    }
    const sign = isNegative ? '-' : '';
    return `${sign}${feet}' ${inchesStr}"`;
  }

  const resolved = resolveConcreteUnit(normalized, options) ?? 'NUM';
  const displayValue = fromInternalUnit(internalValue, resolved, options);
  const numStr = formatNumber(displayValue, precision, trim);

  if (!includeUnit || resolved === 'NUM' || resolved === 'STR' || resolved === 'BOOL' || resolved === 'COLOR') {
    return numStr;
  }

  if (resolved === 'PER') {
    return `${numStr}%`;
  }

  const suffix = getUnitSuffix(resolved, options);
  return suffix ? `${numStr} ${suffix}` : numStr;
}

/** Convert Visio page inches (bottom-left Y-up) to SVG/Canvas screen pixels (top-left Y-down). */
export function visioToScreen(
  xInches: number,
  yInches: number,
  pageHeightInches: number,
  zoom = 1,
): { x: number; y: number } {
  const scale = SCREEN_DPI * zoom;
  return {
    x: xInches * scale,
    y: (pageHeightInches - yInches) * scale,
  };
}

/** Convert SVG/Canvas screen pixels (top-left Y-down) to Visio page inches (bottom-left Y-up). */
export function screenToVisio(
  xPx: number,
  yPx: number,
  pageHeightInches: number,
  zoom = 1,
): { x: number; y: number } {
  const scale = SCREEN_DPI * zoom;
  return {
    x: xPx / scale,
    y: pageHeightInches - yPx / scale,
  };
}

function isValidCalendarDateTime(
  year: number,
  month: number,
  day: number,
  hour: number,
  minute: number,
  second: number,
): boolean {
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  if (hour < 0 || hour > 23 || minute < 0 || minute > 59 || second < 0 || second > 59) return false;
  const check = new Date(Date.UTC(year, month - 1, day, hour, minute, second));
  return (
    check.getUTCFullYear() === year &&
    check.getUTCMonth() === month - 1 &&
    check.getUTCDate() === day
  );
}

function tryParseDate(trimmed: string): ParsedMeasurement | null {
  // ISO: YYYY-MM-DD or YYYY-MM-DD[T ]HH:MM(:SS(.sss)?)?(Z)?
  const isoMatch =
    /^(\d{4})-(\d{2})-(\d{2})(?:[T\s](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?Z?)?$/i.exec(trimmed);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    const hour = isoMatch[4] ? Number(isoMatch[4]) : 0;
    const minute = isoMatch[5] ? Number(isoMatch[5]) : 0;
    const second = isoMatch[6] ? Number(isoMatch[6]) : 0;
    const fracSec = isoMatch[7] ? Number(`0.${isoMatch[7]}`) : 0;
    if (!isValidCalendarDateTime(year, month, day, hour, minute, second)) {
      return { value: Number.NaN, unit: 'DATE' };
    }
    const utcMs = Date.UTC(year, month - 1, day, hour, minute, second) + fracSec * 1000;
    return { value: (utcMs - VISIO_EPOCH_UTC_MS) / MS_PER_DAY, unit: 'DATE' };
  }

  // US slash date: M/D/YYYY with optional HH:MM(:SS)?
  const usMatch =
    /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(trimmed);
  if (usMatch) {
    const month = Number(usMatch[1]);
    const day = Number(usMatch[2]);
    const year = Number(usMatch[3]);
    const hour = usMatch[4] ? Number(usMatch[4]) : 0;
    const minute = usMatch[5] ? Number(usMatch[5]) : 0;
    const second = usMatch[6] ? Number(usMatch[6]) : 0;
    if (!isValidCalendarDateTime(year, month, day, hour, minute, second)) {
      return { value: Number.NaN, unit: 'DATE' };
    }
    const utcMs = Date.UTC(year, month - 1, day, hour, minute, second);
    return { value: (utcMs - VISIO_EPOCH_UTC_MS) / MS_PER_DAY, unit: 'DATE' };
  }

  return null;
}

function parseNumericOrFraction(raw: string): number {
  const s = raw.trim();
  // Mixed fraction: "6 1/2"
  const mixed = /^(\d+)\s+(\d+)\s*\/\s*(\d+)$/.exec(s);
  if (mixed) {
    const whole = Number(mixed[1]);
    const num = Number(mixed[2]);
    const den = Number(mixed[3]);
    if (den === 0) return Number.NaN;
    return whole + num / den;
  }
  // Simple fraction: "1/2"
  const frac = /^(\d+)\s*\/\s*(\d+)$/.exec(s);
  if (frac) {
    const num = Number(frac[1]);
    const den = Number(frac[2]);
    if (den === 0) return Number.NaN;
    return num / den;
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : Number.NaN;
}

function tryParseFeetInches(trimmed: string): ParsedMeasurement | null {
  // Forms: 3' 6", 3'6", 3' 6.5", 3' 6 1/2", -2' 4.5", 3 ft 6 in, 3 ft. 6 in.
  const match =
    /^([+-])?\s*(\d+(?:\.\d+)?)\s*(?:'|ft\.?)\s*(\d+(?:\.\d+)?(?:\s+\d+\s*\/\s*\d+)?|\d+\s*\/\s*\d+)\s*(?:"|in\.?)?$/i.exec(
      trimmed,
    );
  if (!match) return null;

  const sign = match[1] === '-' ? -1 : 1;
  const feet = Number(match[2]);
  const inches = parseNumericOrFraction(match[3]);
  if (!Number.isFinite(feet) || !Number.isFinite(inches)) {
    return { value: Number.NaN, unit: 'F.I' };
  }

  return {
    value: sign * (feet * 12 + inches),
    unit: 'F.I',
  };
}

function tryParseCurrency(trimmed: string): ParsedMeasurement | null {
  // Leading symbol: $1,234.56 | -$50.25 | $-50.25 | +$50 | €99.95 | £42 | ¥1000
  const symbolMatch = /^([+-])?\s*[$€£¥]\s*([+-])?\s*(\d[\d,]*(?:\.\d+)?|\.\d+)$/.exec(trimmed);
  if (symbolMatch) {
    if (symbolMatch[1] && symbolMatch[2]) return { value: Number.NaN, unit: 'CY' };
    const sign = symbolMatch[1] === '-' || symbolMatch[2] === '-' ? -1 : 1;
    const rawNum = symbolMatch[3].replace(/,/g, '');
    const value = Number(rawNum);
    return { value: Number.isFinite(value) ? sign * value : Number.NaN, unit: 'CY' };
  }

  // Trailing currency suffix: 1,234.50 cy | -50 usd
  const suffixMatch = /^([+-]?\s*\d[\d,]*(?:\.\d+)?|[+-]?\s*\.\d+)\s*(cy|usd)$/i.exec(trimmed);
  if (suffixMatch) {
    const rawNum = suffixMatch[1].replace(/[\s,]/g, '');
    const value = Number(rawNum);
    return { value: Number.isFinite(value) ? value : Number.NaN, unit: 'CY' };
  }

  return null;
}

const DURATION_TOKEN_MAP: Record<string, DurationSubUnit> = {
  ew: 'ew',
  'ew.': 'ew',
  'e.w': 'ew',
  w: 'ew',
  wk: 'ew',
  wks: 'ew',
  week: 'ew',
  weeks: 'ew',
  ed: 'ed',
  'ed.': 'ed',
  'e.d': 'ed',
  d: 'ed',
  day: 'ed',
  days: 'ed',
  dt: 'ed',
  eh: 'eh',
  'eh.': 'eh',
  'e.h': 'eh',
  h: 'eh',
  hr: 'eh',
  hrs: 'eh',
  hour: 'eh',
  hours: 'eh',
  em: 'em',
  'em.': 'em',
  'e.m': 'em',
  m: 'em',
  min: 'em',
  mins: 'em',
  minute: 'em',
  minutes: 'em',
  es: 'es',
  'es.': 'es',
  'e.s': 'es',
  s: 'es',
  sec: 'es',
  secs: 'es',
  second: 'es',
  seconds: 'es',
};

function tryParseDuration(trimmed: string): ParsedMeasurement | null {
  let sign = 1;
  let body = trimmed;
  const leadingSign = /^([+-])\s*(.+)$/.exec(body);
  if (leadingSign) {
    sign = leadingSign[1] === '-' ? -1 : 1;
    body = leadingSign[2];
  }

  const partRegex = /(\d+(?:\.\d+)?|\.\d+)\s*(e\.[wdhms]|e[wdhms]\.?|weeks?|wks?|wk|days?|hours?|hrs?|hr|minutes?|mins?|min|seconds?|secs?|sec|dt|[wdhms])(?=\s|$|\d)/gi;
  const parts: Array<{ value: number; unit: string }> = [];
  let cursor = 0;

  let match: RegExpExecArray | null;
  while ((match = partRegex.exec(body)) !== null) {
    // Allow only whitespace between matched duration parts.
    if (body.slice(cursor, match.index).trim() !== '') return null;
    parts.push({ value: Number(match[1]), unit: match[2].toLowerCase() });
    cursor = match.index + match[0].length;
  }

  if (parts.length === 0 || body.slice(cursor).trim() !== '') return null;

  // CRITICAL: standalone "5 m" must parse as 5 meters (M), NOT duration minutes.
  if (parts.length === 1 && parts[0].unit === 'm') return null;

  // Validate every token resolves to a duration unit.
  let totalDays = 0;
  for (const part of parts) {
    const durUnit = DURATION_TOKEN_MAP[part.unit];
    if (!durUnit || !Number.isFinite(part.value)) return null;
    totalDays += part.value * DURATION_TO_DAYS[durUnit];
  }

  return {
    value: sign * totalDays,
    unit: 'DT',
  };
}

const MONTH_NAMES_FULL: readonly string[] = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];

const MONTH_NAMES_SHORT: readonly string[] = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
];

interface DateParts {
  year: number;
  month: number;
  day: number;
  hour: number;
  minute: number;
  second: number;
}

function parseFieldDateParts(trimmed: string): DateParts | null {
  // 1. ISO date/time WITH explicit timezone (Z or ±HH:MM / ±HHMM) -> use UTC components
  const tzIsoMatch =
    /^(\d{4})-(\d{2})-(\d{2})[T\s](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})$/i.exec(
      trimmed,
    );
  if (tzIsoMatch) {
    const normalized = trimmed.replace(' ', 'T');
    const parsed = new Date(normalized);
    if (!Number.isFinite(parsed.getTime())) return null;
    return {
      year: parsed.getUTCFullYear(),
      month: parsed.getUTCMonth() + 1,
      day: parsed.getUTCDate(),
      hour: parsed.getUTCHours(),
      minute: parsed.getUTCMinutes(),
      second: parsed.getUTCSeconds(),
    };
  }

  // 2. Naive ISO date or datetime (no timezone) -> direct regex capture to avoid TZ shifts
  const naiveIsoMatch =
    /^(\d{4})-(\d{2})-(\d{2})(?:[T\s](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?$/.exec(trimmed);
  if (naiveIsoMatch) {
    const year = Number(naiveIsoMatch[1]);
    const month = Number(naiveIsoMatch[2]);
    const day = Number(naiveIsoMatch[3]);
    const hour = naiveIsoMatch[4] ? Number(naiveIsoMatch[4]) : 0;
    const minute = naiveIsoMatch[5] ? Number(naiveIsoMatch[5]) : 0;
    const second = naiveIsoMatch[6] ? Number(naiveIsoMatch[6]) : 0;
    if (!isValidCalendarDateTime(year, month, day, hour, minute, second)) return null;
    return { year, month, day, hour, minute, second };
  }

  // 3. Numeric Visio/OLE Automation date serial (positive finite number < 200000) -> UTC
  if (trimmed !== '' && /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(trimmed)) {
    const serial = Number(trimmed);
    if (Number.isFinite(serial) && serial > 0 && serial < 200_000) {
      const date = visioSerialToDate(serial);
      if (!Number.isFinite(date.getTime())) return null;
      return {
        year: date.getUTCFullYear(),
        month: date.getUTCMonth() + 1,
        day: date.getUTCDate(),
        hour: date.getUTCHours(),
        minute: date.getUTCMinutes(),
        second: date.getUTCSeconds(),
      };
    }
  }

  return null;
}

/**
 * Format a Visio text-field (`<fld>`) / Shape Data value according to its optional
 * Visio format picture. Detects and formats date fields deterministically using UTC
 * for timezone-bearing ISO strings and numeric OLE serials, and direct regex capture
 * for naive ISO strings. Non-date values are returned unchanged.
 */
export function formatVisioFieldValue(
  rawValue: string,
  formatPicture?: string,
  fieldType?: number,
  unit?: string,
): string {
  const trimmed = rawValue.trim();
  const strippedPic = formatPicture
    ? formatPicture
        .trim()
        .replace(/^\{\{\s*([\s\S]*?)\s*\}\}$/, '$1')
        .trim()
    : '';

  const isDate =
    fieldType === 5 ||
    unit?.toUpperCase() === 'DATE' ||
    /(?:dd|mmm|yyyy)/i.test(strippedPic) ||
    /^\d{4}-\d{2}-\d{2}(?:[T\s].*)?$/.test(trimmed);

  if (!isDate) return rawValue;

  const parts = parseFieldDateParts(trimmed);
  if (!parts) return rawValue;

  const picture =
    !strippedPic || strippedPic === '@' || /^esc\s*\(/i.test(strippedPic)
      ? 'dd-MMM-yyyy'
      : strippedPic;

  return picture.replace(
    /YYYY|yyyy|YYyy|YY|yy|MMMM|MMM|MM|M|DD|dd|D|d|HH|hh|mm|ss/g,
    (token) => {
      switch (token) {
        case 'YYYY':
        case 'yyyy':
        case 'YYyy':
          return pad4(parts.year);
        case 'YY':
        case 'yy':
          return pad2(parts.year % 100);
        case 'MMMM':
          return MONTH_NAMES_FULL[parts.month - 1] ?? '';
        case 'MMM':
          return MONTH_NAMES_SHORT[parts.month - 1] ?? '';
        case 'MM':
          return pad2(parts.month);
        case 'M':
          return String(parts.month);
        case 'DD':
        case 'dd':
          return pad2(parts.day);
        case 'D':
        case 'd':
          return String(parts.day);
        case 'HH':
        case 'hh':
          return pad2(parts.hour);
        case 'mm':
          return pad2(parts.minute);
        case 'ss':
          return pad2(parts.second);
        default:
          return token;
      }
    },
  );
}

/**
 * Parse a Visio user-entered measurement string (e.g. "2.5 in", "50 mm", "3' 6\"",
 * "1 ed. 12 eh.", "$1,234.56", "2026-12-21", "45 deg") into internal units.
 */
export function parseMeasurement(
  input: string,
  defaultUnit: VisioUnit = 'IN',
  options?: UnitConversionOptions,
): ParsedMeasurement {
  const trimmed = input.trim();
  if (trimmed === '') {
    return { value: Number.NaN, unit: defaultUnit };
  }

  // 1. Dates (ISO / US slash)
  const parsedDate = tryParseDate(trimmed);
  if (parsedDate) return parsedDate;

  // 2. Compound Feet & Inches (e.g. 3' 6", -2' 4 1/2", 3 ft 6 in)
  const parsedFeetInches = tryParseFeetInches(trimmed);
  if (parsedFeetInches) return parsedFeetInches;

  // 3. Currency (e.g. $1,234.56, -$50.25, 125 cy)
  const parsedCurrency = tryParseCurrency(trimmed);
  if (parsedCurrency) return parsedCurrency;

  // 4. Compound & single Durations (e.g. 1 ed. 12 eh., 2d 6h 30m, 15 min)
  // Standalone "5 m" intentionally falls through to length meters.
  const parsedDuration = tryParseDuration(trimmed);
  if (parsedDuration) return parsedDuration;

  // 5. Fractional / mixed numbers with optional unit suffix (e.g. "1 1/2 in", "-2 3/8\"", "3/4 ft")
  const fracMatch =
    /^([+-])?\s*(?:(\d+)\s+)?(\d+)\s*\/\s*(\d+)\s*([a-zA-Z.%°"']*)$/.exec(trimmed);
  if (fracMatch) {
    const sign = fracMatch[1] === '-' ? -1 : 1;
    const whole = fracMatch[2] ? Number(fracMatch[2]) : 0;
    const num = Number(fracMatch[3]);
    const den = Number(fracMatch[4]);
    const rawSuffix = fracMatch[5].trim();
    if (den === 0) return { value: Number.NaN, unit: defaultUnit };
    const resolvedUnit = rawSuffix === '' ? defaultUnit : normalizeUnit(rawSuffix);
    if (!resolvedUnit) return { value: Number.NaN, unit: defaultUnit };
    return {
      value: toInternalUnit(sign * (whole + num / den), resolvedUnit, options),
      unit: resolvedUnit,
    };
  }

  // 6. Standard numeric value + unit suffix (supports scientific notation & commas)
  const match =
    /^([+-]?(?:\d[\d,]*(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)\s*([a-zA-Z.%°"']*)$/i.exec(trimmed);
  if (!match || match[1] === '') {
    return { value: Number.NaN, unit: defaultUnit };
  }

  const rawNum = Number(match[1].replace(/,/g, ''));
  if (!Number.isFinite(rawNum)) {
    return { value: Number.NaN, unit: defaultUnit };
  }

  const rawSuffix = match[2].trim();
  const resolvedUnit = rawSuffix === '' ? defaultUnit : normalizeUnit(rawSuffix);
  if (!resolvedUnit) {
    return { value: Number.NaN, unit: defaultUnit };
  }

  return {
    value: toInternalUnit(rawNum, resolvedUnit, options),
    unit: resolvedUnit,
  };
}
