import { describe, expect, it } from 'vitest';
import {
  SCREEN_DPI,
  VISIO_EPOCH_UTC_MS,
  computeDynamicGrid,
  dateToVisioSerial,
  formatMeasurement,
  formatVisioFieldValue,
  fromInternalUnit,
  getUnitCategory,
  getUnitSuffix,
  isAngleUnit,
  isLengthUnit,
  normalizeUnit,
  parseMeasurement,
  screenToVisio,
  toInternalUnit,
  visioSerialToDate,
  visioToScreen,
} from './units';

describe('Visio Units & Coordinate Transforms', () => {
  it('converts metric and imperial lengths accurately to inches', () => {
    expect(toInternalUnit(25.4, 'MM')).toBeCloseTo(1, 6);
    expect(toInternalUnit(2.54, 'CM')).toBeCloseTo(1, 6);
    expect(toInternalUnit(1, 'FT')).toBeCloseTo(12, 6);
    expect(toInternalUnit(72, 'PT')).toBeCloseTo(1, 6);
    expect(fromInternalUnit(1, 'MM')).toBeCloseTo(25.4, 6);
  });

  it('converts all supported length units including typography and F.I', () => {
    expect(toInternalUnit(2, 'IN')).toBeCloseTo(2, 6);
    expect(toInternalUnit(1, 'F.I')).toBeCloseTo(12, 6);
    expect(fromInternalUnit(30, 'F.I')).toBeCloseTo(2.5, 6);
    expect(toInternalUnit(1, 'YD')).toBeCloseTo(36, 6);
    expect(toInternalUnit(1, 'MI')).toBeCloseTo(63360, 6);
    expect(toInternalUnit(1, 'M')).toBeCloseTo(100 / 2.54, 6);
    expect(toInternalUnit(1, 'KM')).toBeCloseTo(100000 / 2.54, 6);
    expect(toInternalUnit(6, 'P')).toBeCloseTo(1, 6);
    expect(toInternalUnit(1, 'DIDOT')).toBeCloseTo(0.376 / 25.4, 6);
    expect(toInternalUnit(1, 'CICERO')).toBeCloseTo((12 * 0.376) / 25.4, 6);

    // Round-trip every length unit
    for (const unit of ['IN', 'FT', 'F.I', 'YD', 'MI', 'MM', 'CM', 'M', 'KM', 'PT', 'P', 'DIDOT', 'CICERO'] as const) {
      const internal = toInternalUnit(3.75, unit);
      expect(fromInternalUnit(internal, unit)).toBeCloseTo(3.75, 6);
    }
  });

  it('converts degrees and radians accurately', () => {
    expect(toInternalUnit(180, 'DEG')).toBeCloseTo(Math.PI, 6);
    expect(fromInternalUnit(Math.PI / 2, 'DEG')).toBeCloseTo(90, 6);
    expect(toInternalUnit(1.25, 'RAD')).toBeCloseTo(1.25, 6);
  });

  it('supports drawing-relative units DL and DA with custom options', () => {
    // Defaults: DL -> IN, DA -> DEG
    expect(toInternalUnit(2, 'DL')).toBeCloseTo(2, 6);
    expect(toInternalUnit(90, 'DA')).toBeCloseTo(Math.PI / 2, 6);
    expect(formatMeasurement(2, 'DL')).toBe('2 in');
    expect(formatMeasurement(Math.PI / 2, 'DA')).toBe('90 deg');

    // Custom drawing units
    const opts = { drawingLengthUnit: 'MM' as const, drawingAngleUnit: 'RAD' as const };
    expect(toInternalUnit(25.4, 'DL', opts)).toBeCloseTo(1, 6);
    expect(fromInternalUnit(1, 'DL', opts)).toBeCloseTo(25.4, 6);
    expect(toInternalUnit(Math.PI, 'DA', opts)).toBeCloseTo(Math.PI, 6);
    expect(formatMeasurement(2, 'DL', opts)).toBe('50.8 mm');
    expect(formatMeasurement(Math.PI, 'DA', { ...opts, precision: 2 })).toBe('3.14 rad');
  });

  it('round-trips Visio Y-up inches and screen Y-down pixels', () => {
    const pageHeight = 11; // US Letter portrait
    const screen = visioToScreen(4.25, 5.5, pageHeight, 1.5);
    const back = screenToVisio(screen.x, screen.y, pageHeight, 1.5);
    expect(back.x).toBeCloseTo(4.25, 6);
    expect(back.y).toBeCloseTo(5.5, 6);
  });

  it('parses user measurement inputs with unit suffixes', () => {
    const m1 = parseMeasurement('50.8 mm');
    expect(m1.unit).toBe('MM');
    expect(m1.value).toBeCloseTo(2, 6);

    const m2 = parseMeasurement('90°', 'DEG');
    expect(m2.unit).toBe('DEG');
    expect(m2.value).toBeCloseTo(Math.PI / 2, 6);
  });

  it('handles percentage (%) and PER conversions, parsing, and formatting', () => {
    expect(toInternalUnit(50, '%')).toBeCloseTo(0.5, 6);
    expect(toInternalUnit(25, 'PER')).toBeCloseTo(0.25, 6);
    expect(fromInternalUnit(0.75, 'PER')).toBeCloseTo(75, 6);
    expect(parseMeasurement('37.5%')).toEqual({ value: 0.375, unit: 'PER' });
    expect(parseMeasurement('12.5 per')).toEqual({ value: 0.125, unit: 'PER' });
    expect(formatMeasurement(0.5, 'PER')).toBe('50%');
    expect(formatMeasurement(0.1234, '%', { precision: 1 })).toBe('12.3%');
  });

  it('parses and formats compound Feet & Inches (F.I) accurately', () => {
    expect(parseMeasurement(`3' 6"`)).toEqual({ value: 42, unit: 'F.I' });
    expect(parseMeasurement(`3'6"`)).toEqual({ value: 42, unit: 'F.I' });
    expect(parseMeasurement(`-2' 6"`)).toEqual({ value: -30, unit: 'F.I' });
    expect(parseMeasurement(`3' 6.5"`)).toEqual({ value: 42.5, unit: 'F.I' });
    expect(parseMeasurement(`3' 6 1/2"`)).toEqual({ value: 42.5, unit: 'F.I' });
    expect(parseMeasurement('3 ft 6 in')).toEqual({ value: 42, unit: 'F.I' });
    expect(parseMeasurement('3 ft. 6 in.')).toEqual({ value: 42, unit: 'F.I' });

    expect(formatMeasurement(42, 'F.I')).toBe(`3' 6"`);
    expect(formatMeasurement(-28.5, 'F.I')).toBe(`-2' 4.5"`);
    expect(formatMeasurement(11.9999, 'F.I', { precision: 2 })).toBe(`1' 0"`);
    expect(formatMeasurement(0, 'F.I')).toBe(`0' 0"`);

    // Round-trip
    const parsed = parseMeasurement(formatMeasurement(53.25, 'F.I'));
    expect(parsed.unit).toBe('F.I');
    expect(parsed.value).toBeCloseTo(53.25, 6);
  });

  it('converts, parses, and formats Visio DATE serial numbers', () => {
    expect(dateToVisioSerial(new Date(VISIO_EPOCH_UTC_MS))).toBe(0);
    expect(dateToVisioSerial(new Date(Date.UTC(2000, 0, 1)))).toBe(36526);
    expect(visioSerialToDate(36526).toISOString()).toBe('2000-01-01T00:00:00.000Z');

    const isoDate = parseMeasurement('2026-12-21');
    expect(isoDate.unit).toBe('DATE');
    expect(formatMeasurement(isoDate.value, 'DATE')).toBe('2026-12-21');

    const isoDateTime = parseMeasurement('2026-12-21T14:30:45Z');
    expect(isoDateTime.unit).toBe('DATE');
    expect(formatMeasurement(isoDateTime.value, 'DATE')).toBe('2026-12-21 14:30:45');

    const usDate = parseMeasurement('1/1/2000');
    expect(usDate.unit).toBe('DATE');
    expect(usDate.value).toBe(36526);

    // Invalid calendar dates must yield NaN
    expect(Number.isNaN(parseMeasurement('2026-02-30').value)).toBe(true);
    expect(Number.isNaN(parseMeasurement('2026-13-01').value)).toBe(true);
    expect(Number.isNaN(parseMeasurement('2/30/2026').value)).toBe(true);
  });

  it('parses and formats Currency (CY) values', () => {
    expect(parseMeasurement('$1,234.56')).toEqual({ value: 1234.56, unit: 'CY' });
    expect(parseMeasurement('-$50.25')).toEqual({ value: -50.25, unit: 'CY' });
    expect(parseMeasurement('$-50.25')).toEqual({ value: -50.25, unit: 'CY' });
    expect(parseMeasurement('€99.95')).toEqual({ value: 99.95, unit: 'CY' });
    expect(parseMeasurement('£42')).toEqual({ value: 42, unit: 'CY' });
    expect(parseMeasurement('¥1000')).toEqual({ value: 1000, unit: 'CY' });
    expect(parseMeasurement('125 cy')).toEqual({ value: 125, unit: 'CY' });

    expect(formatMeasurement(1234.5, 'CY')).toBe('$1,234.50');
    expect(formatMeasurement(-50.25, 'CY')).toBe('-$50.25');
    expect(formatMeasurement(99.9, 'CY', { currencySymbol: '€' })).toBe('€99.90');
    expect(formatMeasurement(0, 'CY')).toBe('$0.00');
  });

  it('parses and formats Duration (DT) while keeping standalone "5 m" as Meters', () => {
    // CRITICAL: standalone "5 m" is Meters, NOT minutes
    const meters = parseMeasurement('5 m');
    expect(meters.unit).toBe('M');
    expect(meters.value).toBeCloseTo(500 / 2.54, 6);

    // Explicit duration units
    expect(parseMeasurement('2 ew.')).toEqual({ value: 14, unit: 'DT' });
    expect(parseMeasurement('1.5 ed.')).toEqual({ value: 1.5, unit: 'DT' });
    expect(parseMeasurement('12 eh.')).toEqual({ value: 0.5, unit: 'DT' });
    expect(parseMeasurement('360 em.')).toEqual({ value: 0.25, unit: 'DT' });
    const es = parseMeasurement('8640 es.');
    expect(es.unit).toBe('DT');
    expect(es.value).toBeCloseTo(0.1, 10);
    const mins = parseMeasurement('5 min');
    expect(mins.unit).toBe('DT');
    expect(mins.value).toBeCloseTo(5 / 1440, 10);
    expect(parseMeasurement('3 dt')).toEqual({ value: 3, unit: 'DT' });

    // Compound durations
    expect(parseMeasurement('1 ed. 12 eh.')).toEqual({ value: 1.5, unit: 'DT' });
    expect(parseMeasurement('-1 ed. 6 eh.')).toEqual({ value: -1.25, unit: 'DT' });
    const dhm = parseMeasurement('2d 6h 30m');
    expect(dhm.unit).toBe('DT');
    expect(dhm.value).toBeCloseTo(2 + 6 / 24 + 30 / 1440, 8);

    // Formatting across sub-units
    expect(formatMeasurement(1.5, 'DT')).toBe('1.5 ed.');
    expect(formatMeasurement(14, 'DT', { durationUnit: 'ew' })).toBe('2 ew.');
    expect(formatMeasurement(0.5, 'DT', { durationUnit: 'eh' })).toBe('12 eh.');
    expect(formatMeasurement(0.25, 'DT', { durationUnit: 'em' })).toBe('360 em.');
    expect(formatMeasurement(1 / 86400, 'DT', { durationUnit: 'es' })).toBe('1 es.');
  });

  it('parses fractional and mixed measurements and rejects zero denominators', () => {
    expect(parseMeasurement('1 1/2 in')).toEqual({ value: 1.5, unit: 'IN' });
    expect(parseMeasurement('-2 3/8"')).toEqual({ value: -2.375, unit: 'IN' });
    const threeQuarterFt = parseMeasurement('3/4 ft');
    expect(threeQuarterFt.unit).toBe('FT');
    expect(threeQuarterFt.value).toBeCloseTo(9, 6);
    expect(Number.isNaN(parseMeasurement('1/0 in').value)).toBe(true);
    expect(Number.isNaN(parseMeasurement('2 1/0 in').value)).toBe(true);
  });

  it('provides accurate unit inspection helpers and edge-case formatting', () => {
    expect(normalizeUnit('mm')).toBe('MM');
    expect(normalizeUnit('%')).toBe('PER');
    expect(normalizeUnit('pica')).toBe('P');
    expect(normalizeUnit('ed.')).toBe('DT');
    expect(normalizeUnit('unknown_unit')).toBeUndefined();

    expect(getUnitCategory('IN')).toBe('length');
    expect(getUnitCategory('DL')).toBe('length');
    expect(getUnitCategory('DEG')).toBe('angle');
    expect(getUnitCategory('DA')).toBe('angle');
    expect(getUnitCategory('%')).toBe('percentage');
    expect(getUnitCategory('DT')).toBe('duration');
    expect(getUnitCategory('DATE')).toBe('date');
    expect(getUnitCategory('CY')).toBe('currency');
    expect(getUnitCategory('NUM')).toBe('scalar');
    expect(getUnitCategory('STR')).toBe('string');
    expect(getUnitCategory('BOOL')).toBe('boolean');
    expect(getUnitCategory('COLOR')).toBe('color');

    expect(isLengthUnit('CM')).toBe(true);
    expect(isLengthUnit('DEG')).toBe(false);
    expect(isAngleUnit('RAD')).toBe(true);
    expect(isAngleUnit('IN')).toBe(false);

    expect(getUnitSuffix('MM')).toBe('mm');
    expect(getUnitSuffix('PER')).toBe('%');
    expect(getUnitSuffix('DT', { durationUnit: 'eh' })).toBe('eh.');
    expect(getUnitSuffix('DL', { drawingLengthUnit: 'CM' })).toBe('cm');
    expect(getUnitSuffix('DA', { drawingAngleUnit: 'RAD' })).toBe('rad');

    // -0 suppression and non-finite guards
    expect(formatMeasurement(-1e-9, 'IN', { precision: 4 })).toBe('0 in');
    expect(formatMeasurement(-1e-9, 'NUM', { precision: 2 })).toBe('0');
    expect(formatMeasurement(Number.NaN, 'IN')).toBe('');
    expect(formatMeasurement(Number.POSITIVE_INFINITY, 'CY')).toBe('');
    expect(formatMeasurement(2.5, 'IN', { includeUnit: false })).toBe('2.5');
    expect(formatMeasurement(4.25, 'NUM')).toBe('4.25');

    // Unknown suffix & empty input
    expect(Number.isNaN(parseMeasurement('').value)).toBe(true);
    expect(Number.isNaN(parseMeasurement('12 parsecs').value)).toBe(true);
  });

  it('computes zoom-adaptive dynamic grid specs across the Visio inch ladder', () => {
    const cases: Array<{ zoom: number; expectedMinorIn: number }> = [
      { zoom: 4.0, expectedMinorIn: 1 / 16 },
      { zoom: 2.0, expectedMinorIn: 1 / 8 },
      { zoom: 1.0, expectedMinorIn: 1 / 4 },
      { zoom: 0.5, expectedMinorIn: 1 / 2 },
      { zoom: 0.25, expectedMinorIn: 1 },
      { zoom: 0.1, expectedMinorIn: 2 },
    ];

    for (const { zoom, expectedMinorIn } of cases) {
      const spec = computeDynamicGrid(zoom);
      expect(spec.minorStepIn).toBeCloseTo(expectedMinorIn, 10);
      expect(spec.subdivisionsPerMajor).toBe(4);
      expect(spec.majorStepIn).toBeCloseTo(4 * spec.minorStepIn, 10);
      expect(spec.minorStepPx).toBeCloseTo(spec.minorStepIn * SCREEN_DPI * zoom, 10);
      expect(spec.majorStepPx).toBeCloseTo(spec.majorStepIn * SCREEN_DPI * zoom, 10);
      expect(spec.minorStepPx).toBeGreaterThanOrEqual(14);
    }

    // Custom minMinorPx threshold
    const tighter = computeDynamicGrid(1.0, { minMinorPx: 25 });
    expect(tighter.minorStepIn).toBeCloseTo(1 / 2, 10);
    expect(tighter.majorStepIn).toBeCloseTo(2, 10);
    expect(tighter.minorStepPx).toBeCloseTo(48, 10);

    const finer = computeDynamicGrid(1.0, { minMinorPx: 10 });
    expect(finer.minorStepIn).toBeCloseTo(1 / 8, 10);
    expect(finer.minorStepPx).toBeCloseTo(12, 10);

    // Clamps zoom <= 0 safely to 0.01 and caps at largest ladder step when needed
    const tinyZoom = computeDynamicGrid(0);
    expect(tinyZoom.minorStepIn).toBeCloseTo(16, 10);
    expect(tinyZoom.minorStepPx).toBeCloseTo(16 * SCREEN_DPI * 0.01, 10);

    const hugeMinPx = computeDynamicGrid(0.01, { minMinorPx: 100 });
    expect(hugeMinPx.minorStepIn).toBe(32);
    expect(hugeMinPx.majorStepIn).toBe(128);
  });

  it('formats Visio date field values deterministically without timezone shifts', () => {
    // UTC ISO datetime with default picture, '@', 'esc(...)', and '{{...}}' wrappers
    expect(formatVisioFieldValue('2026-05-12T13:04:00Z')).toBe('12-May-2026');
    expect(formatVisioFieldValue('2026-05-12T13:04:00Z', '@', 5)).toBe('12-May-2026');
    expect(formatVisioFieldValue('2026-05-12T13:04:00Z', 'esc(0)', 5)).toBe('12-May-2026');
    expect(formatVisioFieldValue('2026-05-12T13:04:00Z', '{{dd-MMM-YYyy}}')).toBe('12-May-2026');

    // Timezone offset converts to UTC components
    expect(formatVisioFieldValue('2026-05-12T23:30:00-02:00', '{{dd-MMM-yyyy HH:mm}}')).toBe(
      '13-May-2026 01:30',
    );

    // Naive ISO strings use direct regex capture (never shift with local TZ)
    expect(formatVisioFieldValue('2025-12-23T08:38:52')).toBe('23-Dec-2025');
    expect(formatVisioFieldValue('2025-12-23')).toBe('23-Dec-2025');
    expect(formatVisioFieldValue('2025-12-23T08:38:52', 'yyyy-MM-dd HH:mm:ss')).toBe(
      '2025-12-23 08:38:52',
    );

    // Numeric Visio serial dates
    const serial = dateToVisioSerial(new Date(Date.UTC(2026, 4, 12)));
    expect(formatVisioFieldValue(String(serial), undefined, 5)).toBe('12-May-2026');
    expect(formatVisioFieldValue(String(serial), '{{dd-MMM-YYyy}}', undefined, 'DATE')).toBe(
      '12-May-2026',
    );

    // Full month, 2-digit year, single-digit month/day, and no double-replacement on May/Dec
    expect(formatVisioFieldValue('2026-01-05', 'MMMM d, yyyy')).toBe('January 5, 2026');
    expect(formatVisioFieldValue('2026-01-05', 'M/d/yy')).toBe('1/5/26');
    expect(formatVisioFieldValue('2026-05-03', 'dd-MMM-yyyy')).toBe('03-May-2026');
    expect(formatVisioFieldValue('2026-12-09', 'MMM D, YY')).toBe('Dec 9, 26');

    // Non-date values and unparseable values remain unchanged
    expect(formatVisioFieldValue('Rack-A1')).toBe('Rack-A1');
    expect(formatVisioFieldValue('42')).toBe('42');
    expect(formatVisioFieldValue(String(serial))).toBe(String(serial));
    expect(formatVisioFieldValue('not-a-date', undefined, 5)).toBe('not-a-date');
    expect(formatVisioFieldValue('2026-02-30', undefined, 5)).toBe('2026-02-30');
  });
});
