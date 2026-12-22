import { describe, expect, it } from 'vitest';
import {
  formatCustomScaleEquation,
  parseCustomDrawingScale,
} from '@/core/units/drawingScale';
import { useEditorStore } from '@/store/useEditorStore';

describe('custom drawing scale parser', () => {
  it('parses "1 in = 25 in"', () => {
    const parsed = parseCustomDrawingScale('1 in = 25 in', 'imperial');
    expect(parsed).not.toBeNull();
    expect(parsed!.pageScaleIn).toBeCloseTo(1, 6);
    expect(parsed!.drawingScaleIn).toBeCloseTo(25, 6);
    expect(parsed!.pageScaleUnit).toBe('IN');
    expect(parsed!.drawingScaleUnit).toBe('IN');
    expect(parsed!.pageScaleFormula).toBe('1 in');
    expect(parsed!.drawingScaleFormula).toBe('25 in');
  });

  it('parses mixed-fraction equations like "1 1/2 inch = 1.25 ft"', () => {
    const parsed = parseCustomDrawingScale('1 1/2 inch = 1.25 ft', 'imperial');
    expect(parsed).not.toBeNull();
    expect(parsed!.pageScaleIn).toBeCloseTo(1.5, 6);
    expect(parsed!.drawingScaleIn).toBeCloseTo(15, 6);
    expect(parsed!.pageScaleUnit).toBe('IN');
    expect(parsed!.drawingScaleUnit).toBe('FT');
    expect(parsed!.defaultDimensionUnit).toBe('ft-in');
  });

  it('parses metric equations and ratio syntax', () => {
    const metric = parseCustomDrawingScale('2 cm = 5 m', 'metric');
    expect(metric).not.toBeNull();
    expect(metric!.drawingScaleType).toBe(4);
    expect(metric!.drawingScaleIn / metric!.pageScaleIn).toBeCloseTo(250, 5);

    const ratio = parseCustomDrawingScale('1:25', 'imperial');
    expect(ratio).not.toBeNull();
    expect(ratio!.pageScaleIn).toBeCloseTo(1, 6);
    expect(ratio!.drawingScaleIn).toBeCloseTo(25, 6);
  });

  it('rejects empty, zero, negative, or malformed equations', () => {
    expect(parseCustomDrawingScale('', 'imperial')).toBeNull();
    expect(parseCustomDrawingScale('0 in = 10 in', 'imperial')).toBeNull();
    expect(parseCustomDrawingScale('1 in = -5 in', 'imperial')).toBeNull();
    expect(parseCustomDrawingScale('1 in = 2 in = 3 in', 'imperial')).toBeNull();
    expect(parseCustomDrawingScale('abc = def', 'imperial')).toBeNull();
  });

  it('formats equations and updates page scale cleanly in the store', () => {
    const st = useEditorStore.getState();
    st.newDocument('blank');
    const pid = useEditorStore.getState().activePageId;
    const parsed = parseCustomDrawingScale('1 1/2 inch = 1.25 ft', 'imperial')!;
    st.updatePageDocumentSetup(pid, {
      pageScaleIn: parsed.pageScaleIn,
      pageScaleFormula: parsed.pageScaleFormula,
      pageScaleUnit: parsed.pageScaleUnit,
      drawingScaleIn: parsed.drawingScaleIn,
      drawingScaleFormula: parsed.drawingScaleFormula,
      drawingScaleUnit: parsed.drawingScaleUnit,
      drawingScaleType: parsed.drawingScaleType,
      syncDimensionUnits: parsed.defaultDimensionUnit,
    });
    const page = useEditorStore.getState().doc.pages.find((p) => p.id === pid)!;
    expect(page.sheet.cells.PageScale?.numericValue).toBeCloseTo(1.5, 6);
    expect(page.sheet.cells.DrawingScale?.numericValue).toBeCloseTo(15, 6);
    expect(
      formatCustomScaleEquation(
        page.sheet.cells.PageScale!.numericValue!,
        page.sheet.cells.PageScale?.unit,
        page.sheet.cells.DrawingScale!.numericValue!,
        page.sheet.cells.DrawingScale?.unit,
        'imperial',
      ),
    ).toBe('1.5 in = 1.25 ft');
  });
});
