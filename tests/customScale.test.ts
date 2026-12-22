import { describe, expect, it } from 'vitest';
import {
  DRAWING_SCALE_PRESETS,
  formatCustomScaleEquation,
  matchDrawingScalePreset,
  parseCustomDrawingScale,
} from '@/core/units/drawingScale';
import { computeDynamicGrid } from '@/core/units/units';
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

  it('scales dynamic grid spacing and snap step when scaleWithDrawing is enabled', () => {
    const unscaled = computeDynamicGrid(1.0, {
      pageScale: 1,
      drawingScale: 25,
      scaleWithDrawing: false,
    });
    expect(unscaled.minorStepIn).toBeCloseTo(0.25, 6);

    // At 1 in = 25 in and zoom=1 (96 px/in => 3.84 px/drawing-in), smallest ladder step >= 14px is 4 drawing in = 4/25 = 0.16 page in
    const scaled = computeDynamicGrid(1.0, {
      pageScale: 1,
      drawingScale: 25,
      scaleWithDrawing: true,
    });
    expect(scaled.minorStepIn).toBeCloseTo(4 / 25, 6);
    expect(scaled.majorStepIn).toBeCloseTo(16 / 25, 6);

    const store = useEditorStore.getState();
    expect(store.scaleGridWithDrawing).toBe(false);
    store.setScaleGridWithDrawing(true);
    expect(useEditorStore.getState().scaleGridWithDrawing).toBe(true);
    store.setScaleGridWithDrawing(false);
  });

  it('includes Standard (1:1) and Rack Layouts (1" = 1.5") presets with default grid scaling on Rack Layouts', () => {
    const standard = DRAWING_SCALE_PRESETS.find((p) => p.id === '1:1');
    expect(standard?.label).toBe('Standard (1:1)');

    const rackLayouts = DRAWING_SCALE_PRESETS.find((p) => p.id === 'rack-layouts');
    expect(rackLayouts).toBeDefined();
    expect(rackLayouts!.label).toBe('Rack Layouts (1" = 1.5")');
    expect(rackLayouts!.pageScaleIn).toBe(1);
    expect(rackLayouts!.drawingScaleIn).toBe(1.5);
    expect(rackLayouts!.defaultScaleGridWithDrawing).toBe(true);

    const st = useEditorStore.getState();
    st.newDocument('blank');
    const pid = useEditorStore.getState().activePageId;
    st.updatePageDocumentSetup(pid, {
      pageScaleIn: rackLayouts!.pageScaleIn,
      pageScaleFormula: rackLayouts!.pageScaleFormula,
      pageScaleUnit: rackLayouts!.pageScaleUnit,
      drawingScaleIn: rackLayouts!.drawingScaleIn,
      drawingScaleFormula: rackLayouts!.drawingScaleFormula,
      drawingScaleUnit: rackLayouts!.drawingScaleUnit,
      drawingScaleType: rackLayouts!.drawingScaleType,
    });
    const page = useEditorStore.getState().doc.pages.find((p) => p.id === pid)!;
    expect(matchDrawingScalePreset(page)?.id).toBe('rack-layouts');
  });
});
