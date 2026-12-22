import { describe, expect, it } from 'vitest';
import { createDocument } from '@/core/document/factory';
import {
  exportStencilToVssx,
  getDefaultStencils,
  instantiateMaster,
  loadStencilFromBytes,
  searchStencils,
} from './stencilManager';

describe('Stencil Manager', () => {
  it('loads built-in stencils and searches across masters', () => {
    const stencils = getDefaultStencils();
    expect(stencils.length).toBe(3);

    const calloutHits = searchStencils(stencils, 'brace');
    expect(calloutHits.length).toBeGreaterThanOrEqual(2);
    expect(calloutHits[0].master.name.toLowerCase()).toContain('brace');

    const allHits = searchStencils(stencils, '');
    expect(allHits.length).toBe(stencils.reduce((sum, s) => sum + s.masters.length, 0));
  });

  it('instantiates a master onto a page, registering it in doc.masters', () => {
    const stencils = getDefaultStencils();
    const calloutMaster = stencils
      .flatMap((s) => s.masters)
      .find((m) => m.name === 'Right Brace Callout (})');
    expect(calloutMaster).toBeDefined();

    const doc = createDocument();
    const page = doc.pages[0];

    const first = instantiateMaster(doc, page, calloutMaster!, {
      pinX: 3.5,
      pinY: 6.25,
      text: 'Validate Input',
    });
    expect(first.masterRegistered).toBe(true);
    expect(doc.masters[calloutMaster!.id]).toBeDefined();
    expect(first.shape.masterId).toBe(calloutMaster!.id);
    expect(first.shape.sheet.cells.PinX?.numericValue).toBe(3.5);
    expect(first.shape.sheet.cells.PinY?.numericValue).toBe(6.25);
    expect(first.shape.text?.[0].text).toBe('Validate Input');

    page.shapes.push(first.shape);

    const second = instantiateMaster(doc, page, calloutMaster!, {
      pinX: 6.0,
      pinY: 6.25,
    });
    expect(second.masterRegistered).toBe(false);
    expect(second.shape.id).not.toBe(first.shape.id);
  });

  it('repositions connector master endpoints around the drop pin', () => {
    const stencils = getDefaultStencils();
    const connectorMaster = stencils
      .flatMap((s) => s.masters)
      .find((m) => m.name === 'Dynamic Connector');
    expect(connectorMaster).toBeDefined();

    const doc = createDocument();
    const page = doc.pages[0];
    const placed = instantiateMaster(doc, page, connectorMaster!, {
      pinX: 5,
      pinY: 7,
    });

    const bx = placed.shape.sheet.cells.BeginX?.numericValue ?? 0;
    const by = placed.shape.sheet.cells.BeginY?.numericValue ?? 0;
    const ex = placed.shape.sheet.cells.EndX?.numericValue ?? 0;
    const ey = placed.shape.sheet.cells.EndY?.numericValue ?? 0;
    expect((bx + ex) / 2).toBeCloseTo(5, 6);
    expect((by + ey) / 2).toBeCloseTo(7, 6);
  });

  it('exports a stencil to .vssx and reloads it losslessly', async () => {
    const stencils = getDefaultStencils();
    const callouts = stencils.find((s) => s.title.includes('Callouts'))!;
    expect(callouts).toBeDefined();

    const bytes = await exportStencilToVssx(callouts);
    expect(bytes.byteLength).toBeGreaterThan(200);

    const reloaded = await loadStencilFromBytes(bytes, 'CALLOU_CUSTOM.vssx');
    expect(reloaded.warnings).toEqual([]);
    expect(reloaded.stencil.masters.length).toBe(callouts.masters.length);
    expect(reloaded.stencil.masters.map((m) => m.name)).toEqual(
      callouts.masters.map((m) => m.name),
    );
  });
});
