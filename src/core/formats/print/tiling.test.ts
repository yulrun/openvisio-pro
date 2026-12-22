import { describe, expect, it } from 'vitest';
import { createCell, createPage } from '@/core/document/factory';
import { computePrintTiles, PAPER_SIZES } from './tiling';

describe('PAPER_SIZES', () => {
  it('defines exact dimensions in inches for all 7 standard paper sizes', () => {
    expect(PAPER_SIZES.letter).toEqual({ name: 'Letter', widthIn: 8.5, heightIn: 11 });
    expect(PAPER_SIZES.legal).toEqual({ name: 'Legal', widthIn: 8.5, heightIn: 14 });
    expect(PAPER_SIZES.tabloid).toEqual({ name: 'Tabloid', widthIn: 11, heightIn: 17 });
    expect(PAPER_SIZES.a4).toEqual({ name: 'A4', widthIn: 8.27, heightIn: 11.69 });
    expect(PAPER_SIZES.a3).toEqual({ name: 'A3', widthIn: 11.69, heightIn: 16.54 });
    expect(PAPER_SIZES.archD).toEqual({ name: 'Arch D', widthIn: 24, heightIn: 36 });
    expect(PAPER_SIZES.archE).toEqual({ name: 'Arch E', widthIn: 36, heightIn: 48 });
  });
});

describe('computePrintTiles', () => {
  it('produces a single tile with no breaks for a standard US Letter page', () => {
    const page = createPage({ width: 8.5, height: 11 });
    const plan = computePrintTiles(page, {
      paperSize: 'letter',
      orientation: 'portrait',
      marginLeftIn: 0,
      marginRightIn: 0,
      marginTopIn: 0,
      marginBottomIn: 0,
    });

    expect(plan.cols).toBe(1);
    expect(plan.rows).toBe(1);
    expect(plan.scale).toBeCloseTo(1, 6);
    expect(plan.verticalBreaks).toEqual([]);
    expect(plan.horizontalBreaks).toEqual([]);
    expect(plan.tiles).toHaveLength(1);
    expect(plan.tiles[0]).toEqual({
      row: 0,
      col: 0,
      pageNumber: 1,
      x: 0,
      y: 0,
      width: 8.5,
      height: 11,
      contentX: 0,
      contentY: 0,
      contentWidth: 8.5,
      contentHeight: 11,
    });
  });

  it('tiles a 16x20 page onto a 2x2 grid on Letter portrait with 0.25in margins (Y-up breaks)', () => {
    const page = createPage({ width: 16, height: 20 });
    const plan = computePrintTiles(page, {
      paperSize: 'letter',
      orientation: 'portrait',
      marginLeftIn: 0.25,
      marginRightIn: 0.25,
      marginTopIn: 0.25,
      marginBottomIn: 0.25,
    });

    // Printable = 8.0 x 10.5
    expect(plan.printableWidth).toBeCloseTo(8, 6);
    expect(plan.printableHeight).toBeCloseTo(10.5, 6);
    expect(plan.cols).toBe(2);
    expect(plan.rows).toBe(2);
    expect(plan.tiles).toHaveLength(4);
    expect(plan.verticalBreaks).toEqual([8]);
    expect(plan.horizontalBreaks).toEqual([9.5]);

    // Row 0 is top half (Y: 9.5..20), Row 1 is bottom half (Y: 0..9.5 clipped)
    expect(plan.tiles[0]).toMatchObject({
      row: 0,
      col: 0,
      pageNumber: 1,
      x: 0,
      y: 9.5,
      contentX: 0,
      contentY: 9.5,
      contentWidth: 8,
      contentHeight: 10.5,
    });
    expect(plan.tiles[3]).toMatchObject({
      row: 1,
      col: 1,
      pageNumber: 4,
      x: 8,
      y: -1,
      contentX: 8,
      contentY: 0,
      contentWidth: 8,
      contentHeight: 9.5,
    });
  });

  it('computes uniform aspect-preserving scale when fitToPages is enabled', () => {
    const page = createPage({ width: 22, height: 17 });
    const plan = computePrintTiles(page, {
      paperSize: 'letter',
      orientation: 'landscape', // 11 x 8.5
      marginLeftIn: 0,
      marginRightIn: 0,
      marginTopIn: 0,
      marginBottomIn: 0,
      fitToPages: true,
      fitAcross: 1,
      fitDown: 1,
    });

    expect(plan.cols).toBe(1);
    expect(plan.rows).toBe(1);
    // 11/22 = 0.5, 8.5/17 = 0.5 -> uniform scale = 0.5
    expect(plan.scale).toBeCloseTo(0.5, 6);
    expect(plan.verticalBreaks).toEqual([]);
    expect(plan.horizontalBreaks).toEqual([]);

    // Non-square aspect ratio chooses the limiting dimension
    const tallPage = createPage({ width: 10, height: 40 });
    const fitPlan = computePrintTiles(tallPage, {
      paperSize: 'letter',
      orientation: 'portrait', // 8.5 x 11
      marginLeftIn: 0.25,
      marginRightIn: 0.25,
      marginTopIn: 0.5,
      marginBottomIn: 0.5,
      fitToPages: true,
      fitAcross: 1,
      fitDown: 2,
    });
    // fitW = 8.0 / 10 = 0.8; fitH = 20.0 / 40 = 0.5 -> scale = 0.5
    expect(fitPlan.scale).toBeCloseTo(0.5, 6);
    expect(fitPlan.cols).toBe(1);
    expect(fitPlan.rows).toBe(2);
    expect(fitPlan.horizontalBreaks).toEqual([20]);
  });

  it('reads defaults directly from PageSheet cells including PaperKind, orientation, margins, and fit settings', () => {
    const page = createPage({ width: 17, height: 11 });
    page.sheet.cells.PaperKind = createCell('PaperKind', 3, { unit: 'NUM' }); // Tabloid
    page.sheet.cells.PrintPageOrientation = createCell('PrintPageOrientation', 2, { unit: 'NUM' }); // Landscape
    page.sheet.cells.PageLeftMargin = createCell('PageLeftMargin', 0.5, { unit: 'IN' });
    page.sheet.cells.PageRightMargin = createCell('PageRightMargin', 0.5, { unit: 'IN' });
    page.sheet.cells.PageTopMargin = createCell('PageTopMargin', 0.5, { unit: 'IN' });
    page.sheet.cells.PageBottomMargin = createCell('PageBottomMargin', 0.5, { unit: 'IN' });
    page.sheet.cells.PrintFitOnPages = createCell('PrintFitOnPages', 1, { unit: 'BOOL' });
    page.sheet.cells.PrintPagesAcross = createCell('PrintPagesAcross', 1, { unit: 'NUM' });
    page.sheet.cells.PrintPagesDown = createCell('PrintPagesDown', 1, { unit: 'NUM' });

    const plan = computePrintTiles(page);
    expect(plan.paperWidth).toBe(17);
    expect(plan.paperHeight).toBe(11);
    expect(plan.printableWidth).toBe(16);
    expect(plan.printableHeight).toBe(10);
    expect(plan.cols).toBe(1);
    expect(plan.rows).toBe(1);
    expect(plan.scale).toBeCloseTo(Math.min(16 / 17, 10 / 11), 6);
  });

  it('supports manual scale override and custom paper dimensions', () => {
    const page = createPage({ width: 20, height: 10 });
    const plan = computePrintTiles(page, {
      paperWidthIn: 10,
      paperHeightIn: 10,
      marginLeftIn: 0,
      marginRightIn: 0,
      marginTopIn: 0,
      marginBottomIn: 0,
      scale: 0.5,
    });

    // At 0.5 scale, each 10x10 sheet covers 20x20 page inches -> 1 tile!
    expect(plan.cols).toBe(1);
    expect(plan.rows).toBe(1);
    expect(plan.tiles[0].width).toBe(20);
    expect(plan.tiles[0].height).toBe(20);
    expect(plan.tiles[0].contentHeight).toBe(10);
  });

  it('handles oversized margins gracefully without dividing by zero or producing NaN', () => {
    const page = createPage({ width: 8.5, height: 11 });
    const plan = computePrintTiles(page, {
      paperSize: 'letter',
      marginLeftIn: 5,
      marginRightIn: 5,
      marginTopIn: 6,
      marginBottomIn: 6,
    });
    expect(plan.printableWidth).toBeGreaterThan(0);
    expect(plan.printableHeight).toBeGreaterThan(0);
    expect(Number.isFinite(plan.scale)).toBe(true);
    expect(plan.tiles.length).toBeGreaterThan(0);
  });

  it('keeps a 17x11 Tabloid Landscape page with 0.25in margins on 1x1 single sheet', () => {
    const page = createPage({ width: 17, height: 11 });
    page.sheet.cells.PaperKind = createCell('PaperKind', 4, { unit: 'NUM' });
    page.sheet.cells.PrintPageOrientation = createCell('PrintPageOrientation', 2, { unit: 'NUM' });
    page.sheet.cells.PageLeftMargin = createCell('PageLeftMargin', 0.25, { unit: 'IN' });
    page.sheet.cells.PageRightMargin = createCell('PageRightMargin', 0.25, { unit: 'IN' });
    page.sheet.cells.PageTopMargin = createCell('PageTopMargin', 0.25, { unit: 'IN' });
    page.sheet.cells.PageBottomMargin = createCell('PageBottomMargin', 0.25, { unit: 'IN' });

    const planNoFit = computePrintTiles(page, { fitToPages: false });
    expect(planNoFit.cols).toBe(1);
    expect(planNoFit.rows).toBe(1);
    expect(planNoFit.tiles).toHaveLength(1);
    expect(planNoFit.tiles[0].contentWidth).toBe(17);
    expect(planNoFit.tiles[0].contentHeight).toBe(11);

    const planFit = computePrintTiles(page, { fitToPages: true, fitAcross: 1, fitDown: 1 });
    expect(planFit.cols).toBe(1);
    expect(planFit.rows).toBe(1);
    expect(planFit.tiles).toHaveLength(1);
  });
});
