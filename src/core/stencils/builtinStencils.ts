/**
 * Built-in Microsoft Visio Professional Starter Stencils.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP,
 * angles in Radians (RAD), counter-clockwise.
 */

import { createCell, createShape } from '@/core/document/factory';
import type { DimensionKind } from '@/core/document/dimensions';
import { createSheetInfoMaster, createSheetTitleMaster } from '@/core/stencils/sheetBasicsMasters';
import type { VCell, VMaster, VRow, VSection, VShape, VStencil } from '@/types/visio';

const PT_TO_IN = 1 / 72;

// Visio Pro Fluent Palette
const BLUE_HEADER = '#2B579A';
const AMBER_STROKE = '#B45309';
const AMBER_FILL = '#FFFBEB';
const CALLOUT_SLATE = '#334155';
const CLOUD_STROKE = '#0369A1';
const CLOUD_FILL = '#F0F9FF';
const DIM_STROKE = '#334155';

function roundVal(n: number): number {
  const normalized = Object.is(n, -0) ? 0 : n;
  return Number(normalized.toFixed(6));
}

function fmt(n: number): string {
  const r = roundVal(n);
  return Number.isInteger(r) ? String(r) : String(r);
}

function makeGeomSection(
  rows: VRow[],
  options?: { index?: number; noFill?: boolean; noLine?: boolean; noShow?: boolean; noSnap?: boolean },
): VSection {
  return {
    name: 'Geometry',
    index: options?.index ?? 0,
    cells: {
      NoFill: createCell('NoFill', options?.noFill ? 1 : 0, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', options?.noLine ? 1 : 0, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', options?.noShow ? 1 : 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', options?.noSnap ? 1 : 0, { unit: 'BOOL' }),
    },
    rows,
  };
}

function moveTo(index: number, fx: number, fy: number, w: number, h: number): VRow {
  return {
    index,
    type: 'MoveTo',
    cells: {
      X: createCell('X', roundVal(fx * w), { unit: 'IN', formula: `Width*${fmt(fx)}` }),
      Y: createCell('Y', roundVal(fy * h), { unit: 'IN', formula: `Height*${fmt(fy)}` }),
    },
  };
}

function lineTo(index: number, fx: number, fy: number, w: number, h: number): VRow {
  return {
    index,
    type: 'LineTo',
    cells: {
      X: createCell('X', roundVal(fx * w), { unit: 'IN', formula: `Width*${fmt(fx)}` }),
      Y: createCell('Y', roundVal(fy * h), { unit: 'IN', formula: `Height*${fmt(fy)}` }),
    },
  };
}

function moveToExpr(
  index: number,
  xVal: number,
  yVal: number,
  xFormula: string,
  yFormula: string,
): VRow {
  return {
    index,
    type: 'MoveTo',
    cells: {
      X: createCell('X', roundVal(xVal), { unit: 'IN', formula: xFormula }),
      Y: createCell('Y', roundVal(yVal), { unit: 'IN', formula: yFormula }),
    },
  };
}

function lineToExpr(
  index: number,
  xVal: number,
  yVal: number,
  xFormula: string,
  yFormula: string,
): VRow {
  return {
    index,
    type: 'LineTo',
    cells: {
      X: createCell('X', roundVal(xVal), { unit: 'IN', formula: xFormula }),
      Y: createCell('Y', roundVal(yVal), { unit: 'IN', formula: yFormula }),
    },
  };
}

function relCubBezTo(
  index: number,
  fa: number,
  fb: number,
  fc: number,
  fd: number,
  fx: number,
  fy: number,
  formulas?: Partial<Record<'A' | 'B' | 'C' | 'D' | 'X' | 'Y', string>>,
): VRow {
  return {
    index,
    type: 'RelCubBezTo',
    cells: {
      A: createCell('A', roundVal(fa), { unit: 'NUM', formula: formulas?.A ?? fmt(fa) }),
      B: createCell('B', roundVal(fb), { unit: 'NUM', formula: formulas?.B ?? fmt(fb) }),
      C: createCell('C', roundVal(fc), { unit: 'NUM', formula: formulas?.C ?? fmt(fc) }),
      D: createCell('D', roundVal(fd), { unit: 'NUM', formula: formulas?.D ?? fmt(fd) }),
      X: createCell('X', roundVal(fx), { unit: 'NUM', formula: formulas?.X ?? fmt(fx) }),
      Y: createCell('Y', roundVal(fy), { unit: 'NUM', formula: formulas?.Y ?? fmt(fy) }),
    },
  };
}

function openPolylineGeom(
  points: ReadonlyArray<readonly [number, number]>,
  w: number,
  h: number,
  index: number,
): VSection {
  const rows: VRow[] = points.map(([fx, fy], idx) =>
    idx === 0 ? moveTo(1, fx, fy, w, h) : lineTo(idx + 1, fx, fy, w, h),
  );
  return makeGeomSection(rows, { index, noFill: true });
}

/** 4 standard perimeter connection points (Top, Bottom, Left, Right). */
function createFourConnectionPoints(w: number, h: number): VSection {
  const mkPt = (
    index: number,
    name: string,
    fx: number,
    fy: number,
    dirX: number,
    dirY: number,
    prompt: string,
  ): VRow => ({
    index,
    name,
    type: 'Row',
    cells: {
      X: createCell('X', roundVal(fx * w), { unit: 'IN', formula: `Width*${fmt(fx)}` }),
      Y: createCell('Y', roundVal(fy * h), { unit: 'IN', formula: `Height*${fmt(fy)}` }),
      DirX: createCell('DirX', dirX, { unit: 'NUM' }),
      DirY: createCell('DirY', dirY, { unit: 'NUM' }),
      Type: createCell('Type', 0, { unit: 'NUM' }),
      AutoGen: createCell('AutoGen', 0, { unit: 'BOOL' }),
      Prompt: createCell('Prompt', prompt, { unit: 'STR' }),
    },
  });

  return {
    name: 'Connection',
    cells: {},
    rows: [
      mkPt(1, 'Top', 0.5, 1, 0, 1, 'Top connection point'),
      mkPt(2, 'Bottom', 0.5, 0, 0, -1, 'Bottom connection point'),
      mkPt(3, 'Left', 0, 0.5, -1, 0, 'Left connection point'),
      mkPt(4, 'Right', 1, 0.5, 1, 0, 'Right connection point'),
    ],
  };
}

function createControlSection(
  xVal: number,
  yVal: number,
  xFormula: string,
  yFormula: string,
  tip: string,
): VSection {
  return {
    name: 'Control',
    cells: {},
    rows: [
      {
        index: 1,
        name: 'Row_1',
        type: 'Row',
        cells: {
          X: createCell('X', roundVal(xVal), { unit: 'IN', formula: xFormula }),
          Y: createCell('Y', roundVal(yVal), { unit: 'IN', formula: yFormula }),
          XDyn: createCell('XDyn', roundVal(xVal), { unit: 'IN', formula: 'Controls.Row_1.X' }),
          YDyn: createCell('YDyn', roundVal(yVal), { unit: 'IN', formula: 'Controls.Row_1.Y' }),
          XCon: createCell('XCon', 0, { unit: 'NUM' }),
          YCon: createCell('YCon', 0, { unit: 'NUM' }),
          CanGlue: createCell('CanGlue', 0, { unit: 'BOOL' }),
          Tip: createCell('Tip', tip, { unit: 'STR' }),
        },
      },
    ],
  };
}

function createParagraphSection(horzAlign: number): VSection {
  return {
    name: 'Paragraph',
    cells: {},
    rows: [
      {
        index: 0,
        cells: {
          HorzAlign: createCell('HorzAlign', horzAlign, { unit: 'NUM' }),
        },
      },
    ],
  };
}

interface PropertyDef {
  name: string;
  label: string;
  value?: string | number;
  type?: number; // 0=Str, 1=FixedList, 2=Num, 3=Bool, 4=VarList, 5=Date, 6=Duration, 7=Currency
  format?: string;
  prompt?: string;
}

function createPropertySection(props: readonly PropertyDef[]): VSection {
  return {
    name: 'Property',
    cells: {},
    rows: props.map((prop, idx) => ({
      index: idx + 1,
      name: prop.name,
      type: 'Row',
      cells: {
        Label: createCell('Label', prop.label, { unit: 'STR' }),
        Prompt: createCell('Prompt', prop.prompt ?? '', { unit: 'STR' }),
        Type: createCell('Type', prop.type ?? 0, { unit: 'NUM' }),
        Format: createCell('Format', prop.format ?? '', { unit: 'STR' }),
        Value: createCell('Value', prop.value ?? '', {
          unit: prop.type === 2 ? 'NUM' : prop.type === 3 ? 'BOOL' : 'STR',
        }),
        SortKey: createCell('SortKey', String(idx + 1).padStart(2, '0'), { unit: 'STR' }),
        Invisible: createCell('Invisible', 0, { unit: 'BOOL' }),
        Ask: createCell('Ask', 0, { unit: 'BOOL' }),
      },
    })),
  };
}

const CONNECTOR_PROPS: readonly PropertyDef[] = [
  { name: 'Label', label: 'Label', value: '', type: 0 },
  { name: 'Protocol', label: 'Protocol / Link', value: '', type: 0 },
  { name: 'Status', label: 'Status', value: 'Active', type: 1, format: 'Active;Planned;Deprecated' },
];

const CALLOUT_PROPS: readonly PropertyDef[] = [
  { name: 'Note', label: 'Note', value: '', type: 0, prompt: 'Callout annotation text' },
  { name: 'Author', label: 'Author', value: '', type: 0 },
  { name: 'Status', label: 'Status', value: 'Open', type: 1, format: 'Open;In Review;Resolved' },
];

function svgDataUrl(inner: string): string {
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48" width="48" height="48">` +
    `${inner}</svg>`;
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

interface MasterConfig {
  id: number;
  name: string;
  nameU?: string;
  prompt: string;
  width: number;
  height: number;
  fill: string;
  fillPattern?: number;
  lineColor: string;
  lineWeightPt?: number;
  linePattern?: number;
  sections: Record<string, VSection>;
  iconInner: string;
  text?: string;
  isConnector?: boolean;
  beginArrow?: number;
  endArrow?: number;
  routeStyle?: number;
  conLineRouteExt?: number;
  extraCells?: Record<string, VCell>;
  props: readonly PropertyDef[];
}

function buildMaster(cfg: MasterConfig): VMaster {
  const sections: Record<string, VSection> = { ...cfg.sections };
  if (!cfg.isConnector) {
    sections.Connection = createFourConnectionPoints(cfg.width, cfg.height);
  }
  sections.Property = createPropertySection(cfg.props);

  const cells: Record<string, VCell> = {
    ObjType: createCell('ObjType', cfg.isConnector ? 2 : 1, { unit: 'NUM' }),
    FillForegnd: createCell('FillForegnd', cfg.fill, { unit: 'COLOR' }),
    FillBkgnd: createCell('FillBkgnd', '#FFFFFF', { unit: 'COLOR' }),
    FillPattern: createCell(
      'FillPattern',
      cfg.fillPattern !== undefined ? cfg.fillPattern : cfg.isConnector ? 0 : 1,
      { unit: 'NUM' },
    ),
    LineColor: createCell('LineColor', cfg.lineColor, { unit: 'COLOR' }),
    LinePattern: createCell('LinePattern', cfg.linePattern ?? 1, { unit: 'NUM' }),
    LineWeight: createCell('LineWeight', (cfg.lineWeightPt ?? 1) * PT_TO_IN, {
      unit: 'PT',
      formula: `${fmt(cfg.lineWeightPt ?? 1)} pt`,
    }),
    ...(cfg.extraCells ?? {}),
  };

  if (cfg.isConnector) {
    cells.BeginX = createCell('BeginX', 0, { unit: 'IN', formula: '0 in' });
    cells.BeginY = createCell('BeginY', 0, { unit: 'IN', formula: '0 in' });
    cells.EndX = createCell('EndX', cfg.width, { unit: 'IN', formula: `${fmt(cfg.width)} in` });
    cells.EndY = createCell('EndY', cfg.height, { unit: 'IN', formula: `${fmt(cfg.height)} in` });
    cells.BeginArrow = createCell('BeginArrow', cfg.beginArrow ?? 0, { unit: 'NUM' });
    cells.EndArrow = createCell('EndArrow', cfg.endArrow ?? 4, { unit: 'NUM' });
    cells.ShapeRouteStyle = createCell('ShapeRouteStyle', cfg.routeStyle ?? 16, { unit: 'NUM' });
    if (cfg.conLineRouteExt !== undefined) {
      cells.ConLineRouteExt = createCell('ConLineRouteExt', cfg.conLineRouteExt, { unit: 'NUM' });
    }
  }

  const shape: VShape = createShape({
    id: 1,
    name: cfg.name,
    nameU: cfg.nameU ?? cfg.name,
    type: 'Shape',
    pinX: cfg.width * 0.5,
    pinY: cfg.height * 0.5,
    width: cfg.width,
    height: cfg.height,
    geometry: 'none',
    cells,
    sections,
    text: cfg.text,
  });

  return {
    id: cfg.id,
    name: cfg.name,
    nameU: cfg.nameU ?? cfg.name,
    uniqueId: `urn:openvisio:master:${cfg.id}`,
    prompt: cfg.prompt,
    iconDataUrl: svgDataUrl(cfg.iconInner),
    pageSheet: { cells: {}, sections: {} },
    shapes: [shape],
  };
}

// ============================================================================
// 1. Connectors (CONNEC_U.vssx) — IDs 3001..3006
// ============================================================================
function createConnectorsStencil(): VStencil {
  const masters: VMaster[] = [
    buildMaster({
      id: 3001,
      name: 'Dynamic Connector',
      prompt: 'Right-angle orthogonal dynamic connector.',
      width: 1.5,
      height: 0.75,
      fill: 'none',
      lineColor: BLUE_HEADER,
      lineWeightPt: 1.25,
      isConnector: true,
      beginArrow: 0,
      endArrow: 4,
      routeStyle: 16,
      sections: {
        'Geometry:0': openPolylineGeom([[0, 0], [0.5, 0], [0.5, 1], [1, 1]], 1.5, 0.75, 0),
      },
      props: CONNECTOR_PROPS,
      iconInner:
        `<polyline points="6,36 24,36 24,14 38,14" fill="none" stroke="${BLUE_HEADER}" stroke-width="2.6" stroke-linejoin="round"/>` +
        `<polygon points="43,14 35,9 35,19" fill="${BLUE_HEADER}"/>`,
    }),
    buildMaster({
      id: 3002,
      name: 'Straight Line',
      nameU: 'Line',
      prompt: 'Non-dynamic straight line connector without arrowheads.',
      width: 1.5,
      height: 0,
      fill: 'none',
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.25,
      isConnector: true,
      beginArrow: 0,
      endArrow: 0,
      routeStyle: 1,
      conLineRouteExt: 0,
      sections: {
        'Geometry:0': openPolylineGeom([[0, 0], [1, 0]], 1.5, 0, 0),
      },
      props: CONNECTOR_PROPS,
      iconInner:
        `<line x1="6" y1="36" x2="42" y2="12" stroke="${CALLOUT_SLATE}" stroke-width="2.8" stroke-linecap="round"/>` +
        `<circle cx="6" cy="36" r="2.2" fill="#FFFFFF" stroke="${CALLOUT_SLATE}" stroke-width="1.6"/>` +
        `<circle cx="42" cy="12" r="2.2" fill="#FFFFFF" stroke="${CALLOUT_SLATE}" stroke-width="1.6"/>`,
    }),
    buildMaster({
      id: 3003,
      name: 'Line with Arrow',
      nameU: 'Straight Arrow Connector',
      prompt: 'Straight connector with an arrowhead at the end.',
      width: 1.5,
      height: 0,
      fill: 'none',
      lineColor: BLUE_HEADER,
      lineWeightPt: 1.25,
      isConnector: true,
      beginArrow: 0,
      endArrow: 4,
      routeStyle: 1,
      conLineRouteExt: 0,
      sections: {
        'Geometry:0': openPolylineGeom([[0, 0], [1, 0]], 1.5, 0, 0),
      },
      props: CONNECTOR_PROPS,
      iconInner:
        `<line x1="6" y1="24" x2="36" y2="24" stroke="${BLUE_HEADER}" stroke-width="2.8" stroke-linecap="round"/>` +
        `<polygon points="43,24 34,18 34,30" fill="${BLUE_HEADER}"/>`,
    }),
    buildMaster({
      id: 3004,
      name: 'Double-Headed Arrow',
      nameU: 'Double-Arrow Connector',
      prompt: 'Bidirectional straight connector with arrowheads on both ends.',
      width: 1.5,
      height: 0,
      fill: 'none',
      lineColor: BLUE_HEADER,
      lineWeightPt: 1.25,
      isConnector: true,
      beginArrow: 4,
      endArrow: 4,
      routeStyle: 1,
      conLineRouteExt: 0,
      sections: {
        'Geometry:0': openPolylineGeom([[0, 0], [1, 0]], 1.5, 0, 0),
      },
      props: CONNECTOR_PROPS,
      iconInner:
        `<line x1="12" y1="24" x2="36" y2="24" stroke="${BLUE_HEADER}" stroke-width="2.8"/>` +
        `<polygon points="5,24 14,18 14,30" fill="${BLUE_HEADER}"/>` +
        `<polygon points="43,24 34,18 34,30" fill="${BLUE_HEADER}"/>`,
    }),
    buildMaster({
      id: 3005,
      name: 'Curved Connector',
      prompt: 'Smooth S-curve connector.',
      width: 1.5,
      height: 0.75,
      fill: 'none',
      lineColor: BLUE_HEADER,
      lineWeightPt: 1.25,
      isConnector: true,
      beginArrow: 0,
      endArrow: 4,
      routeStyle: 2,
      sections: {
        'Geometry:0': makeGeomSection(
          [
            moveTo(1, 0, 0, 1.5, 0.75),
            relCubBezTo(2, 0.55, 0, 0.45, 1, 1, 1),
          ],
          { index: 0, noFill: true },
        ),
      },
      props: CONNECTOR_PROPS,
      iconInner:
        `<path d="M6,36 C24,36 22,14 37,14" fill="none" stroke="${BLUE_HEADER}" stroke-width="2.6" stroke-linecap="round"/>` +
        `<polygon points="43,14 35,9 35,19" fill="${BLUE_HEADER}"/>`,
    }),
    buildMaster({
      id: 3006,
      name: 'Dashed Connector',
      prompt: 'Straight dashed connector with an arrowhead.',
      width: 1.5,
      height: 0,
      fill: 'none',
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.25,
      linePattern: 2,
      isConnector: true,
      beginArrow: 0,
      endArrow: 4,
      routeStyle: 1,
      conLineRouteExt: 0,
      sections: {
        'Geometry:0': openPolylineGeom([[0, 0], [1, 0]], 1.5, 0, 0),
      },
      props: CONNECTOR_PROPS,
      iconInner:
        `<line x1="6" y1="24" x2="35" y2="24" stroke="${CALLOUT_SLATE}" stroke-width="2.6" stroke-dasharray="5,4" stroke-linecap="round"/>` +
        `<polygon points="43,24 34,18 34,30" fill="${CALLOUT_SLATE}"/>`,
    }),
  ];

  return {
    id: 'builtin-connectors',
    title: 'Connectors',
    fileName: 'CONNEC_U.vssx',
    readOnly: true,
    masters,
  };
}

// ============================================================================
// 2. Callouts (CALLOU_U.vssx) — IDs 4001..4009
// ============================================================================
function createCalloutsStencil(): VStencil {
  const braceW = 0.25;
  const braceH = 1.5;
  const bracketW = 0.2;
  const bracketH = 1.5;
  const lineCalloutW = 1.6;
  const lineCalloutH = 0.6;
  const bubbleW = 1.75;
  const bubbleH = 1.0;

  const rx = 0.1;
  const ry = 0.18;
  const k = 0.55228475;

  const masters: VMaster[] = [
    buildMaster({
      id: 4001,
      name: 'Right Brace Callout (})',
      nameU: 'Right Brace Callout',
      prompt: 'Right curly brace callout with draggable tip and right-side label.',
      width: braceW,
      height: braceH,
      fill: 'none',
      fillPattern: 0,
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.5,
      text: 'Note',
      extraCells: {
        TxtPinX: createCell('TxtPinX', roundVal(braceW + 0.08), {
          unit: 'IN',
          formula: 'Width+0.08 in',
        }),
        TxtPinY: createCell('TxtPinY', roundVal(braceH * 0.5), {
          unit: 'IN',
          formula: 'Controls.Row_1.Y',
        }),
        TxtWidth: createCell('TxtWidth', 1.6, { unit: 'IN', formula: '1.6 in' }),
        TxtHeight: createCell('TxtHeight', 0.5, { unit: 'IN', formula: '0.5 in' }),
        TxtLocPinX: createCell('TxtLocPinX', 0, { unit: 'IN', formula: '0 in' }),
        TxtLocPinY: createCell('TxtLocPinY', 0.25, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection(
          [
            moveTo(1, 0, 1, braceW, braceH),
            relCubBezTo(2, 0.42, 1, 0.5, 0.92, 0.5, 0.8),
            lineTo(3, 0.5, 0.62, braceW, braceH),
            relCubBezTo(4, 0.5, 0.55, 0.72, 0.5, 1, 0.5, {
              B: 'GUARD(Controls.Row_1.Y/Height+0.05)',
              D: 'GUARD(Controls.Row_1.Y/Height)',
              X: 'GUARD(Controls.Row_1.X/Width)',
              Y: 'GUARD(Controls.Row_1.Y/Height)',
            }),
            relCubBezTo(5, 0.72, 0.5, 0.5, 0.45, 0.5, 0.38, {
              B: 'GUARD(Controls.Row_1.Y/Height)',
              D: 'GUARD(Controls.Row_1.Y/Height-0.05)',
            }),
            lineTo(6, 0.5, 0.2, braceW, braceH),
            relCubBezTo(7, 0.5, 0.08, 0.42, 0, 0, 0),
          ],
          { index: 0, noFill: true },
        ),
        Control: createControlSection(
          braceW,
          braceH * 0.5,
          'Width*1',
          'Height*0.5',
          'Drag to adjust brace tip',
        ),
        Paragraph: createParagraphSection(0),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<path d="M12,7 C19,7 20,10 20,14 V19 C20,22 23,24 28,24 C23,24 20,26 20,29 V34 C20,38 19,41 12,41" fill="none" stroke="${CALLOUT_SLATE}" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>` +
        `<line x1="31" y1="21" x2="43" y2="21" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round"/>` +
        `<line x1="31" y1="27" x2="40" y2="27" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round" opacity="0.6"/>`,
    }),
    buildMaster({
      id: 4002,
      name: 'Left Brace Callout ({)',
      nameU: 'Left Brace Callout',
      prompt: 'Left curly brace callout with draggable tip and left-side label.',
      width: braceW,
      height: braceH,
      fill: 'none',
      fillPattern: 0,
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.5,
      text: 'Note',
      extraCells: {
        TxtPinX: createCell('TxtPinX', -0.08, {
          unit: 'IN',
          formula: '-0.08 in',
        }),
        TxtPinY: createCell('TxtPinY', roundVal(braceH * 0.5), {
          unit: 'IN',
          formula: 'Controls.Row_1.Y',
        }),
        TxtWidth: createCell('TxtWidth', 1.6, { unit: 'IN', formula: '1.6 in' }),
        TxtHeight: createCell('TxtHeight', 0.5, { unit: 'IN', formula: '0.5 in' }),
        TxtLocPinX: createCell('TxtLocPinX', 1.6, { unit: 'IN', formula: 'TxtWidth*1' }),
        TxtLocPinY: createCell('TxtLocPinY', 0.25, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection(
          [
            moveTo(1, 1, 1, braceW, braceH),
            relCubBezTo(2, 0.58, 1, 0.5, 0.92, 0.5, 0.8),
            lineTo(3, 0.5, 0.62, braceW, braceH),
            relCubBezTo(4, 0.5, 0.55, 0.28, 0.5, 0, 0.5, {
              B: 'GUARD(Controls.Row_1.Y/Height+0.05)',
              D: 'GUARD(Controls.Row_1.Y/Height)',
              X: 'GUARD(Controls.Row_1.X/Width)',
              Y: 'GUARD(Controls.Row_1.Y/Height)',
            }),
            relCubBezTo(5, 0.28, 0.5, 0.5, 0.45, 0.5, 0.38, {
              B: 'GUARD(Controls.Row_1.Y/Height)',
              D: 'GUARD(Controls.Row_1.Y/Height-0.05)',
            }),
            lineTo(6, 0.5, 0.2, braceW, braceH),
            relCubBezTo(7, 0.5, 0.08, 0.58, 0, 1, 0),
          ],
          { index: 0, noFill: true },
        ),
        Control: createControlSection(
          0,
          braceH * 0.5,
          'Width*0',
          'Height*0.5',
          'Drag to adjust brace tip',
        ),
        Paragraph: createParagraphSection(2),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<path d="M36,7 C29,7 28,10 28,14 V19 C28,22 25,24 20,24 C25,24 28,26 28,29 V34 C28,38 29,41 36,41" fill="none" stroke="${CALLOUT_SLATE}" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>` +
        `<line x1="5" y1="21" x2="17" y2="21" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round"/>` +
        `<line x1="8" y1="27" x2="17" y2="27" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round" opacity="0.6"/>`,
    }),
    buildMaster({
      id: 4003,
      name: 'Right Bracket Callout (])',
      nameU: 'Right Bracket Callout',
      prompt: 'Right square bracket callout with right-side label.',
      width: bracketW,
      height: bracketH,
      fill: 'none',
      fillPattern: 0,
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.5,
      text: 'Note',
      extraCells: {
        TxtPinX: createCell('TxtPinX', roundVal(bracketW + 0.08), {
          unit: 'IN',
          formula: 'Width+0.08 in',
        }),
        TxtPinY: createCell('TxtPinY', roundVal(bracketH * 0.5), {
          unit: 'IN',
          formula: 'Height*0.5',
        }),
        TxtWidth: createCell('TxtWidth', 1.6, { unit: 'IN', formula: '1.6 in' }),
        TxtHeight: createCell('TxtHeight', 0.5, { unit: 'IN', formula: '0.5 in' }),
        TxtLocPinX: createCell('TxtLocPinX', 0, { unit: 'IN', formula: '0 in' }),
        TxtLocPinY: createCell('TxtLocPinY', 0.25, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': openPolylineGeom([[0, 1], [1, 1], [1, 0], [0, 0]], bracketW, bracketH, 0),
        Paragraph: createParagraphSection(0),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<polyline points="12,8 25,8 25,40 12,40" fill="none" stroke="${CALLOUT_SLATE}" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/>` +
        `<line x1="31" y1="21" x2="43" y2="21" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round"/>` +
        `<line x1="31" y1="27" x2="40" y2="27" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round" opacity="0.6"/>`,
    }),
    buildMaster({
      id: 4004,
      name: 'Left Bracket Callout ([)',
      nameU: 'Left Bracket Callout',
      prompt: 'Left square bracket callout with left-side label.',
      width: bracketW,
      height: bracketH,
      fill: 'none',
      fillPattern: 0,
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.5,
      text: 'Note',
      extraCells: {
        TxtPinX: createCell('TxtPinX', -0.08, {
          unit: 'IN',
          formula: '-0.08 in',
        }),
        TxtPinY: createCell('TxtPinY', roundVal(bracketH * 0.5), {
          unit: 'IN',
          formula: 'Height*0.5',
        }),
        TxtWidth: createCell('TxtWidth', 1.6, { unit: 'IN', formula: '1.6 in' }),
        TxtHeight: createCell('TxtHeight', 0.5, { unit: 'IN', formula: '0.5 in' }),
        TxtLocPinX: createCell('TxtLocPinX', 1.6, { unit: 'IN', formula: 'TxtWidth*1' }),
        TxtLocPinY: createCell('TxtLocPinY', 0.25, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': openPolylineGeom([[1, 1], [0, 1], [0, 0], [1, 0]], bracketW, bracketH, 0),
        Paragraph: createParagraphSection(2),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<polyline points="36,8 23,8 23,40 36,40" fill="none" stroke="${CALLOUT_SLATE}" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/>` +
        `<line x1="5" y1="21" x2="17" y2="21" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round"/>` +
        `<line x1="8" y1="27" x2="17" y2="27" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round" opacity="0.6"/>`,
    }),
    buildMaster({
      id: 4005,
      name: 'Line Callout',
      prompt: 'Diagonal leader line callout with draggable tip and text above shelf.',
      width: lineCalloutW,
      height: lineCalloutH,
      fill: 'none',
      fillPattern: 0,
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.25,
      text: 'Callout',
      extraCells: {
        TxtPinX: createCell('TxtPinX', roundVal(lineCalloutW * 0.5), {
          unit: 'IN',
          formula: 'Width*0.5',
        }),
        TxtPinY: createCell('TxtPinY', 0.24, { unit: 'IN', formula: '0.24 in' }),
        TxtWidth: createCell('TxtWidth', lineCalloutW, { unit: 'IN', formula: 'Width*1' }),
        TxtHeight: createCell('TxtHeight', 0.4, { unit: 'IN', formula: '0.4 in' }),
        TxtLocPinX: createCell('TxtLocPinX', roundVal(lineCalloutW * 0.5), {
          unit: 'IN',
          formula: 'TxtWidth*0.5',
        }),
        TxtLocPinY: createCell('TxtLocPinY', 0.2, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 2, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection(
          [
            moveToExpr(1, -0.35, -0.25, 'Controls.Row_1.X', 'Controls.Row_1.Y'),
            lineToExpr(2, 0, 0, '0 in', '0 in'),
            lineToExpr(3, lineCalloutW, 0, 'Width*1', '0 in'),
          ],
          { index: 0, noFill: true },
        ),
        Control: createControlSection(
          -0.35,
          -0.25,
          '-0.35 in',
          '-0.25 in',
          'Drag to move leader endpoint',
        ),
        Paragraph: createParagraphSection(1),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<polyline points="7,39 20,24 42,24" fill="none" stroke="${CALLOUT_SLATE}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>` +
        `<circle cx="7" cy="39" r="2.6" fill="#FACC15" stroke="${AMBER_STROKE}" stroke-width="1.3"/>` +
        `<line x1="22" y1="17" x2="40" y2="17" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round"/>`,
    }),
    buildMaster({
      id: 4006,
      name: 'Bent Line Callout',
      prompt: 'Orthogonal 90-degree bent leader callout with underline shelf.',
      width: lineCalloutW,
      height: lineCalloutH,
      fill: 'none',
      fillPattern: 0,
      lineColor: CALLOUT_SLATE,
      lineWeightPt: 1.25,
      text: 'Callout',
      extraCells: {
        TxtPinX: createCell('TxtPinX', 0, { unit: 'IN', formula: '0 in' }),
        TxtPinY: createCell('TxtPinY', 0.24, { unit: 'IN', formula: '0.24 in' }),
        TxtWidth: createCell('TxtWidth', lineCalloutW, { unit: 'IN', formula: 'Width*1' }),
        TxtHeight: createCell('TxtHeight', 0.4, { unit: 'IN', formula: '0.4 in' }),
        TxtLocPinX: createCell('TxtLocPinX', 0, { unit: 'IN', formula: '0 in' }),
        TxtLocPinY: createCell('TxtLocPinY', 0.2, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 2, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection(
          [
            moveToExpr(1, -0.4, -0.35, 'Controls.Row_1.X', 'Controls.Row_1.Y'),
            lineToExpr(2, -0.4, 0, 'Controls.Row_1.X', '0 in'),
            lineToExpr(3, lineCalloutW, 0, 'Width*1', '0 in'),
          ],
          { index: 0, noFill: true },
        ),
        Control: createControlSection(
          -0.4,
          -0.35,
          '-0.4 in',
          '-0.35 in',
          'Drag to move orthogonal leader tip',
        ),
        Paragraph: createParagraphSection(0),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<polyline points="11,39 11,22 42,22" fill="none" stroke="${CALLOUT_SLATE}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>` +
        `<circle cx="11" cy="39" r="2.6" fill="#FACC15" stroke="${AMBER_STROKE}" stroke-width="1.3"/>` +
        `<line x1="17" y1="15" x2="39" y2="15" stroke="${BLUE_HEADER}" stroke-width="2" stroke-linecap="round"/>`,
    }),
    buildMaster({
      id: 4007,
      name: 'Speech Bubble Callout',
      prompt: 'Rounded speech bubble callout with draggable pointer tail.',
      width: bubbleW,
      height: bubbleH,
      fill: AMBER_FILL,
      fillPattern: 1,
      lineColor: AMBER_STROKE,
      lineWeightPt: 1.25,
      text: 'Callout',
      extraCells: {
        TxtPinX: createCell('TxtPinX', roundVal(bubbleW * 0.5), { unit: 'IN', formula: 'Width*0.5' }),
        TxtPinY: createCell('TxtPinY', roundVal(bubbleH * 0.5), { unit: 'IN', formula: 'Height*0.5' }),
        TxtWidth: createCell('TxtWidth', bubbleW, { unit: 'IN', formula: 'Width*1' }),
        TxtHeight: createCell('TxtHeight', bubbleH, { unit: 'IN', formula: 'Height*1' }),
        TxtLocPinX: createCell('TxtLocPinX', roundVal(bubbleW * 0.5), { unit: 'IN', formula: 'TxtWidth*0.5' }),
        TxtLocPinY: createCell('TxtLocPinY', roundVal(bubbleH * 0.5), { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection([
          moveTo(1, rx, 0, bubbleW, bubbleH),
          lineTo(2, 0.2, 0, bubbleW, bubbleH),
          lineToExpr(3, 0.22, -0.32, 'Controls.Row_1.X', 'Controls.Row_1.Y'),
          lineTo(4, 0.38, 0, bubbleW, bubbleH),
          lineTo(5, 1 - rx, 0, bubbleW, bubbleH),
          relCubBezTo(6, 1 - rx + rx * k, 0, 1, ry - ry * k, 1, ry),
          lineTo(7, 1, 1 - ry, bubbleW, bubbleH),
          relCubBezTo(8, 1, 1 - ry + ry * k, 1 - rx + rx * k, 1, 1 - rx, 1),
          lineTo(9, rx, 1, bubbleW, bubbleH),
          relCubBezTo(10, rx - rx * k, 1, 0, 1 - ry + ry * k, 0, 1 - ry),
          lineTo(11, 0, ry, bubbleW, bubbleH),
          relCubBezTo(12, 0, ry - ry * k, rx - rx * k, 0, rx, 0),
        ]),
        Control: createControlSection(
          0.22,
          -0.32,
          '0.22 in',
          '-0.32 in',
          'Drag to reposition speech tail',
        ),
        Paragraph: createParagraphSection(1),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<path d="M10,9 H38 A5,5 0 0,1 43,14 V26 A5,5 0 0,1 38,31 H21 L12,41 L14,31 H10 A5,5 0 0,1 5,26 V14 A5,5 0 0,1 10,9 Z" fill="${AMBER_FILL}" stroke="${AMBER_STROKE}" stroke-width="2.2" stroke-linejoin="round"/>` +
        `<line x1="12" y1="17" x2="36" y2="17" stroke="${AMBER_STROKE}" stroke-width="1.8" opacity="0.6"/>` +
        `<line x1="12" y1="23" x2="30" y2="23" stroke="${AMBER_STROKE}" stroke-width="1.8" opacity="0.6"/>`,
    }),
    buildMaster({
      id: 4008,
      name: 'Rectangular Callout',
      prompt: 'Sharp rectangular callout with draggable pointer tail.',
      width: bubbleW,
      height: bubbleH,
      fill: AMBER_FILL,
      fillPattern: 1,
      lineColor: AMBER_STROKE,
      lineWeightPt: 1.25,
      text: 'Callout',
      extraCells: {
        TxtPinX: createCell('TxtPinX', roundVal(bubbleW * 0.5), { unit: 'IN', formula: 'Width*0.5' }),
        TxtPinY: createCell('TxtPinY', roundVal(bubbleH * 0.5), { unit: 'IN', formula: 'Height*0.5' }),
        TxtWidth: createCell('TxtWidth', bubbleW, { unit: 'IN', formula: 'Width*1' }),
        TxtHeight: createCell('TxtHeight', bubbleH, { unit: 'IN', formula: 'Height*1' }),
        TxtLocPinX: createCell('TxtLocPinX', roundVal(bubbleW * 0.5), { unit: 'IN', formula: 'TxtWidth*0.5' }),
        TxtLocPinY: createCell('TxtLocPinY', roundVal(bubbleH * 0.5), { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection([
          moveTo(1, 0, 0, bubbleW, bubbleH),
          lineTo(2, 0.18, 0, bubbleW, bubbleH),
          lineToExpr(3, 0.2, -0.32, 'Controls.Row_1.X', 'Controls.Row_1.Y'),
          lineTo(4, 0.36, 0, bubbleW, bubbleH),
          lineTo(5, 1, 0, bubbleW, bubbleH),
          lineTo(6, 1, 1, bubbleW, bubbleH),
          lineTo(7, 0, 1, bubbleW, bubbleH),
          lineTo(8, 0, 0, bubbleW, bubbleH),
        ]),
        Control: createControlSection(
          0.2,
          -0.32,
          '0.2 in',
          '-0.32 in',
          'Drag to reposition callout tail',
        ),
        Paragraph: createParagraphSection(1),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<polygon points="5,9 43,9 43,31 22,31 12,41 14,31 5,31" fill="${AMBER_FILL}" stroke="${AMBER_STROKE}" stroke-width="2.2" stroke-linejoin="miter"/>` +
        `<line x1="12" y1="17" x2="36" y2="17" stroke="${AMBER_STROKE}" stroke-width="1.8" opacity="0.6"/>` +
        `<line x1="12" y1="23" x2="30" y2="23" stroke="${AMBER_STROKE}" stroke-width="1.8" opacity="0.6"/>`,
    }),
    buildMaster({
      id: 4009,
      name: 'Cloud Callout',
      prompt: 'Scalloped revision cloud callout with pointer tail.',
      width: 1.9,
      height: 1.1,
      fill: CLOUD_FILL,
      fillPattern: 1,
      lineColor: CLOUD_STROKE,
      lineWeightPt: 1.25,
      text: 'Revision',
      extraCells: {
        TxtPinX: createCell('TxtPinX', 0.95, { unit: 'IN', formula: 'Width*0.5' }),
        TxtPinY: createCell('TxtPinY', 0.55, { unit: 'IN', formula: 'Height*0.5' }),
        TxtWidth: createCell('TxtWidth', 1.5, { unit: 'IN', formula: 'Width*0.79' }),
        TxtHeight: createCell('TxtHeight', 0.72, { unit: 'IN', formula: 'Height*0.65' }),
        TxtLocPinX: createCell('TxtLocPinX', 0.75, { unit: 'IN', formula: 'TxtWidth*0.5' }),
        TxtLocPinY: createCell('TxtLocPinY', 0.36, { unit: 'IN', formula: 'TxtHeight*0.5' }),
        VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
      },
      sections: {
        'Geometry:0': makeGeomSection([
          moveTo(1, 0.14, 0.22, 1.9, 1.1),
          // Bottom edge scallops
          relCubBezTo(2, 0.14, 0.04, 0.34, 0.02, 0.38, 0.14),
          relCubBezTo(3, 0.44, 0.02, 0.62, 0.02, 0.68, 0.14),
          relCubBezTo(4, 0.76, 0.02, 0.92, 0.08, 0.9, 0.28),
          // Right edge scallop
          relCubBezTo(5, 1.02, 0.34, 1.02, 0.64, 0.9, 0.72),
          // Top edge scallops
          relCubBezTo(6, 0.92, 0.92, 0.74, 0.98, 0.66, 0.88),
          relCubBezTo(7, 0.58, 1.0, 0.4, 1.0, 0.34, 0.88),
          relCubBezTo(8, 0.24, 0.98, 0.08, 0.9, 0.1, 0.72),
          // Left edge scallop back to start
          relCubBezTo(9, -0.02, 0.62, -0.02, 0.32, 0.14, 0.22),
        ]),
        'Geometry:1': makeGeomSection([
          moveTo(1, 0.22, 0.14, 1.9, 1.1),
          lineToExpr(2, 0.16, -0.26, 'Controls.Row_1.X', 'Controls.Row_1.Y'),
          lineTo(3, 0.34, 0.12, 1.9, 1.1),
          lineTo(4, 0.22, 0.14, 1.9, 1.1),
        ]),
        Control: createControlSection(
          0.16,
          -0.26,
          '0.16 in',
          '-0.26 in',
          'Drag to reposition cloud pointer',
        ),
        Paragraph: createParagraphSection(1),
      },
      props: CALLOUT_PROPS,
      iconInner:
        `<path d="M12,31 C5,31 4,21 10,19 C10,10 20,7 26,12 C32,7 41,11 40,20 C45,22 44,32 36,32 C33,36 25,36 22,33 L13,41 L15,32 Z" fill="${CLOUD_FILL}" stroke="${CLOUD_STROKE}" stroke-width="2.1" stroke-linejoin="round"/>`,
    }),
  ];

  return {
    id: 'builtin-callouts',
    title: 'Callouts',
    fileName: 'CALLOU_U.vssx',
    readOnly: true,
    masters,
  };
}

// ============================================================================
// 3. Dimensioning - Engineering & Architectural (DIMENG_U.vssx) — IDs 6001..6008
// ============================================================================
interface DimensionMasterConfig {
  id: number;
  name: string;
  prompt: string;
  kind: DimensionKind;
  beginX: number;
  beginY: number;
  endX: number;
  endY: number;
  offset?: number;
  defaultUnits: string;
  defaultPrecision: string;
  defaultPrefix?: string;
  iconInner: string;
}

function buildDimensionMaster(cfg: DimensionMasterConfig): VMaster {
  const dx = cfg.endX - cfg.beginX;
  const dy = cfg.endY - cfg.beginY;
  const width = roundVal(Math.hypot(dx, dy));
  const angle = roundVal(Math.atan2(dy, dx));
  const pinX = roundVal((cfg.beginX + cfg.endX) * 0.5);
  const pinY = roundVal((cfg.beginY + cfg.endY) * 0.5);
  const offset = roundVal(cfg.offset ?? 0.5);

  const userSection: VSection = {
    name: 'User',
    cells: {},
    rows: [
      {
        index: 1,
        name: 'visDimension',
        type: 'Row',
        cells: {
          Value: createCell('Value', '1', { unit: 'BOOL' }),
          Prompt: createCell('Prompt', 'Dimensioning shape marker', { unit: 'STR' }),
        },
      },
      {
        index: 2,
        name: 'DimensionKind',
        type: 'Row',
        cells: {
          Value: createCell('Value', cfg.kind, { unit: 'STR' }),
          Prompt: createCell('Prompt', 'Dimension geometry kind', { unit: 'STR' }),
        },
      },
    ],
  };

  const controlSection: VSection = {
    name: 'Control',
    cells: {},
    rows: [
      {
        index: 1,
        name: 'Row_1',
        type: 'Row',
        cells: {
          X: createCell('X', roundVal(width * 0.5), { unit: 'IN', formula: 'Width*0.5' }),
          Y: createCell('Y', offset, { unit: 'IN', formula: `${fmt(offset)} in` }),
          XDyn: createCell('XDyn', roundVal(width * 0.5), { unit: 'IN', formula: 'Width*0.5' }),
          YDyn: createCell('YDyn', offset, { unit: 'IN', formula: `${fmt(offset)} in` }),
          XCon: createCell('XCon', 0, { unit: 'NUM' }),
          YCon: createCell('YCon', 0, { unit: 'NUM' }),
          CanGlue: createCell('CanGlue', 0, { unit: 'BOOL' }),
          Tip: createCell('Tip', 'Drag to adjust dimension offset', { unit: 'STR' }),
        },
      },
    ],
  };

  const unitsFormat = cfg.kind === 'angle' ? 'deg' : 'in;ft;ft-in;mm;cm;m';
  const propertySection = createPropertySection([
    {
      name: 'Units',
      label: 'Units',
      value: cfg.defaultUnits,
      type: 1,
      format: unitsFormat,
      prompt: 'Measurement display units',
    },
    {
      name: 'Precision',
      label: 'Precision',
      value: cfg.defaultPrecision,
      type: 1,
      format: '0;1;2;3',
      prompt: 'Decimal places',
    },
    {
      name: 'ShowUnits',
      label: 'Show Units',
      value: '1',
      type: 3,
      prompt: 'Display unit suffix next to measurement',
    },
    {
      name: 'Prefix',
      label: 'Prefix',
      value: cfg.defaultPrefix ?? '',
      type: 0,
      prompt: 'Optional text prefix (e.g. R , Ø )',
    },
  ]);

  const shape: VShape = createShape({
    id: 1,
    name: cfg.name,
    nameU: cfg.name,
    type: 'Shape',
    pinX,
    pinY,
    width,
    height: 0,
    angle,
    geometry: 'none',
    cells: {
      ObjType: createCell('ObjType', 2, { unit: 'NUM' }),
      BeginX: createCell('BeginX', roundVal(cfg.beginX), { unit: 'IN', formula: `${fmt(cfg.beginX)} in` }),
      BeginY: createCell('BeginY', roundVal(cfg.beginY), { unit: 'IN', formula: `${fmt(cfg.beginY)} in` }),
      EndX: createCell('EndX', roundVal(cfg.endX), { unit: 'IN', formula: `${fmt(cfg.endX)} in` }),
      EndY: createCell('EndY', roundVal(cfg.endY), { unit: 'IN', formula: `${fmt(cfg.endY)} in` }),
      PinX: createCell('PinX', pinX, { unit: 'IN', formula: '(BeginX+EndX)*0.5' }),
      PinY: createCell('PinY', pinY, { unit: 'IN', formula: '(BeginY+EndY)*0.5' }),
      Width: createCell('Width', width, { unit: 'IN', formula: 'SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)' }),
      Height: createCell('Height', 0, { unit: 'IN', formula: '0 in' }),
      Angle: createCell('Angle', angle, { unit: 'RAD', formula: 'ATAN2(EndY-BeginY,EndX-BeginX)' }),
      LineColor: createCell('LineColor', DIM_STROKE, { unit: 'COLOR' }),
      LinePattern: createCell('LinePattern', 1, { unit: 'NUM' }),
      LineWeight: createCell('LineWeight', 0.75 * PT_TO_IN, { unit: 'PT', formula: '0.75 pt' }),
      FillForegnd: createCell('FillForegnd', '#FFFFFF', { unit: 'COLOR' }),
      FillBkgnd: createCell('FillBkgnd', '#FFFFFF', { unit: 'COLOR' }),
      FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
    },
    sections: {
      'Geometry:0': openPolylineGeom([[0, 0], [1, 0]], width, 0, 0),
      User: userSection,
      Control: controlSection,
      Property: propertySection,
    },
  });

  return {
    id: cfg.id,
    name: cfg.name,
    nameU: cfg.name,
    uniqueId: `urn:openvisio:master:${cfg.id}`,
    prompt: cfg.prompt,
    iconDataUrl: svgDataUrl(cfg.iconInner),
    pageSheet: { cells: {}, sections: {} },
    shapes: [shape],
  };
}

function createDimensioningStencil(): VStencil {
  const masters: VMaster[] = [
    buildDimensionMaster({
      id: 6001,
      name: 'Horizontal Dimension',
      prompt: 'Measure horizontal distance between two points.',
      kind: 'horizontal',
      beginX: 0,
      beginY: 0,
      endX: 2.0,
      endY: 0,
      offset: 0.5,
      defaultUnits: 'in',
      defaultPrecision: '2',
      iconInner:
        `<line x1="8" y1="34" x2="8" y2="12" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="40" y1="34" x2="40" y2="12" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="8" y1="18" x2="40" y2="18" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<polygon points="8,18 14,15 14,21" fill="${DIM_STROKE}"/>` +
        `<polygon points="40,18 34,15 34,21" fill="${DIM_STROKE}"/>` +
        `<text x="24" y="31" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="9" font-weight="600" fill="${DIM_STROKE}">2.00"</text>`,
    }),
    buildDimensionMaster({
      id: 6002,
      name: 'Vertical Dimension',
      prompt: 'Measure vertical distance between two points.',
      kind: 'vertical',
      beginX: 0,
      beginY: 0,
      endX: 0,
      endY: 1.5,
      offset: 0.5,
      defaultUnits: 'in',
      defaultPrecision: '2',
      iconInner:
        `<line x1="12" y1="8" x2="36" y2="8" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="12" y1="40" x2="36" y2="40" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="19" y1="8" x2="19" y2="40" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<polygon points="19,8 16,14 22,14" fill="${DIM_STROKE}"/>` +
        `<polygon points="19,40 16,34 22,34" fill="${DIM_STROKE}"/>` +
        `<text x="32" y="27" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="9" font-weight="600" fill="${DIM_STROKE}">1.50"</text>`,
    }),
    buildDimensionMaster({
      id: 6003,
      name: 'Aligned Dimension',
      prompt: 'Measure true straight-line distance aligned with endpoints.',
      kind: 'aligned',
      beginX: 0,
      beginY: 0,
      endX: 1.8,
      endY: 0.9,
      offset: 0.5,
      defaultUnits: 'in',
      defaultPrecision: '2',
      iconInner:
        `<line x1="10" y1="36" x2="6" y2="28" stroke="${DIM_STROKE}" stroke-width="1.4"/>` +
        `<line x1="38" y1="22" x2="34" y2="14" stroke="${DIM_STROKE}" stroke-width="1.4"/>` +
        `<line x1="8" y1="31" x2="35" y2="17" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<polygon points="8,31 12,26 15,31" fill="${DIM_STROKE}"/>` +
        `<polygon points="35,17 28,17 31,22" fill="${DIM_STROKE}"/>` +
        `<text x="27" y="37" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="9" font-weight="600" fill="${DIM_STROKE}">2.01"</text>`,
    }),
    buildDimensionMaster({
      id: 6004,
      name: 'Architectural Dimension',
      prompt: 'Architectural dimension with 45-degree tick marks in feet and inches.',
      kind: 'architectural',
      beginX: 0,
      beginY: 0,
      endX: 2.5,
      endY: 0,
      offset: 0.5,
      defaultUnits: 'ft-in',
      defaultPrecision: '2',
      iconInner:
        `<line x1="8" y1="34" x2="8" y2="12" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="40" y1="34" x2="40" y2="12" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="4" y1="18" x2="44" y2="18" stroke="${DIM_STROKE}" stroke-width="1.8"/>` +
        `<line x1="4.5" y1="21.5" x2="11.5" y2="14.5" stroke="${DIM_STROKE}" stroke-width="2.4" stroke-linecap="round"/>` +
        `<line x1="36.5" y1="21.5" x2="43.5" y2="14.5" stroke="${DIM_STROKE}" stroke-width="2.4" stroke-linecap="round"/>` +
        `<text x="24" y="32" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="8.5" font-weight="600" fill="${DIM_STROKE}">0' 2.5"</text>`,
    }),
    buildDimensionMaster({
      id: 6005,
      name: 'Radius Dimension',
      prompt: 'Measure the radius of a circle or arc.',
      kind: 'radius',
      beginX: 0,
      beginY: 0,
      endX: 1.0,
      endY: 0.6,
      offset: 0.35,
      defaultUnits: 'in',
      defaultPrecision: '2',
      defaultPrefix: 'R ',
      iconInner:
        `<circle cx="16" cy="31" r="17" fill="none" stroke="#94A3B8" stroke-width="1.8" stroke-dasharray="3,2"/>` +
        `<circle cx="16" cy="31" r="2.2" fill="${DIM_STROKE}"/>` +
        `<line x1="16" y1="31" x2="31" y2="19" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<polygon points="31,19 24,20 28,25" fill="${DIM_STROKE}"/>` +
        `<text x="36" y="14" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="10" font-weight="700" fill="${DIM_STROKE}">R</text>`,
    }),
    buildDimensionMaster({
      id: 6006,
      name: 'Diameter Dimension',
      prompt: 'Measure the diameter across a circle or cylinder.',
      kind: 'diameter',
      beginX: 0,
      beginY: 0,
      endX: 1.6,
      endY: 0.6,
      offset: 0.35,
      defaultUnits: 'in',
      defaultPrecision: '2',
      defaultPrefix: 'Ø ',
      iconInner:
        `<circle cx="24" cy="24" r="15" fill="none" stroke="#94A3B8" stroke-width="1.8"/>` +
        `<line x1="11" y1="32" x2="37" y2="16" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<polygon points="11,32 18,31 15,26" fill="${DIM_STROKE}"/>` +
        `<polygon points="37,16 30,17 33,22" fill="${DIM_STROKE}"/>` +
        `<text x="36" y="38" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="11" font-weight="700" fill="${DIM_STROKE}">Ø</text>`,
    }),
    buildDimensionMaster({
      id: 6007,
      name: 'Angle Dimension',
      prompt: 'Measure the angle between a ray and the horizontal reference axis.',
      kind: 'angle',
      beginX: 0,
      beginY: 0,
      endX: 1.0,
      endY: 1.0,
      offset: 0.6,
      defaultUnits: 'deg',
      defaultPrecision: '1',
      iconInner:
        `<line x1="9" y1="37" x2="42" y2="37" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<line x1="9" y1="37" x2="33" y2="11" stroke="${DIM_STROKE}" stroke-width="2"/>` +
        `<path d="M29,37 A20,20 0 0,0 23,22" fill="none" stroke="${DIM_STROKE}" stroke-width="1.9"/>` +
        `<polygon points="29,37 26,31 32,31" fill="${DIM_STROKE}"/>` +
        `<text x="35" y="29" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="9" font-weight="600" fill="${DIM_STROKE}">45°</text>`,
    }),
    buildDimensionMaster({
      id: 6008,
      name: 'Coordinate Datum',
      prompt: 'Annotate an (X, Y) datum coordinate relative to page origin.',
      kind: 'datum',
      beginX: 0,
      beginY: 0,
      endX: 0.55,
      endY: 0.45,
      offset: 0.45,
      defaultUnits: 'in',
      defaultPrecision: '2',
      iconInner:
        `<line x1="7" y1="34" x2="21" y2="34" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<line x1="14" y1="27" x2="14" y2="41" stroke="${DIM_STROKE}" stroke-width="1.6"/>` +
        `<circle cx="14" cy="34" r="3.2" fill="${DIM_STROKE}"/>` +
        `<polyline points="14,34 27,18 39,18" fill="none" stroke="${DIM_STROKE}" stroke-width="1.8" stroke-linejoin="round"/>` +
        `<text x="33" y="13" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif" font-size="8.5" font-weight="700" fill="${DIM_STROKE}">(X,Y)</text>`,
    }),
  ];

  return {
    id: 'builtin-dimensioning',
    title: 'Dimensioning - Engineering & Architectural',
    fileName: 'DIMENG_U.vssx',
    readOnly: true,
    masters,
  };
}

/**
 * Return the built-in Visio Pro starter stencils:
 * 1. Sheet Basics (`Sheet Basics.vssx`)
 * 2. Connectors (`CONNEC_U.vssx`)
 * 3. Callouts (`CALLOU_U.vssx`)
 * 4. Dimensioning - Engineering & Architectural (`DIMENG_U.vssx`)
 */
export function createBuiltinStencils(): VStencil[] {
  return [
    {
      id: 'builtin-sheet-basics',
      title: 'Sheet Basics',
      fileName: 'Sheet Basics.vssx',
      readOnly: true,
      masters: [createSheetTitleMaster(), createSheetInfoMaster()],
    },
    createConnectorsStencil(),
    createCalloutsStencil(),
    createDimensioningStencil(),
  ];
}
