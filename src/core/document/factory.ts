/**
 * Canonical Microsoft Visio Factory Cell Tables & Document Model Factories.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 * Coordinate convention: Visio Inches (IN), bottom-left origin, +Y UP,
 * angles in Radians (RAD), counter-clockwise.
 */

import type {
  VCell,
  VConnect,
  VDocument,
  VDocumentMetadata,
  VMaster,
  VPage,
  VRow,
  VSection,
  VShape,
  VShapeSheet,
  VShapeType,
  VStyleSheet,
  VTextRun,
  VisioUnit,
} from '@/types/visio';

const PT_TO_IN = 1 / 72;

function roundCacheValue(value: number): string {
  const normalized = Object.is(value, -0) ? 0 : value;
  if (Number.isInteger(normalized)) {
    return String(normalized);
  }
  return String(Number(normalized.toFixed(10)));
}

/**
 * Standard 24-color Visio indexed color table (indices 0..23).
 * Indices 0..15 match the classic Windows/Visio base palette;
 * indices 16..23 provide the standard extended Visio palette entries.
 */
export const VISIO_STANDARD_COLORS: Record<number, string> = {
  0: '#000000',
  1: '#FFFFFF',
  2: '#FF0000',
  3: '#00FF00',
  4: '#0000FF',
  5: '#FFFF00',
  6: '#FF00FF',
  7: '#00FFFF',
  8: '#800000',
  9: '#008000',
  10: '#000080',
  11: '#808000',
  12: '#800080',
  13: '#008080',
  14: '#C0C0C0',
  15: '#808080',
  16: '#9999FF',
  17: '#993366',
  18: '#FFFFCC',
  19: '#CCFFFF',
  20: '#660066',
  21: '#FF8080',
  22: '#0066CC',
  23: '#CCCCFF',
};

/** Default Visio font face table (Face ID -> Font Family Name). */
export const VISIO_DEFAULT_FACES: Record<number, string> = {
  0: 'Calibri',
  1: 'Segoe UI',
  2: 'Arial',
  3: 'Times New Roman',
  4: 'Consolas',
};

export interface CreateCellOptions {
  unit?: VisioUnit | string;
  formula?: string;
  numericValue?: number;
  err?: string;
}

/** Create a canonical `VCell` with consistent cached string and numeric values. */
export function createCell(
  name: string,
  value: string | number,
  options?: CreateCellOptions,
): VCell {
  const cell: VCell = {
    name,
    value: typeof value === 'number' ? roundCacheValue(value) : value,
  };

  if (options?.numericValue !== undefined) {
    cell.numericValue = Object.is(options.numericValue, -0) ? 0 : options.numericValue;
  } else if (typeof value === 'number') {
    cell.numericValue = Object.is(value, -0) ? 0 : value;
  }

  if (options?.unit !== undefined) {
    cell.unit = options.unit;
  }
  if (options?.formula !== undefined) {
    cell.formula = options.formula;
  }
  if (options?.err !== undefined) {
    cell.err = options.err;
  }

  return cell;
}

/** Shallow-clone a `VCell` (all fields are primitives). */
export function cloneCell(cell: VCell): VCell {
  return { ...cell };
}

function cloneRow(row: VRow): VRow {
  const clonedCells: Record<string, VCell> = {};
  for (const [key, cell] of Object.entries(row.cells)) {
    clonedCells[key] = cloneCell(cell);
  }

  const cloned: VRow = { cells: clonedCells };
  if (row.index !== undefined) {
    cloned.index = row.index;
  }
  if (row.name !== undefined) {
    cloned.name = row.name;
  }
  if (row.type !== undefined) {
    cloned.type = row.type;
  }
  if (row.del !== undefined) {
    cloned.del = row.del;
  }
  return cloned;
}

function cloneSection(section: VSection): VSection {
  const clonedCells: Record<string, VCell> = {};
  for (const [key, cell] of Object.entries(section.cells)) {
    clonedCells[key] = cloneCell(cell);
  }

  const cloned: VSection = {
    name: section.name,
    cells: clonedCells,
    rows: section.rows.map(cloneRow),
  };
  if (section.index !== undefined) {
    cloned.index = section.index;
  }
  return cloned;
}

/** Deep-clone a `VShapeSheet` including all singleton cells, sections, and rows. */
export function cloneSheet(sheet: VShapeSheet): VShapeSheet {
  const cells: Record<string, VCell> = {};
  for (const [key, cell] of Object.entries(sheet.cells)) {
    cells[key] = cloneCell(cell);
  }

  const sections: Record<string, VSection> = {};
  for (const [key, section] of Object.entries(sheet.sections)) {
    sections[key] = cloneSection(section);
  }

  return { cells, sections };
}

/** Visio factory default singleton cells for shapes (bottom of inheritance cascade). */
export const VISIO_FACTORY_SHAPE_CELLS: Record<string, VCell> = {
  // Shape Transform
  PinX: createCell('PinX', 0, { unit: 'IN' }),
  PinY: createCell('PinY', 0, { unit: 'IN' }),
  Width: createCell('Width', 0, { unit: 'IN' }),
  Height: createCell('Height', 0, { unit: 'IN' }),
  LocPinX: createCell('LocPinX', 0, { unit: 'IN', formula: 'Width*0.5' }),
  LocPinY: createCell('LocPinY', 0, { unit: 'IN', formula: 'Height*0.5' }),
  Angle: createCell('Angle', 0, { unit: 'RAD' }),
  FlipX: createCell('FlipX', 0, { unit: 'BOOL' }),
  FlipY: createCell('FlipY', 0, { unit: 'BOOL' }),
  ResizeMode: createCell('ResizeMode', 0, { unit: 'NUM' }),
  DropOnPageScale: createCell('DropOnPageScale', 1, { unit: 'NUM' }),

  // 1-D Endpoints
  BeginX: createCell('BeginX', 0, { unit: 'IN' }),
  BeginY: createCell('BeginY', 0, { unit: 'IN' }),
  EndX: createCell('EndX', 0, { unit: 'IN' }),
  EndY: createCell('EndY', 0, { unit: 'IN' }),

  // Line Format
  LineWeight: createCell('LineWeight', 0.75 * PT_TO_IN, { unit: 'PT', formula: '0.75 pt' }),
  LineColor: createCell('LineColor', '#000000', { unit: 'COLOR' }),
  LinePattern: createCell('LinePattern', 1, { unit: 'NUM' }),
  Rounding: createCell('Rounding', 0, { unit: 'IN' }),
  BeginArrow: createCell('BeginArrow', 0, { unit: 'NUM' }),
  EndArrow: createCell('EndArrow', 0, { unit: 'NUM' }),
  BeginArrowSize: createCell('BeginArrowSize', 2, { unit: 'NUM' }),
  EndArrowSize: createCell('EndArrowSize', 2, { unit: 'NUM' }),
  LineCap: createCell('LineCap', 0, { unit: 'NUM' }),
  LineColorTrans: createCell('LineColorTrans', 0, { unit: 'PER' }),

  // Fill Format
  FillForegnd: createCell('FillForegnd', '#FFFFFF', { unit: 'COLOR' }),
  FillBkgnd: createCell('FillBkgnd', '#FFFFFF', { unit: 'COLOR' }),
  FillPattern: createCell('FillPattern', 1, { unit: 'NUM' }),
  FillForegndTrans: createCell('FillForegndTrans', 0, { unit: 'PER' }),
  FillBkgndTrans: createCell('FillBkgndTrans', 0, { unit: 'PER' }),
  ShdwForegnd: createCell('ShdwForegnd', '#000000', { unit: 'COLOR' }),
  ShdwBkgnd: createCell('ShdwBkgnd', '#000000', { unit: 'COLOR' }),
  ShdwPattern: createCell('ShdwPattern', 0, { unit: 'NUM' }),
  ShapeShdwOffsetX: createCell('ShapeShdwOffsetX', 0, { unit: 'IN' }),
  ShapeShdwOffsetY: createCell('ShapeShdwOffsetY', 0, { unit: 'IN' }),
  ShapeShdwBlur: createCell('ShapeShdwBlur', 0, { unit: 'IN' }),
  ShapeShdwType: createCell('ShapeShdwType', 0, { unit: 'NUM' }),

  // Text Transform
  TxtPinX: createCell('TxtPinX', 0, { unit: 'IN', formula: 'Width*0.5' }),
  TxtPinY: createCell('TxtPinY', 0, { unit: 'IN', formula: 'Height*0.5' }),
  TxtWidth: createCell('TxtWidth', 0, { unit: 'IN', formula: 'Width*1' }),
  TxtHeight: createCell('TxtHeight', 0, { unit: 'IN', formula: 'Height*1' }),
  TxtLocPinX: createCell('TxtLocPinX', 0, { unit: 'IN', formula: 'TxtWidth*0.5' }),
  TxtLocPinY: createCell('TxtLocPinY', 0, { unit: 'IN', formula: 'TxtHeight*0.5' }),
  TxtAngle: createCell('TxtAngle', 0, { unit: 'RAD' }),

  // Text Block Format
  LeftMargin: createCell('LeftMargin', 4 * PT_TO_IN, { unit: 'PT', formula: '4 pt' }),
  RightMargin: createCell('RightMargin', 4 * PT_TO_IN, { unit: 'PT', formula: '4 pt' }),
  TopMargin: createCell('TopMargin', 4 * PT_TO_IN, { unit: 'PT', formula: '4 pt' }),
  BottomMargin: createCell('BottomMargin', 4 * PT_TO_IN, { unit: 'PT', formula: '4 pt' }),
  VerticalAlign: createCell('VerticalAlign', 1, { unit: 'NUM' }),
  TextBkgnd: createCell('TextBkgnd', 0, { unit: 'COLOR' }),
  TextBkgndTrans: createCell('TextBkgndTrans', 0, { unit: 'PER' }),
  DefaultTabStop: createCell('DefaultTabStop', 0.5, { unit: 'IN' }),

  // Protection
  LockWidth: createCell('LockWidth', 0, { unit: 'BOOL' }),
  LockHeight: createCell('LockHeight', 0, { unit: 'BOOL' }),
  LockMoveX: createCell('LockMoveX', 0, { unit: 'BOOL' }),
  LockMoveY: createCell('LockMoveY', 0, { unit: 'BOOL' }),
  LockAspect: createCell('LockAspect', 0, { unit: 'BOOL' }),
  LockDelete: createCell('LockDelete', 0, { unit: 'BOOL' }),
  LockBegin: createCell('LockBegin', 0, { unit: 'BOOL' }),
  LockEnd: createCell('LockEnd', 0, { unit: 'BOOL' }),
  LockRotate: createCell('LockRotate', 0, { unit: 'BOOL' }),
  LockVtxEdit: createCell('LockVtxEdit', 0, { unit: 'BOOL' }),
  LockTextEdit: createCell('LockTextEdit', 0, { unit: 'BOOL' }),
  LockFormat: createCell('LockFormat', 0, { unit: 'BOOL' }),
  LockGroup: createCell('LockGroup', 0, { unit: 'BOOL' }),
  LockSelect: createCell('LockSelect', 0, { unit: 'BOOL' }),

  // Miscellaneous
  NoObjHandles: createCell('NoObjHandles', 0, { unit: 'BOOL' }),
  NonPrinting: createCell('NonPrinting', 0, { unit: 'BOOL' }),
  NoCtlHandles: createCell('NoCtlHandles', 0, { unit: 'BOOL' }),
  HideText: createCell('HideText', 0, { unit: 'BOOL' }),
  GlueType: createCell('GlueType', 0, { unit: 'NUM' }),
  ObjType: createCell('ObjType', 0, { unit: 'NUM' }),
  Comment: createCell('Comment', '', { unit: 'STR' }),
  BegTrigger: createCell('BegTrigger', 0, { unit: 'NUM' }),
  EndTrigger: createCell('EndTrigger', 0, { unit: 'NUM' }),
  LayerMember: createCell('LayerMember', '', { unit: 'STR' }),

  // Shape Layout
  ShapeRouteStyle: createCell('ShapeRouteStyle', 16, { unit: 'NUM' }),
  ConLineRouteExt: createCell('ConLineRouteExt', 0, { unit: 'NUM' }),
  ConLineJumpCode: createCell('ConLineJumpCode', 0, { unit: 'NUM' }),
  ConLineJumpStyle: createCell('ConLineJumpStyle', 0, { unit: 'NUM' }),
  ShapePlowCode: createCell('ShapePlowCode', 0, { unit: 'NUM' }),
  ShapeFixedCode: createCell('ShapeFixedCode', 0, { unit: 'NUM' }),
};

/** Visio factory default PageSheet cells (US Letter Portrait, 1:1 scale). */
export const VISIO_FACTORY_PAGE_CELLS: Record<string, VCell> = {
  PageWidth: createCell('PageWidth', 8.5, { unit: 'IN', formula: '8.5 in' }),
  PageHeight: createCell('PageHeight', 11, { unit: 'IN', formula: '11 in' }),
  PageScale: createCell('PageScale', 1, { unit: 'IN', formula: '1 in' }),
  DrawingScale: createCell('DrawingScale', 1, { unit: 'IN', formula: '1 in' }),
  DrawingSizeType: createCell('DrawingSizeType', 0, { unit: 'NUM' }),
  DrawingScaleType: createCell('DrawingScaleType', 0, { unit: 'NUM' }),
  ShdwOffsetX: createCell('ShdwOffsetX', 0.125, { unit: 'IN', formula: '0.125 in' }),
  ShdwOffsetY: createCell('ShdwOffsetY', -0.125, { unit: 'IN', formula: '-0.125 in' }),
  PageLeftMargin: createCell('PageLeftMargin', 0.25, { unit: 'IN', formula: '0.25 in' }),
  PageRightMargin: createCell('PageRightMargin', 0.25, { unit: 'IN', formula: '0.25 in' }),
  PageTopMargin: createCell('PageTopMargin', 0.25, { unit: 'IN', formula: '0.25 in' }),
  PageBottomMargin: createCell('PageBottomMargin', 0.25, { unit: 'IN', formula: '0.25 in' }),
  PaperKind: createCell('PaperKind', 1, { unit: 'NUM' }), // Letter
  PrintPageOrientation: createCell('PrintPageOrientation', 1, { unit: 'NUM' }), // Portrait
  PrintFitOnPages: createCell('PrintFitOnPages', 0, { unit: 'BOOL' }),
  PrintPagesAcross: createCell('PrintPagesAcross', 1, { unit: 'NUM' }),
  PrintPagesDown: createCell('PrintPagesDown', 1, { unit: 'NUM' }),
  PrintGrid: createCell('PrintGrid', 0, { unit: 'BOOL' }),
  PrintTile: createCell('PrintTile', 0, { unit: 'BOOL' }),
  ScaleX: createCell('ScaleX', 1, { unit: 'NUM' }),
  ScaleY: createCell('ScaleY', 1, { unit: 'NUM' }),
  CenterX: createCell('CenterX', 0, { unit: 'IN' }),
  CenterY: createCell('CenterY', 0, { unit: 'IN' }),
  OnPage: createCell('OnPage', 1, { unit: 'BOOL' }),
  UIVisibility: createCell('UIVisibility', 0, { unit: 'NUM' }),
  XRulerDensity: createCell('XRulerDensity', 32, { unit: 'NUM' }),
  YRulerDensity: createCell('YRulerDensity', 32, { unit: 'NUM' }),
  XRulerOrigin: createCell('XRulerOrigin', 0, { unit: 'IN' }),
  YRulerOrigin: createCell('YRulerOrigin', 0, { unit: 'IN' }),
  XGridDensity: createCell('XGridDensity', 8, { unit: 'NUM' }),
  YGridDensity: createCell('YGridDensity', 8, { unit: 'NUM' }),
  XGridSpacing: createCell('XGridSpacing', 0.25, { unit: 'IN', formula: '0.25 in' }),
  YGridSpacing: createCell('YGridSpacing', 0.25, { unit: 'IN', formula: '0.25 in' }),
  XGridOrigin: createCell('XGridOrigin', 0, { unit: 'IN' }),
  YGridOrigin: createCell('YGridOrigin', 0, { unit: 'IN' }),
};

/** Visio factory default DocumentSheet cells. */
export const VISIO_FACTORY_DOCUMENT_CELLS: Record<string, VCell> = {
  OutputFormat: createCell('OutputFormat', 0, { unit: 'NUM' }),
  LockPreview: createCell('LockPreview', 0, { unit: 'BOOL' }),
  AddMarkup: createCell('AddMarkup', 0, { unit: 'BOOL' }),
  ViewMarkup: createCell('ViewMarkup', 0, { unit: 'BOOL' }),
  DocLangID: createCell('DocLangID', 1033, { unit: 'NUM' }),
  DefaultTabStop: createCell('DefaultTabStop', 0.5, { unit: 'IN', formula: '0.5 in' }),
  PreviewQuality: createCell('PreviewQuality', 0, { unit: 'NUM' }),
  PreviewScope: createCell('PreviewScope', 1, { unit: 'NUM' }),
};

/** Factory defaults for rows inside common Visio tabular ShapeSheet sections. */
export const VISIO_FACTORY_SECTION_ROW_DEFAULTS: Record<string, Record<string, VCell>> = {
  Character: {
    Font: createCell('Font', 0, { unit: 'NUM' }),
    Color: createCell('Color', '#000000', { unit: 'COLOR' }),
    Style: createCell('Style', 0, { unit: 'NUM' }),
    Case: createCell('Case', 0, { unit: 'NUM' }),
    Pos: createCell('Pos', 0, { unit: 'NUM' }),
    FontScale: createCell('FontScale', 1, { unit: 'PER' }),
    Size: createCell('Size', 12 * PT_TO_IN, { unit: 'PT', formula: '12 pt' }),
    DblUnderline: createCell('DblUnderline', 0, { unit: 'BOOL' }),
    Overline: createCell('Overline', 0, { unit: 'BOOL' }),
    Strikethru: createCell('Strikethru', 0, { unit: 'BOOL' }),
    Highlight: createCell('Highlight', 0, { unit: 'BOOL' }),
    DoubleStrikethrough: createCell('DoubleStrikethrough', 0, { unit: 'BOOL' }),
    Letterspace: createCell('Letterspace', 0, { unit: 'PT' }),
    ColorTrans: createCell('ColorTrans', 0, { unit: 'PER' }),
  },
  Paragraph: {
    IndFirst: createCell('IndFirst', 0, { unit: 'IN' }),
    IndLeft: createCell('IndLeft', 0, { unit: 'IN' }),
    IndRight: createCell('IndRight', 0, { unit: 'IN' }),
    SpLine: createCell('SpLine', -1.2, { unit: 'NUM' }),
    SpBefore: createCell('SpBefore', 0, { unit: 'PT' }),
    SpAfter: createCell('SpAfter', 0, { unit: 'PT' }),
    HorzAlign: createCell('HorzAlign', 1, { unit: 'NUM' }),
    Bullet: createCell('Bullet', 0, { unit: 'NUM' }),
    BulletStr: createCell('BulletStr', '', { unit: 'STR' }),
    BulletFont: createCell('BulletFont', 0, { unit: 'NUM' }),
    BulletSize: createCell('BulletSize', -1, { unit: 'PT' }),
    TextPosAfterBullet: createCell('TextPosAfterBullet', 0, { unit: 'IN' }),
    Flags: createCell('Flags', 0, { unit: 'NUM' }),
  },
  Layer: {
    Name: createCell('Name', '', { unit: 'STR' }),
    NameUniv: createCell('NameUniv', '', { unit: 'STR' }),
    Color: createCell('Color', 255, { unit: 'COLOR' }),
    Status: createCell('Status', 0, { unit: 'NUM' }),
    Visible: createCell('Visible', 1, { unit: 'BOOL' }),
    Print: createCell('Print', 1, { unit: 'BOOL' }),
    Active: createCell('Active', 0, { unit: 'BOOL' }),
    Lock: createCell('Lock', 0, { unit: 'BOOL' }),
    Snap: createCell('Snap', 1, { unit: 'BOOL' }),
    Glue: createCell('Glue', 1, { unit: 'BOOL' }),
    ColorTrans: createCell('ColorTrans', 0, { unit: 'PER' }),
  },
  Property: {
    Label: createCell('Label', '', { unit: 'STR' }),
    Prompt: createCell('Prompt', '', { unit: 'STR' }),
    Type: createCell('Type', 0, { unit: 'NUM' }),
    Format: createCell('Format', '', { unit: 'STR' }),
    Value: createCell('Value', '', { unit: 'STR' }),
    SortKey: createCell('SortKey', '', { unit: 'STR' }),
    Invisible: createCell('Invisible', 0, { unit: 'BOOL' }),
    Ask: createCell('Ask', 0, { unit: 'BOOL' }),
    Calendar: createCell('Calendar', 0, { unit: 'NUM' }),
    LangID: createCell('LangID', 1033, { unit: 'NUM' }),
  },
  Connection: {
    X: createCell('X', 0, { unit: 'IN' }),
    Y: createCell('Y', 0, { unit: 'IN' }),
    DirX: createCell('DirX', 0, { unit: 'NUM' }),
    DirY: createCell('DirY', 0, { unit: 'NUM' }),
    Type: createCell('Type', 0, { unit: 'NUM' }),
    AutoGen: createCell('AutoGen', 0, { unit: 'BOOL' }),
    Prompt: createCell('Prompt', '', { unit: 'STR' }),
  },
  Control: {
    X: createCell('X', 0, { unit: 'IN' }),
    Y: createCell('Y', 0, { unit: 'IN' }),
    XDyn: createCell('XDyn', 0, { unit: 'IN' }),
    YDyn: createCell('YDyn', 0, { unit: 'IN' }),
    XCon: createCell('XCon', 0, { unit: 'NUM' }),
    YCon: createCell('YCon', 0, { unit: 'NUM' }),
    CanGlue: createCell('CanGlue', 0, { unit: 'BOOL' }),
    Tip: createCell('Tip', '', { unit: 'STR' }),
  },
};

export interface GeometrySectionOptions {
  noFill?: boolean;
  noLine?: boolean;
  index?: number;
}

/**
 * Create a closed rectangular Geometry section using parametric `Width*...` / `Height*...`
 * formulas (MoveTo + 4 LineTo rows).
 */
export function createRectGeometrySection(
  width: number,
  height: number,
  options?: GeometrySectionOptions,
): VSection {
  const index = options?.index ?? 0;
  const geomRef = `Geometry${index + 1}`;
  const noFill = options?.noFill ? 1 : 0;
  const noLine = options?.noLine ? 1 : 0;

  return {
    name: 'Geometry',
    index,
    cells: {
      NoFill: createCell('NoFill', noFill, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', noLine, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
    },
    rows: [
      {
        index: 1,
        type: 'MoveTo',
        cells: {
          X: createCell('X', 0, { unit: 'IN', formula: 'Width*0' }),
          Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }),
        },
      },
      {
        index: 2,
        type: 'LineTo',
        cells: {
          X: createCell('X', width, { unit: 'IN', formula: 'Width*1' }),
          Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }),
        },
      },
      {
        index: 3,
        type: 'LineTo',
        cells: {
          X: createCell('X', width, { unit: 'IN', formula: 'Width*1' }),
          Y: createCell('Y', height, { unit: 'IN', formula: 'Height*1' }),
        },
      },
      {
        index: 4,
        type: 'LineTo',
        cells: {
          X: createCell('X', 0, { unit: 'IN', formula: 'Width*0' }),
          Y: createCell('Y', height, { unit: 'IN', formula: 'Height*1' }),
        },
      },
      {
        index: 5,
        type: 'LineTo',
        cells: {
          X: createCell('X', 0, { unit: 'IN', formula: `${geomRef}.X1` }),
          Y: createCell('Y', 0, { unit: 'IN', formula: `${geomRef}.Y1` }),
        },
      },
    ],
  };
}

/**
 * Create a parametric elliptical Geometry section (single `Ellipse` row with `X, Y, A, B, C, D`).
 */
export function createEllipseGeometrySection(
  width: number,
  height: number,
  options?: GeometrySectionOptions,
): VSection {
  const index = options?.index ?? 0;
  const noFill = options?.noFill ? 1 : 0;
  const noLine = options?.noLine ? 1 : 0;

  return {
    name: 'Geometry',
    index,
    cells: {
      NoFill: createCell('NoFill', noFill, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', noLine, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
    },
    rows: [
      {
        index: 1,
        type: 'Ellipse',
        cells: {
          X: createCell('X', width * 0.5, { unit: 'IN', formula: 'Width*0.5' }),
          Y: createCell('Y', height * 0.5, { unit: 'IN', formula: 'Height*0.5' }),
          A: createCell('A', width, { unit: 'IN', formula: 'Width*1' }),
          B: createCell('B', height * 0.5, { unit: 'IN', formula: 'Height*0.5' }),
          C: createCell('C', width * 0.5, { unit: 'IN', formula: 'Width*0.5' }),
          D: createCell('D', height, { unit: 'IN', formula: 'Height*1' }),
        },
      },
    ],
  };
}

/**
 * Create a 1-D line Geometry section (`NoFill=1`, MoveTo `(0, 0)`, LineTo `(width, 0)`).
 */
export function createLineGeometrySection(
  width: number,
  options?: { index?: number },
): VSection {
  const index = options?.index ?? 0;

  return {
    name: 'Geometry',
    index,
    cells: {
      NoFill: createCell('NoFill', 1, { unit: 'BOOL' }),
      NoLine: createCell('NoLine', 0, { unit: 'BOOL' }),
      NoShow: createCell('NoShow', 0, { unit: 'BOOL' }),
      NoSnap: createCell('NoSnap', 0, { unit: 'BOOL' }),
    },
    rows: [
      {
        index: 1,
        type: 'MoveTo',
        cells: {
          X: createCell('X', 0, { unit: 'IN', formula: 'Width*0' }),
          Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }),
        },
      },
      {
        index: 2,
        type: 'LineTo',
        cells: {
          X: createCell('X', width, { unit: 'IN', formula: 'Width*1' }),
          Y: createCell('Y', 0, { unit: 'IN', formula: 'Height*0' }),
        },
      },
    ],
  };
}

/** Create a `VStyleSheet` with optional inheritance links and sheet contents. */
export function createStyleSheet(
  id: number,
  name: string,
  overrides?: Partial<Omit<VStyleSheet, 'id' | 'name'>>,
): VStyleSheet {
  const styleSheet: VStyleSheet = {
    id,
    name,
    nameU: overrides?.nameU ?? name,
    sheet: overrides?.sheet ? cloneSheet(overrides.sheet) : { cells: {}, sections: {} },
  };

  if (overrides?.lineStyle !== undefined) {
    styleSheet.lineStyle = overrides.lineStyle;
  }
  if (overrides?.fillStyle !== undefined) {
    styleSheet.fillStyle = overrides.fillStyle;
  }
  if (overrides?.textStyle !== undefined) {
    styleSheet.textStyle = overrides.textStyle;
  }

  return styleSheet;
}

/**
 * Create the 5 baseline Visio style sheets matching real Microsoft Visio IDs:
 * - 0: `No Style`
 * - 1: `Text Only`
 * - 2: `None`
 * - 3: `Normal` (Visio Blue accent theme default)
 * - 10: `Guide`
 */
export function createDefaultStyleSheets(): Record<number, VStyleSheet> {
  return {
    0: createStyleSheet(0, 'No Style'),
    1: createStyleSheet(1, 'Text Only', {
      lineStyle: 0,
      fillStyle: 0,
      textStyle: 0,
      sheet: {
        cells: {
          LinePattern: createCell('LinePattern', 0, { unit: 'NUM' }),
          FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
        },
        sections: {
          Character: {
            name: 'Character',
            cells: {},
            rows: [
              {
                index: 0,
                cells: {
                  Font: createCell('Font', 0, { unit: 'NUM' }),
                  Color: createCell('Color', '#000000', { unit: 'COLOR' }),
                  Size: createCell('Size', 12 * PT_TO_IN, { unit: 'PT', formula: '12 pt' }),
                },
              },
            ],
          },
          Paragraph: {
            name: 'Paragraph',
            cells: {},
            rows: [
              {
                index: 0,
                cells: {
                  HorzAlign: createCell('HorzAlign', 1, { unit: 'NUM' }),
                },
              },
            ],
          },
        },
      },
    }),
    2: createStyleSheet(2, 'None', {
      lineStyle: 0,
      fillStyle: 0,
      textStyle: 0,
      sheet: {
        cells: {
          LinePattern: createCell('LinePattern', 0, { unit: 'NUM' }),
          FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
        },
        sections: {},
      },
    }),
    3: createStyleSheet(3, 'Normal', {
      lineStyle: 0,
      fillStyle: 0,
      textStyle: 0,
      sheet: {
        cells: {
          LineWeight: createCell('LineWeight', 0.75 * PT_TO_IN, { unit: 'PT', formula: '0.75 pt' }),
          LineColor: createCell('LineColor', '#2B579A', { unit: 'COLOR' }),
          LinePattern: createCell('LinePattern', 1, { unit: 'NUM' }),
          FillForegnd: createCell('FillForegnd', '#FFFFFF', { unit: 'COLOR' }),
          FillBkgnd: createCell('FillBkgnd', '#E8EEF5', { unit: 'COLOR' }),
          FillPattern: createCell('FillPattern', 1, { unit: 'NUM' }),
        },
        sections: {
          Character: {
            name: 'Character',
            cells: {},
            rows: [
              {
                index: 0,
                cells: {
                  Font: createCell('Font', 0, { unit: 'NUM' }),
                  Color: createCell('Color', '#000000', { unit: 'COLOR' }),
                  Size: createCell('Size', 12 * PT_TO_IN, { unit: 'PT', formula: '12 pt' }),
                },
              },
            ],
          },
          Paragraph: {
            name: 'Paragraph',
            cells: {},
            rows: [
              {
                index: 0,
                cells: {
                  HorzAlign: createCell('HorzAlign', 1, { unit: 'NUM' }),
                },
              },
            ],
          },
        },
      },
    }),
    10: createStyleSheet(10, 'Guide', {
      lineStyle: 0,
      fillStyle: 0,
      textStyle: 0,
      sheet: {
        cells: {
          LineWeight: createCell('LineWeight', 0.5 * PT_TO_IN, { unit: 'PT', formula: '0.5 pt' }),
          LineColor: createCell('LineColor', '#3399FF', { unit: 'COLOR' }),
          LinePattern: createCell('LinePattern', 2, { unit: 'NUM' }),
          FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
        },
        sections: {},
      },
    }),
  };
}

export interface CreateShapeOptions {
  id?: number;
  name?: string;
  nameU?: string;
  type?: VShapeType;
  pinX?: number;
  pinY?: number;
  width?: number;
  height?: number;
  angle?: number;
  fillForegnd?: string;
  lineColor?: string;
  lineWeightPt?: number;
  text?: string | VTextRun[];
  masterId?: number;
  masterShapeId?: number;
  lineStyle?: number;
  fillStyle?: number;
  textStyle?: number;
  geometry?: 'rect' | 'ellipse' | 'line' | 'none';
  cells?: Record<string, VCell>;
  sections?: Record<string, VSection>;
  shapes?: VShape[];
}

/** Create a canonical `VShape` in Visio internal coordinates (IN, bottom-left Y-up, RAD). */
export function createShape(options?: CreateShapeOptions): VShape {
  const id = options?.id ?? 1;
  const type: VShapeType = options?.type ?? 'Shape';
  const name = options?.name ?? `Sheet.${id}`;
  const nameU = options?.nameU ?? name;
  const geometry = options?.geometry ?? (type === 'Group' ? 'none' : 'rect');
  const width = options?.width ?? 1;
  const height = options?.height ?? (geometry === 'line' ? 0 : 1);
  const pinX = options?.pinX ?? 0;
  const pinY = options?.pinY ?? 0;
  const angle = options?.angle ?? 0;

  const cells: Record<string, VCell> = {
    PinX: createCell('PinX', pinX, { unit: 'IN', formula: `${roundCacheValue(pinX)} in` }),
    PinY: createCell('PinY', pinY, { unit: 'IN', formula: `${roundCacheValue(pinY)} in` }),
    Width: createCell('Width', width, { unit: 'IN', formula: `${roundCacheValue(width)} in` }),
    Height: createCell('Height', height, { unit: 'IN', formula: `${roundCacheValue(height)} in` }),
    LocPinX: createCell('LocPinX', width * 0.5, { unit: 'IN', formula: 'Width*0.5' }),
    LocPinY: createCell('LocPinY', height * 0.5, { unit: 'IN', formula: 'Height*0.5' }),
    Angle: createCell('Angle', angle, { unit: 'RAD', formula: `${roundCacheValue(angle)} rad` }),
    TxtPinX: createCell('TxtPinX', width * 0.5, { unit: 'IN', formula: 'Width*0.5' }),
    TxtPinY: createCell('TxtPinY', height * 0.5, { unit: 'IN', formula: 'Height*0.5' }),
    TxtWidth: createCell('TxtWidth', width, { unit: 'IN', formula: 'Width*1' }),
    TxtHeight: createCell('TxtHeight', height, { unit: 'IN', formula: 'Height*1' }),
    TxtLocPinX: createCell('TxtLocPinX', width * 0.5, { unit: 'IN', formula: 'TxtWidth*0.5' }),
    TxtLocPinY: createCell('TxtLocPinY', height * 0.5, { unit: 'IN', formula: 'TxtHeight*0.5' }),
  };

  if (options?.fillForegnd !== undefined) {
    cells.FillForegnd = createCell('FillForegnd', options.fillForegnd, { unit: 'COLOR' });
  }
  if (options?.lineColor !== undefined) {
    cells.LineColor = createCell('LineColor', options.lineColor, { unit: 'COLOR' });
  }
  if (options?.lineWeightPt !== undefined) {
    cells.LineWeight = createCell('LineWeight', options.lineWeightPt * PT_TO_IN, {
      unit: 'PT',
      formula: `${roundCacheValue(options.lineWeightPt)} pt`,
    });
  }
  if (options?.cells) {
    for (const [key, cell] of Object.entries(options.cells)) {
      cells[key] = cloneCell(cell);
    }
  }

  const sections: Record<string, VSection> = {};
  if (geometry === 'rect') {
    sections['Geometry:0'] = createRectGeometrySection(width, height);
  } else if (geometry === 'ellipse') {
    sections['Geometry:0'] = createEllipseGeometrySection(width, height);
  } else if (geometry === 'line') {
    sections['Geometry:0'] = createLineGeometrySection(width);
  }

  if (options?.sections) {
    for (const [key, section] of Object.entries(options.sections)) {
      sections[key] = cloneSection(section);
    }
  }

  const shape: VShape = {
    id,
    name,
    nameU,
    type,
    sheet: { cells, sections },
    shapes: options?.shapes ? [...options.shapes] : [],
  };

  if (options?.masterId !== undefined) {
    shape.masterId = options.masterId;
  }
  if (options?.masterShapeId !== undefined) {
    shape.masterShapeId = options.masterShapeId;
  }
  if (options?.lineStyle !== undefined) {
    shape.lineStyle = options.lineStyle;
  }
  if (options?.fillStyle !== undefined) {
    shape.fillStyle = options.fillStyle;
  }
  if (options?.textStyle !== undefined) {
    shape.textStyle = options.textStyle;
  }
  if (options?.text !== undefined) {
    shape.text =
      typeof options.text === 'string'
        ? [{ text: options.text, cp: 0, pp: 0 }]
        : options.text.map((run) => ({ ...run }));
  }

  return shape;
}

export interface CreateConnectorShapeOptions {
  id?: number;
  name?: string;
  beginX: number;
  beginY: number;
  endX: number;
  endY: number;
  lineColor?: string;
  lineWeightPt?: number;
  endArrow?: number;
  beginArrow?: number;
  routeStyle?: number;
  text?: string;
}

/**
 * Create a 1-D connector shape (`ObjType = 2`) deriving `Width`, `Height = 0`,
 * `Angle`, `PinX/Y`, `LocPinX/Y`, and line geometry from `BeginX/Y` and `EndX/Y`.
 */
export function createConnectorShape(options: CreateConnectorShapeOptions): VShape {
  const dx = options.endX - options.beginX;
  const dy = options.endY - options.beginY;
  const width = Math.hypot(dx, dy);
  const height = 0;
  const angle = Math.atan2(dy, dx);
  const pinX = (options.beginX + options.endX) / 2;
  const pinY = (options.beginY + options.endY) / 2;
  const id = options.id ?? 1;
  const name = options.name ?? `Dynamic connector.${id}`;

  const connectorCells: Record<string, VCell> = {
    BeginX: createCell('BeginX', options.beginX, {
      unit: 'IN',
      formula: `${roundCacheValue(options.beginX)} in`,
    }),
    BeginY: createCell('BeginY', options.beginY, {
      unit: 'IN',
      formula: `${roundCacheValue(options.beginY)} in`,
    }),
    EndX: createCell('EndX', options.endX, {
      unit: 'IN',
      formula: `${roundCacheValue(options.endX)} in`,
    }),
    EndY: createCell('EndY', options.endY, {
      unit: 'IN',
      formula: `${roundCacheValue(options.endY)} in`,
    }),
    ObjType: createCell('ObjType', 2, { unit: 'NUM' }),
    FillPattern: createCell('FillPattern', 0, { unit: 'NUM' }),
    BeginArrow: createCell('BeginArrow', options.beginArrow ?? 0, { unit: 'NUM' }),
    EndArrow: createCell('EndArrow', options.endArrow ?? 4, { unit: 'NUM' }),
    ShapeRouteStyle: createCell('ShapeRouteStyle', options.routeStyle ?? 16, { unit: 'NUM' }),
  };

  return createShape({
    id,
    name,
    nameU: name,
    type: 'Shape',
    pinX,
    pinY,
    width,
    height,
    angle,
    lineColor: options.lineColor ?? '#000000',
    lineWeightPt: options.lineWeightPt ?? 0.75,
    geometry: 'line',
    cells: connectorCells,
    text: options.text,
  });
}

export interface CreateMasterOptions {
  id: number;
  name: string;
  nameU?: string;
  prompt?: string;
  iconDataUrl?: string;
  shapes?: VShape[];
  pageSheet?: VShapeSheet;
}

/** Create a canonical `VMaster` definition for stencils and document master collections. */
export function createMaster(options: CreateMasterOptions): VMaster {
  const master: VMaster = {
    id: options.id,
    name: options.name,
    nameU: options.nameU ?? options.name,
    pageSheet: options.pageSheet ? cloneSheet(options.pageSheet) : { cells: {}, sections: {} },
    shapes: options.shapes ? [...options.shapes] : [],
  };

  if (options.prompt !== undefined) {
    master.prompt = options.prompt;
  }
  if (options.iconDataUrl !== undefined) {
    master.iconDataUrl = options.iconDataUrl;
  }

  return master;
}

export interface CreatePageOptions {
  id?: number;
  name?: string;
  nameU?: string;
  isBackground?: boolean;
  backPageId?: number;
  width?: number;
  height?: number;
  pageScale?: number;
  drawingScale?: number;
  shapes?: VShape[];
  connects?: VConnect[];
}

/** Create a canonical `VPage` initialized with cloned factory PageSheet defaults. */
export function createPage(options?: CreatePageOptions): VPage {
  const id = options?.id ?? 0;
  const name = options?.name ?? `Page-${id + 1}`;
  const nameU = options?.nameU ?? name;

  const pageSheet = cloneSheet({ cells: VISIO_FACTORY_PAGE_CELLS, sections: {} });
  if (options?.width !== undefined) {
    pageSheet.cells.PageWidth = createCell('PageWidth', options.width, {
      unit: 'IN',
      formula: `${roundCacheValue(options.width)} in`,
    });
  }
  if (options?.height !== undefined) {
    pageSheet.cells.PageHeight = createCell('PageHeight', options.height, {
      unit: 'IN',
      formula: `${roundCacheValue(options.height)} in`,
    });
  }
  if (options?.pageScale !== undefined) {
    pageSheet.cells.PageScale = createCell('PageScale', options.pageScale, {
      unit: 'IN',
      formula: `${roundCacheValue(options.pageScale)} in`,
    });
  }
  if (options?.drawingScale !== undefined) {
    pageSheet.cells.DrawingScale = createCell('DrawingScale', options.drawingScale, {
      unit: 'IN',
      formula: `${roundCacheValue(options.drawingScale)} in`,
    });
  }
  const finalW = pageSheet.cells.PageWidth?.numericValue ?? 8.5;
  const finalH = pageSheet.cells.PageHeight?.numericValue ?? 11;
  const inferredOrient = finalW > finalH ? 2 : 1;
  pageSheet.cells.PrintPageOrientation = createCell('PrintPageOrientation', inferredOrient, {
    unit: 'NUM',
  });

  const page: VPage = {
    id,
    name,
    nameU,
    isBackground: options?.isBackground ?? false,
    sheet: pageSheet,
    shapes: options?.shapes ? [...options.shapes] : [],
    connects: options?.connects ? options.connects.map((c) => ({ ...c })) : [],
  };

  if (options?.backPageId !== undefined) {
    page.backPageId = options.backPageId;
  }

  return page;
}

export interface CreateDocumentOptions {
  title?: string;
  creator?: string;
  subject?: string;
  manager?: string;
  company?: string;
  category?: string;
  keywords?: string;
  description?: string;
  hyperlinkBase?: string;
  template?: string;
  language?: string;
  lastModifiedBy?: string;
  lastPrintedAt?: string;
  customProperties?: Record<string, string>;
  fileName?: string;
  sourceFormat?: VDocumentMetadata['sourceFormat'];
  pages?: VPage[];
  masters?: Record<number, VMaster>;
  masterOrder?: number[];
  styleSheets?: Record<number, VStyleSheet>;
}

/** Create a canonical `VDocument` with factory document cells, colors, faces, styles, and pages. */
export function createDocument(options?: CreateDocumentOptions): VDocument {
  const now = new Date().toISOString();
  const title = options?.title ?? 'Drawing1';
  const metadata: VDocumentMetadata = {
    title,
    creator: options?.creator ?? 'OpenVisio Pro',
    createdAt: now,
    modifiedAt: now,
    sourceFormat: options?.sourceFormat ?? 'new',
    fileName: options?.fileName ?? `${title}.vsdx`,
  };
  if (options?.subject !== undefined) metadata.subject = options.subject;
  if (options?.manager !== undefined) metadata.manager = options.manager;
  if (options?.company !== undefined) metadata.company = options.company;
  if (options?.category !== undefined) metadata.category = options.category;
  if (options?.keywords !== undefined) metadata.keywords = options.keywords;
  if (options?.description !== undefined) metadata.description = options.description;
  if (options?.hyperlinkBase !== undefined) metadata.hyperlinkBase = options.hyperlinkBase;
  if (options?.template !== undefined) metadata.template = options.template;
  if (options?.language !== undefined) metadata.language = options.language;
  if (options?.lastModifiedBy !== undefined) metadata.lastModifiedBy = options.lastModifiedBy;
  if (options?.lastPrintedAt !== undefined) metadata.lastPrintedAt = options.lastPrintedAt;
  if (options?.customProperties !== undefined) {
    metadata.customProperties = { ...options.customProperties };
  }

  const doc: VDocument = {
    metadata,
    documentSheet: cloneSheet({ cells: VISIO_FACTORY_DOCUMENT_CELLS, sections: {} }),
    colors: { ...VISIO_STANDARD_COLORS },
    faceNames: { ...VISIO_DEFAULT_FACES },
    styleSheets: options?.styleSheets ?? createDefaultStyleSheets(),
    masters: options?.masters ?? {},
    pages: options?.pages ?? [createPage({ id: 0, name: 'Page-1' })],
  };
  if (options?.masterOrder !== undefined) {
    doc.masterOrder = [...options.masterOrder];
  }
  return doc;
}

export interface ShapeStylePreset {
  label: string;
  fill: string;
  line: string;
  text: string;
}

export const SHAPE_STYLE_PRESETS: readonly ShapeStylePreset[] = [
  { label: 'Default', fill: '#FFFFFF', line: '#000000', text: '#000000' },
  { label: 'Installing', fill: '#EBF1DF', line: '#00B050', text: '#00B050' },
  { label: 'Verification', fill: '#C6D8F0', line: '#0070C0', text: '#0070C0' },
  { label: 'Removal', fill: '#F2DCDA', line: '#FF0000', text: '#FF0000' },
  { label: 'Outside Agency', fill: '#EAE0D6', line: '#996633', text: '#996633' },
  { label: 'Future', fill: '#EEEAF2', line: '#8E30A0', text: '#8E30A0' },
  { label: 'Modified', fill: '#FBE8F7', line: '#FF33CC', text: '#FF33CC' },
];

/**
 * Recursively walk all shapes and nested group sub-shapes on a page
 * and return the next unused positive shape ID (`maxId + 1`).
 */
export function getNextShapeId(page: VPage): number {
  let maxId = 0;

  const visit = (shapes: VShape[]): void => {
    for (const shape of shapes) {
      if (shape.id > maxId) {
        maxId = shape.id;
      }
      if (shape.shapes.length > 0) {
        visit(shape.shapes);
      }
    }
  };

  visit(page.shapes);
  return maxId + 1;
}
