/**
 * Canonical Microsoft Visio Professional Data Model (ShapeSheet-First)
 * All spatial coordinates live in Visio Inches (IN), Bottom-Left Origin (Y-Up),
 * and angles live in Radians (RAD), Counter-Clockwise.
 */

export type VisioUnit =
  | 'IN' | 'FT' | 'F.I' | 'YD' | 'MI'
  | 'MM' | 'CM' | 'M' | 'KM'
  | 'PT' | 'P' | 'DIDOT' | 'CICERO'
  | 'DEG' | 'RAD' | 'DA'
  | 'DL' | 'NUM' | 'STR' | 'BOOL' | 'DATE' | 'CY' | 'DT' | 'COLOR' | 'PER';

export interface VCell {
  /** Visio cell name (e.g. "PinX", "Width", "LineColor", "X") */
  name: string;
  /** Cached evaluated string value (always updated on save for Visio Desktop compat) */
  value: string;
  /** Optional numeric evaluated cache in Visio internal base units (IN / RAD / scalar) */
  numericValue?: number;
  /** Display unit code */
  unit?: VisioUnit | string;
  /** Raw ShapeSheet formula (e.g. "GUARD(Width*0.5)", "Inh", "No Formula") */
  formula?: string;
  /** Evaluation error string if formula failed */
  err?: string;
}

export interface VRow {
  /** Row index (1-based in Visio Geometry/Char/Para sections) or named key */
  index?: number;
  /** Named row identifier (e.g. "Cost" in Property section, "Row_1" in Controls) */
  name?: string;
  /** Row type (e.g. "MoveTo", "LineTo", "ArcTo", "EllipticalArcTo", "NURBSTo", "Row") */
  type?: string;
  /** Deleted override flag for master-inherited rows */
  del?: boolean;
  /** Cells in this row keyed by Cell.name */
  cells: Record<string, VCell>;
}

export interface VSection {
  /** Section name (e.g. "Geometry", "Property", "User", "Connection", "Control", "Character", "Paragraph", "Layer") */
  name: string;
  /** Optional zero-based index (used for multiple Geometry sections: IX="0", IX="1", ...) */
  index?: number;
  /** Section-level singleton cells (e.g. NoFill, NoLine, NoShow, NoSnap on Geometry) */
  cells: Record<string, VCell>;
  /** Ordered rows within this section */
  rows: VRow[];
}

export interface VShapeSheet {
  /** Singleton cells directly on the sheet (PinX, PinY, Width, Height, LineColor, etc.) */
  cells: Record<string, VCell>;
  /** Tabular sections keyed by `${name}` or `${name}:${index}` */
  sections: Record<string, VSection>;
}

export interface VTextRun {
  text: string;
  cp?: number;  // Character row index
  pp?: number;  // Paragraph row index
  tp?: number;  // Tab row index
  fld?: number; // Field row index (resolved from Field section)
}

export type VShapeType = 'Shape' | 'Group' | 'Guide' | 'Foreign';

export interface VForeignData {
  foreignType: 'Bitmap' | 'Metafile' | 'Object' | 'SVG';
  compressionType?: string;
  mediaRelId?: string;
  dataUrl?: string;
}

export interface VShape {
  id: number;
  name: string;
  nameU: string;
  type: VShapeType;
  masterId?: number;
  masterShapeId?: number;
  lineStyle?: number;
  fillStyle?: number;
  textStyle?: number;
  sheet: VShapeSheet;
  text?: VTextRun[];
  foreignData?: VForeignData;
  shapes: VShape[]; // Sub-shapes when type === 'Group'
}

export interface VConnect {
  fromSheet: number;
  fromCell: string; // e.g. "BeginX", "EndX"
  fromPart: number; // 9 = BeginX, 12 = EndX
  toSheet: number;
  toCell: string;   // e.g. "PinX", "Connections.X1"
  toPart: number;   // 3 = Shape center (dynamic glue), >=100 = Connection point index
}

export interface VPage {
  id: number;
  name: string;
  nameU: string;
  isBackground: boolean;
  backPageId?: number;
  sheet: VShapeSheet; // PageSheet (PageWidth, PageHeight, PageScale, DrawingScale, Layers, PrintProps)
  shapes: VShape[];
  connects: VConnect[];
}

export interface VMaster {
  id: number;
  name: string;
  nameU: string;
  masterType?: number;
  uniqueId?: string;
  baseId?: string;
  prompt?: string;
  iconDataUrl?: string;
  pageSheet: VShapeSheet;
  shapes: VShape[];
}

export interface VStyleSheet {
  id: number;
  name: string;
  nameU: string;
  lineStyle?: number;
  fillStyle?: number;
  textStyle?: number;
  sheet: VShapeSheet;
}

export interface VDocumentMetadata {
  title: string;
  creator: string;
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
  createdAt: string;
  modifiedAt: string;
  sourceFormat: 'vsdx' | 'vsd' | 'vssx' | 'vss' | 'vstx' | 'vst' | 'new';
  fileName: string;
}

export interface VDocument {
  metadata: VDocumentMetadata;
  documentSheet: VShapeSheet;
  colors: Record<number, string>;     // Visio indexed Color Table (0..23+ -> "#RRGGBB")
  faceNames: Record<number, string>;  // Font ID -> Font Family Name
  styleSheets: Record<number, VStyleSheet>;
  masters: Record<number, VMaster>;
  /** Exact `<Master>` element order from `visio/masters/masters.xml` (preserves stencil section header layout). */
  masterOrder?: number[];
  pages: VPage[];
  /** Preserved raw OPC ZIP archive bytes for lossless .vsdx round-tripping */
  rawOpcArchive?: Uint8Array;
}

export interface VStencil {
  id: string;
  title: string;
  fileName: string;
  readOnly: boolean;
  isDirty?: boolean;
  masters: VMaster[];
}

export type ActiveTool =
  | 'pointer'
  | 'connector'
  | 'text'
  | 'textBlock'
  | 'connectionPoint'
  | 'rectangle'
  | 'ellipse'
  | 'line'
  | 'arc'
  | 'freeform';

export type RibbonTabId =
  | 'file'
  | 'home'
  | 'insert'
  | 'design'
  | 'data'
  | 'process'
  | 'review'
  | 'view'
  | 'developer';

export type InspectorTabId = 'details' | 'shapeDetails' | 'panExplorer';
