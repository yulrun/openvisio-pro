# TASKS.md — OpenVisio Pro Implementation Roadmap

> **HALT PROTOCOL:** Complete **ONE** task at a time. Run `npm run typecheck && npm run test && npm run build`, update this checklist and `PROJECT_STATE.md`, then **HALT** for operator sign-off.

---

## Phase 0: Environment & Baseline Verification
- [x] **T0.1** — Verify project toolchain (`npm install`, `npm run typecheck`, `npm run test`, `npm run build`) and confirm baseline Visio shell renders cleanly in Vite dev server.
- [x] **T0.2** — Use Nano-Banana to generate the OpenVisio Pro app icon set (`public/assets/icons/`) and wire favicon + title bar brand icon (see `docs/NANO_BANANA_ASSETS.md`).

## Phase 1: Core Units, Document Model & Undo/Redo Engine
- [x] **T1.1** — Expand `src/core/units/units.ts` to cover all Visio unit suffixes (`IN`, `FT`, `F.I`, `YD`, `MI`, `MM`, `CM`, `M`, `KM`, `PT`, `P`, `DEG`, `RAD`, `%`, `DL`, `DATE`, `CY`, `DT`) with full formatting & parsing tests.
- [x] **T1.2** — Implement `src/core/document/factory.ts`: factory helpers to create valid empty `VDocument`, `VPage`, `VShape`, `VMaster`, `VStyleSheet`, and default Visio factory cell tables.
- [x] **T1.3** — Implement `src/core/history/commandStack.ts`: transactional Command Pattern Undo/Redo manager supporting cell edits, shape add/delete, layer changes, and compound batch operations (`beginTransaction` / `commit`).

## Phase 2: ShapeSheet Formula Engine & Inheritance Resolver
- [x] **T2.1** — Implement ShapeSheet cell inheritance resolver (`src/core/shapesheet/inheritance.ts`): resolves `Local -> Master -> StyleSheet -> Default` and flags `isInherited` vs `isLocal` (for black vs blue display in ShapeSheet UI).
- [x] **T2.2** — Implement ShapeSheet formula lexer & recursive-descent AST parser (`src/core/shapesheet/parser.ts`) supporting numbers with units (`2.5 in`, `45 deg`), strings, cell refs (`Width`, `Geometry1.X1`, `Sheet.5!PinX`, `ThePage!PageWidth`), operators, and function calls.
- [x] **T2.3** — Implement DAG dependency tracker & topological evaluator (`src/core/shapesheet/evaluator.ts`) with cycle detection, dirty propagation, and `GUARD()` / `SETATREF()` semantics.
- [x] **T2.4** — Implement Visio built-in formula function library (`src/core/shapesheet/functions.ts`): Math/Trig (`SIN`, `COS`, `ATAN2`, `SQRT`, `BOUND`, `MIN`, `MAX`, `IF`, `AND`, `OR`), String (`FORMAT`, `INDEX`, `LOOKUP`, `LEN`, `MID`), Color (`RGB`, `HSL`, `THEMEVAL`), and Glue (`PNT`, `PAR`, `LOC`, `LOCTOPAR`, `PARTOLOC`).

## Phase 3: Geometry Engine & Vector Canvas Rendering
- [x] **T3.1** — Implement `src/core/geometry/pathBuilder.ts`: converts evaluated Visio `Geometry` sections (`MoveTo`, `LineTo`, `ArcTo`, `EllipticalArcTo`, `RelMoveTo`, `RelLineTo`, `RelCubBezTo`, `RelQuadBezTo`, `Ellipse`, `PolylineTo`, `SplineStart`/`SplineKnot`, `NURBSTo`) into exact SVG path commands (`d` strings) with coordinate transforms (Y-up inches -> Y-down viewport).
- [x] **T3.2** — Implement `src/core/geometry/transforms.ts`: full Visio shape transform matrix (`PinX`, `PinY`, `LocPinX`, `LocPinY`, `Angle`, `FlipX`, `FlipY`) including recursive Group -> Subshape local-to-page matrix composition.
- [x] **T3.3** — Build interactive Viewport (`src/components/Canvas/Viewport.tsx`): smooth zoom (10%–3200%, Ctrl+Wheel to cursor), pan (Space+Drag / Middle Mouse), synchronized Top/Left Rulers with Drawing Scale ticks, dynamic grid, and page shadow/boundary.
- [x] **T3.4** — Build Shape Renderer (`src/components/Canvas/ShapeRenderer.tsx`): renders evaluated Geometry fills/strokes/dashes/arrows/shadows, Foreign images, Group hierarchies, and rotated Text Blocks (`TxtPinX/Y`, `TxtWidth/Height`, `TxtAngle`, `<cp>`/`<pp>`/`<fld>` rich text).
- [x] **T3.5** — Implement Background Pages & Layers rendering (`Layer` visibility, lock, color override, transparency, and background page compositing).

## Phase 4: Native `.vsdx`, `.vssx`, `.vstx` OPC XML Parser & Lossless Writer
- [x] **T4.1** — Implement OPC Package Layer (`src/core/formats/vsdx/opcPackage.ts`): reads/writes `[Content_Types].xml`, `_rels/.rels`, part relationships, and preserves untouched binary/XML parts (themes, media, `vbaProject.bin`, customXml) in memory for lossless round-tripping.
- [x] **T4.2** — Implement VSDX Reader (`src/core/formats/vsdx/reader.ts`): parses `document.xml`, `masters/masters.xml` + `masterN.xml`, `pages/pages.xml` + `pageN.xml`, `StyleSheets`, `Colors`, `Faces`, `Connects`, `Shapes`, `Cells`, `Sections`, `Rows`, `Text`, and `ForeignData`.
- [x] **T4.3** — Implement VSDX Writer (`src/core/formats/vsdx/writer.ts`): serializes modified/created `VDocument` back into valid Microsoft Visio `.vsdx` / `.vssx` / `.vstx` ZIP packages (updating/creating XML parts while keeping untouched parts intact). Write comprehensive Vitest round-trip suite.
- [x] **T4.4** — Wire File Open / Save / Save As / Drag-and-Drop file loading in the UI (supporting `.vsdx`, `.vssx`, `.vstx`, `.vsdm`, `.vssm`, `.vstm`).

## Phase 5: Legacy Binary `.vsd`, `.vss`, `.vst` Native Parser
- [x] **T5.1** — Implement OLE2 Compound File extractor (`src/core/formats/vsd/oleReader.ts`) using `cfb` to locate and validate the `VisioDocument` stream, version header (v6 / v11), and trailer stream pointer.
- [x] **T5.2** — Implement Visio binary stream decompressor & pointer-table walker (`src/core/formats/vsd/streamDecoder.ts`) following `libvisio`/`libvisio-ng` chunk framing.
- [x] **T5.3** — Implement `.vsd`/`.vss` chunk parsers (`src/core/formats/vsd/chunkParsers.ts`): Page, Master, Shape, XForm, 1D XForm, Geometry chunks (`MoveTo`, `LineTo`, `ArcTo`, `EllipticalArcTo`, `NURBS`, `Spline`), Line/Fill/Char/Para formatting, Text (UTF-16LE / Codepage), Connects, and Shape Data -> maps cleanly to `VDocument`.
- [x] **T5.4** — Wire `.vsd`/`.vss`/`.vst` into File Open & Stencil Open flows, with clear "Save as `.vsdx` / `.vssx`" upgrade prompt on save.

## Phase 6: Interactive Canvas Editing, Handles, Snap/Glue & Connectors
- [x] **T6.1** — Build R-Tree spatial index (`src/core/geometry/spatialIndex.ts`) using `rbush` + Pointer Tool selection (click, Shift-click, marquee drag, sub-shape selection inside Groups).
- [x] **T6.2** — Implement interactive Move, 8-point Resize, Rotation handle, Yellow Control Handles (`Controls` section), and 1-D Begin/End handles—mutating ShapeSheet cells through the Command Stack (respecting `Protection` locks and `GUARD()`).
- [x] **T6.3** — Implement Snap & Glue Engine (`src/core/geometry/snapGlue.ts`): snap to Grid, Guides, Connection Points, Alignment Box, and Smart Dynamic Alignment Guides; drag-out Guides from Top/Left rulers.
- [x] **T6.4** — Implement Dynamic Connector Tool & Orthogonal Router (`src/core/routing/connectorRouter.ts`): right-angle, straight, and curved connectors; dynamic shape-to-shape glue & static connection-point glue; obstacle avoidance & connector line jumps (arcs/gaps).
- [x] **T6.5** — Implement Drawing Tools (Rectangle, Ellipse, Line, Arc, Freeform, Pencil, Text Tool, Text Block Tool, Connection Point Tool) and inline double-click rich text editing.

## Phase 7: Stencils, Master Instantiation & Built-In Libraries
- [x] **T7.1** — Implement Stencil Manager (`src/core/stencils/stencilManager.ts`): load `.vssx`/`.vss` files into the Left Stencil Pane, render crisp live SVG Master previews, search across stencils, and drag-and-drop instantiate Shapes linked to Document Masters.
- [x] **T7.2** — Build starter built-in Visio Pro Stencils (`Basic Shapes`, `Basic Flowchart Shapes`, `Connectors`, `Containers & Callouts`, `Network & Peripherals`) including Nano-Banana generated isometric assets for Network/Hardware Masters.
- [x] **T7.3** — Implement Custom Stencil Creation & Master Editing Mode ("Edit Master Shape", Document Stencil pane, Save Stencil as `.vssx`).

## Phase 8: ShapeSheet Window, Shape Data & Inspector Panes
- [x] **T8.1** — Build the full interactive **ShapeSheet Editor** (`src/components/ShapeSheet/ShapeSheetWindow.tsx`): docked bottom drawer or pop-out window, Show Sections filter dialog, Toggle Formulas/Values, Blue (local) vs Black (inherited) cell styling, live Formula Bar with syntax errors, and Insert/Delete Section & Row.
- [x] **T8.2** — Build **Shape Data Pane** & **Define Shape Data Dialog** (`src/components/Inspectors/ShapeDataPane.tsx`): full typed editors for all 8 Visio property types, plus CSV import mapping (`papaparse`).
- [x] **T8.3** — Build **Size & Position**, **Format Shape** (Fill/Line/Shadow/Arrows/Rounding/Text), **Pan & Zoom Minimap**, **Layers Dialog**, and **Drawing Explorer Tree**.

## Phase 9: Complete Visio Fluent Ribbon & Developer Operations
- [x] **T9.1** — Complete all **Home** & **Insert** ribbon controls (Font/Paragraph, Quick Styles, Align/Distribute, Z-Order, Group/Ungroup, Rotate/Flip, Container, Callout, Hyperlink, Fields).
- [x] **T9.2** — Complete **Design** & **View** ribbon controls (Page Setup dialog with Drawing Scale & Architectural/Metric presets, Themes & Variants, Auto Size, Re-Layout Page, Visual Aids Snap & Glue dialog).
- [x] **T9.3** — Implement **Developer** Boolean Operations (`src/core/boolean/shapeOps.ts` via `polybooljs`): Union, Combine, Fragment, Intersect, Subtract, plus Protection & Behavior dialogs.
- [x] **T9.4** — Implement **Backstage File Menu** (`New` with template gallery + Nano-Banana previews, `Open`, `Save`, `Save As`, `Export SVG/PNG/PDF`, `Info`, `Options`).

## Phase 10: Print Engine, Tiling Preview & Vector PDF Export
- [x] **T10.1** — Implement Print Tiling Engine (`src/core/formats/print/tiling.ts`): computes multi-page print tiles from `PageSheet` Print Properties (`PageWidth/Height`, `PaperWidth/Height`, margins, orientation, Fit-to-N-by-M), and renders dashed Page Break lines on the canvas.
- [x] **T10.2** — Implement Vector PDF Exporter (`src/core/formats/print/pdfExport.ts`) using `jspdf` + `svg2pdf.js` and native browser print preview (`@media print`) supporting multi-page documents and tiled oversized engineering drawings.
- [x] **T10.3** — End-to-End 1:1 Parity Verification Suite: open real Visio `.vsdx` + `.vsd` + `.vssx` files, edit ShapeSheet formulas & Shape Data, save `.vsdx`, export PDF, and prepare Phase 2 UX refinement backlog.
