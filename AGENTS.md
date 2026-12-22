# AGENTS.md — OpenVisio Pro (Web-Based Microsoft Visio Professional Clone)

## 1. Mission & Strategic Direction
Build **OpenVisio Pro**, a high-fidelity, browser-based Microsoft Visio Professional clone built with **TypeScript, React 19, Vite, and a framework-agnostic Visio Core Engine**.

### Core Mandate
- **Phase 1 Goal (1:1 Parity):** Replicate Microsoft Visio Professional's architecture, visual look-and-feel (Office Fluent Ribbon, Stencil Pane, Rulers, Page Tabs, Inspector Panes, ShapeSheet Window), file compatibility, and editing workflows as closely as possible.
- **Phase 2 Goal (Post-Prototype Refinement):** Only **after** a working 1:1 prototype is verified end-to-end will we refine and modernize workflows that legacy Visio handles poorly (e.g., connector routing ergonomics, responsive inspectors, modern theming).
- **VBA Scope:** Visual Basic for Applications (`.vsdm` macro execution) is **explicitly out of scope** for v1, **but** `.vsdm`/`.vssm`/`.vstm` files must still open cleanly while preserving opaque VBA binary parts (`vbaProject.bin`) during round-trip save whenever possible.

---

## 2. Mandatory HALT Protocol (Workflow Law)
This project strictly follows the **HALT Protocol** to keep development deterministic, reviewable, and bite-sized:

1. **Orient:** Read `PROJECT_STATE.md` and `TASKS.md`. Identify the single next incomplete task (`[ ]`).
2. **Plan Briefly:** State the exact files you will create or modify for this **one** task.
3. **Execute:** Implement the task cleanly with strict TypeScript typing (`no any` unless explicitly justified for raw binary/XML parsing).
4. **Verify:** Run:
   ```bash
   npm run typecheck
   npm run test
   npm run build
   ```
   Fix all errors before halting.
5. **Record:** Mark the task `[x]` in `TASKS.md` and append a brief entry to `PROJECT_STATE.md` (files touched, tests passed, open caveats).
6. **HALT:** Stop immediately and emit:
   ```text
   === HALT: Task <ID> complete. Awaiting operator approval to proceed to <NEXT_ID>. ===
   ```
   **NEVER** proceed to the next task without explicit user confirmation.

---

## 3. Architectural Blueprint

### Why TypeScript + React 19 + Decoupled Core Engine?
Visio is fundamentally a **reactive spreadsheet (ShapeSheet) attached to a 2D vector scene graph**, packaged inside an OPC ZIP/XML container (or legacy OLE2 binary container). UI frameworks must never own the document math.

```text
openvisio-pro/
├── AGENTS.md                   # This specification
├── GEMINI.md                   # Gemini CLI auto-context loader
├── TASKS.md                    # Granular HALT-ready roadmap (Phases 0–10)
├── PROJECT_STATE.md            # Session continuity log
├── docs/
│   ├── VISIO_FILE_FORMATS.md   # Deep spec: .vsdx/.vssx/.vstx OPC XML + .vsd/.vss OLE2 binary
│   ├── SHAPESHEET_SPEC.md      # Deep spec: Sections, Cells, Units, Inheritance, Formulas
│   ├── VISIO_UI_UX_SPEC.md     # Deep spec: Visio Pro Fluent Ribbon, Panes, Shortcuts
│   └── NANO_BANANA_ASSETS.md   # Asset manifest & prompts for Nano-Banana extension
├── public/
│   └── assets/                 # Generated icons, stencil thumbnails, raster clipart
├── src/
│   ├── types/
│   │   └── visio.ts            # Canonical Visio Document / ShapeSheet / Master types
│   ├── core/                   # 100% pure TypeScript, zero React imports (unit-testable in Node)
│   │   ├── units/              # Visio unit system (IN base, mm/cm/m/pt/ft/deg/rad)
│   │   ├── shapesheet/         # Lexer, Parser, AST, DAG Evaluator, Built-in Functions, Inheritance
│   │   ├── geometry/           # Geometry section -> SVG path / Bezier / NURBS / Arc math
│   │   ├── routing/            # Dynamic orthogonal/curved connector routing, line jumps, A* grid
│   │   ├── boolean/            # Developer Ops: Union, Combine, Fragment, Intersect, Subtract
│   │   ├── formats/
│   │   │   ├── vsdx/           # Lossless OPC ZIP/XML reader & writer (.vsdx/.vssx/.vstx)
│   │   │   ├── vsd/            # OLE2 CFB binary parser (.vsd/.vss/.vst) via `cfb`
│   │   │   └── print/          # Print tiling calculator, SVG-to-PDF exporter (`jspdf` + `svg2pdf.js`)
│   │   ├── stencils/           # Built-in Visio stencils + custom .vssx/.vss loader & editor
│   │   └── history/            # Command pattern Undo/Redo stack (transactional cell mutations)
│   ├── store/
│   │   └── useEditorStore.ts   # Zustand + Immer reactive bridge between Core Engine & React UI
│   └── components/
│       ├── Shell/              # TitleBar, QAT, Fluent Ribbon, StatusBar, PageTabs, Backstage
│       ├── Canvas/             # Viewport, Rulers, Guides, Grid, PageRenderer, SelectionOverlay, Handles
│       ├── Stencils/           # Shapes Pane, Stencil Accordion, Master Drag-Drop, Stencil Editor
│       ├── Inspectors/         # Shape Data, Size & Position, Format Shape, Pan & Zoom, Drawing Explorer
│       └── ShapeSheet/         # Full Visio ShapeSheet Spreadsheet Window + Formula Bar
```

### Critical Coordinate System Rule (DO NOT VIOLATE)
- **Visio Internal Coordinate Space:** Origin `(0, 0)` is the **BOTTOM-LEFT** corner of the page; `+Y` points **UP**; all internal coordinates are stored in **inches** (`IN`). Angles are counter-clockwise in **radians** (`RAD`).
- **Browser SVG/Canvas Space:** Origin `(0, 0)` is **TOP-LEFT**; `+Y` points **DOWN**; units are CSS pixels (`96 DPI` at 100% zoom, scaled by `PageScale / DrawingScale`).
- **Golden Rule:** All document data, ShapeSheet formulas, geometry vertices, connection points, and mouse hit-testing calculations **MUST** convert into Visio inches (Y-up) at the viewport boundary (`screenToVisio` / `visioToScreen`). Never store pixel coordinates in the document model.

---

## 4. Deep Dive: Visio Pro Components & Capabilities

### 4.1 Native File Format Support (Read / Modify / Save)
| Format | Type | Read | Write | Implementation Strategy |
| :--- | :--- | :---: | :---: | :--- |
| `.vsdx` | Visio Drawing (OPC XML) | Native | Native | `jszip` + XML DOM lossless round-trip (preserve untouched parts/themes/rels) |
| `.vssx` | Visio Stencil (OPC XML) | Native | Native | Same OPC engine (`masters/masters.xml`, `masterN.xml`, thumbnails) |
| `.vstx` | Visio Template (OPC XML) | Native | Native | Opens as untitled new drawing retaining template masters/pages/styles |
| `.vsdm` / `.vssm` / `.vstm` | Macro-Enabled OPC XML | Native | Native* | Full diagram edit; preserves opaque `vbaProject.bin` on save (no VBA execution) |
| `.vsd` | Legacy Binary Drawing (v6/v11) | Native | Export `.vsdx`* | `cfb` OLE2 reader + `VisioDocument` trailer/pointer/chunk decoder (libvisio-ng architecture) |
| `.vss` / `.vst` | Legacy Binary Stencil / Template | Native | Export `.vssx`* | Same OLE2 CFB decoder extracting Master streams, geometry, icons, and Shape Data |
| `.vdx` | Legacy Visio 2003-2010 XML | Optional | Optional | DatadiagramML mapper (Phase 9 stretch) |
| `.pdf` / Print | Vector Print & PDF Export | N/A | Native | Multi-page tiled printing (`PrintPageWidth`/`Height`, margins, scale-to-fit) via `jspdf` + `svg2pdf.js` + `@media print` |

*For legacy binary `.vsd`/`.vss` files: default "Save" prompts a non-destructive upgrade to `.vsdx`/`.vssx` (matching Visio 2013+ behavior), with an optional binary writer module deferred to Phase 10.*

### 4.2 ShapeSheet & Reactive Formula Engine
Everything in Visio is governed by a ShapeSheet:
- **Sheet Types:** `DocumentSheet`, `PageSheet`, `StyleSheet`, `Master` shape sheets, `Shape` / `Group` / `Guide` / `Foreign` shape sheets.
- **Inheritance Cascade:** `Local Cell` -> `Master Shape Cell` -> `StyleSheet (LineStyle/FillStyle/TextStyle)` -> `Visio Factory Default`.
- **DAG Evaluation:** Editing `Width` automatically recalculates `LocPinX` (`Width*0.5`), `Geometry1.X2` (`Width*1`), `Controls.Row_1.X`, `TxtWidth`, and any connected 1-D connector's `BeginX`/`EndX` via `PAR(PNT(...))` glue formulas!
- **Shape Data (`Property` section):** Full support for all 8 Visio data types (String, Fixed List, Number, Boolean, Variable List, Date, Duration, Currency), `Ask` on drop, `SortKey`, `Format`, and bidirectional sync between Shape Data Window, ShapeSheet, and Text Fields (`<fld>`).

### 4.3 Rendering, Interaction & Tooling Parity
- **Tools:** Pointer Tool (`Ctrl+1`), Text Tool (`Ctrl+2`), Connector Tool (`Ctrl+3`), Connection Point Tool (`Ctrl+Shift+1`), Text Block Tool (`Ctrl+Shift+4`), Drawing Tools (Rectangle, Ellipse, Line, Freeform, Arc, Pencil), Stamp, Container, Callout.
- **Glue & Snap:**
  - *Dynamic Glue (Shape-to-Shape):* Connector attaches to shape center/perimeter and reroutes around obstacles as shapes move.
  - *Static Glue (Point-to-Point):* Connector locks to a specific `Connections.Row_N` pin (`PAR(PNT(Sheet.5!Connections.X1, Sheet.5!Connections.Y1))`).
  - *Snap targets:* Grid, Ruler subdivisions, Alignment Box, Shape Geometry, Connection Points, Guides, Dynamic Guides (smart spacing/alignment arrows).
- **Shape Operations (Developer Tab):** Union, Combine, Fragment, Intersect, Subtract, Trim, Join, Offset (using `paper` / `polybooljs` on flattened/bezier Geometry paths).
- **Layers:** Layer Manager dialog (Visible, Print, Active, Lock, Snap, Glue, Color override, Transparency) with multi-layer shape membership (`LayerMember` cell).
- **Background Pages:** Assign any page as a Background page to foreground pages (title blocks, borders, watermarks).
- **Print & PDF:** Exact print tiling preview (dashed tile grid lines on canvas), Fit to X by Y pages, headers/footers, paper sizes (Letter, Legal, Tabloid, A4, A3, Architectural D/E), and crisp vector PDF export.

---

## 5. External Tooling & NPM Dependencies

All core dependencies are pre-declared in `package.json`. Install with `npm install`.

| Package | Role | Why Chosen |
| :--- | :--- | :--- |
| `react`, `react-dom` (v19) | UI layer | Responsive Fluent Ribbon, Inspector docks, virtualized ShapeSheet grid |
| `zustand` + `immer` | State management | High-frequency canvas/drag updates without full React tree re-renders |
| `jszip` | OPC ZIP container | Industry-standard browser/Node ZIP read/write for `.vsdx`/`.vssx`/`.vstx` |
| `@xmldom/xmldom` | XML DOM parser/serializer | Lossless XML DOM round-tripping in both Browser and Vitest Node tests |
| `cfb` | OLE2 Compound Binary reader | Pure JS/TS SheetJS library to extract `VisioDocument` streams from `.vsd`/`.vss`/`.vst` |
| `lucide-react` | Base UI iconography | Crisp 16px vector icons for standard Ribbon actions |
| `jspdf` + `svg2pdf.js` | Vector PDF export | Direct SVG-to-vector-PDF export preserving crisp lines, curves, and selectable text |
| `rbush` | Spatial R-Tree index | Fast O(log n) hit-testing, marquee selection, snap-target queries, and obstacle avoidance |
| `polybooljs` | 2D Boolean Geometry | Powers Visio Developer Operations (Union, Combine, Intersect, Subtract, Fragment) |
| `papaparse` | External Data import | Links CSV data to Shape Data rows (Visio Pro Data tab parity) |
| `tailwindcss` (v4) | UI styling | Fast layout for Office Fluent Ribbon & dockable task panes |
| `vitest` + `@testing-library/react` | Testing | Fast unit tests for ShapeSheet formulas, unit math, `.vsdx` round-trip, `.vsd` binary decoding |

---

## 6. Nano-Banana Asset Generation Workflow
The user has the **Nano-Banana** Gemini CLI extension installed (`nanobanana`). Use it proactively during **Phase 8 / Asset Tasks** (see `docs/NANO_BANANA_ASSETS.md`) for:
1. **App Branding & Favicons:** `/icon` for the OpenVisio Pro desktop-style blue "V" application icon (16, 32, 64, 128, 256px).
2. **Rich Stencil Artwork (Network / Rack / Office / Cloud):** Visio Pro ships rich isometric icons (routers, switches, racks, servers, laptops, firewalls, cloud nodes) inside stencils. Generate clean transparent/white-background raster icons via Nano-Banana (`generate_image` / `/icon`) saved into `public/assets/stencils/` and wrap them as `Foreign` / Master shapes inside built-in `.vssx` stencils.
3. **Template Preview Thumbnails:** Generate crisp template preview cards for the File -> New Backstage screen.
4. **Rule of Thumb:** Use crisp SVG (`lucide-react` or custom inline `<svg>`) for 16px Ribbon/toolbar chrome; use **Nano-Banana** for multi-color illustrations, app icons, template covers, and rich isometric stencil shapes.

---

## 7. Coding Standards & Quality Gates
- **Strict TypeScript:** `strict: true`, `noUnusedLocals`, `noUnusedParameters`.
- **Pure Core Separation:** Nothing in `src/core/` may import from `react`, `react-dom`, or `src/components/`.
- **Round-Trip Test Gate:** Every `.vsdx` parser feature MUST include a Vitest round-trip test: `parse -> mutate -> serialize -> re-parse -> assert lossless fidelity`.
- **Fixture Testing:** Keep minimal real/synthetic `.vsdx`, `.vssx`, and `.vsd` test fixtures in `tests/fixtures/`.
- **Error Resilience:** Never crash the app on malformed Visio XML or unknown ShapeSheet functions—log a structured warning into the Diagnostics drawer and gracefully preserve the raw cell/XML.
