# Microsoft Visio Pro Look & Feel Specification

## 1. Visual Theme Tokens (Office Fluent — Visio Blue)
- **Primary Visio Brand Blue:** `#2B579A` (Title Bar, Active File Tab, primary accents)
- **Fluent Hover Blue:** `#1E447E` / `#E1ECFA` (Active ribbon button tint)
- **Ribbon Surface:** `#F3F2F1` (Ribbon body), `#FFFFFF` (Active tab card & Inspector surfaces)
- **Canvas Backdrop (Pasteboard):** `#E6E6E6` (Neutral desk surrounding the white drawing page)
- **Drawing Page Paper:** `#FFFFFF` with subtle drop shadow (`0 2px 10px rgba(0,0,0,0.16)`)
- **Selection Handles:**
  - Selection box & resize handles: Visio Green (`#107C10`) / Accent Blue (`#0078D4`)
  - Control handles: Yellow Diamond (`#FFD700` fill, `#7A5C00` stroke)
  - Glued connector endpoints: Red square (`#D13438`) when glued, Green circle (`#107C10`) when unglued
  - Connection points: Subtle blue `x` markers (`#0078D4`)
  - Guide lines: Cyan/Blue dashed lines (`#00A4EF`)
  - Print page break tiles: Gray dashed lines (`#8A8886`)
- **Typography:** `'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif` (11px–12px dense desktop CAD/Office density, NOT oversized web SaaS padding).

## 2. Workspace Layout Regions
1. **Top Title Bar (32px):** Visio Icon, Quick Access Toolbar (Save, Undo, Redo, Pointer, Connector), Document Title (`Drawing1.vsdx - OpenVisio Pro`), Quick Search bar.
2. **Fluent Ribbon (Tab Strip 28px + Ribbon Body 86px, collapsible):**
   - `File` (Blue tab -> Backstage overlay)
   - `Home` | `Insert` | `Design` | `Data` | `Process` | `Review` | `View` | `Developer`
3. **Left Dock (240px resizable, collapsible):** **Shapes (Stencils)** Pane
   - Search box, `More Shapes` dropdown (includes `Open Stencil...` and `New Stencil`), Accordion headers for loaded stencils, 2-column icon+label Master grid.
4. **Center Viewport (Flex 1):**
   - Top Ruler (20px) + Left Ruler (20px) + Origin Corner Box
   - Infinite Pasteboard + Scaled Drawing Page(s) + Grid + Guides + Shapes + Handles
   - Bottom **Page Tabs Bar (26px):** Navigation arrows, `Page-1`, `Page-2`, `+` button, Page Context Menu.
5. **Right Dock (280px resizable, collapsible):** Tabbed Inspector Panes
   - `Shape Data` | `Size & Position` | `Format Shape` | `Pan & Zoom` | `Drawing Explorer`
6. **Bottom Dock (Resizable / Pop-out):** **ShapeSheet Spreadsheet Window**
   - Formula Bar (`fx`) + Accept/Cancel buttons + Formulas/Values toggle + Section Filter + Virtualized Cell Grid.
7. **Status Bar (24px):** Page X of Y, Active Shape Width/Height/Angle, Active Layer, ShapeSheet toggle button, Zoom slider (10%–400%), Fit Page button.

## 3. Core Visio Keyboard Shortcuts
- `Ctrl+1` Pointer Tool | `Ctrl+2` Text Tool | `Ctrl+3` Connector Tool
- `Ctrl+4` Connection Point | `Ctrl+6` Line | `Ctrl+8` Rectangle | `Ctrl+9` Ellipse
- `Ctrl+Z` Undo | `Ctrl+Y` Redo | `Ctrl+D` Duplicate | `Ctrl+G` Group | `Ctrl+Shift+U` Ungroup
- `Ctrl+Shift+W` Fit Page to Window | `Ctrl+Wheel` Zoom to Cursor | `Space+Drag` Pan
- `F2` Edit Shape Text | `Shift+F2` Open ShapeSheet for selected shape
- `Ctrl+S` Save `.vsdx` | `Ctrl+O` Open `.vsdx`/`.vsd` | `Ctrl+P` Print / PDF Preview
