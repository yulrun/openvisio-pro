# Visio File Format Engineering Reference

## 1. Modern OPC XML Formats (`.vsdx`, `.vssx`, `.vstx`, `.vsdm`, `.vssm`, `.vstm`)
Based on Microsoft's **[MS-VSDX]** specification and **Open Packaging Conventions (OPC / ECMA-376)**.

### 1.1 Archive Layout
```text
diagram.vsdx (ZIP Archive)
├── [Content_Types].xml                 # MIME type mappings for every XML/media part
├── _rels/.rels                         # Package-level relationships -> visio/document.xml, docProps/*
├── docProps/
│   ├── core.xml                        # Dublin Core metadata (creator, created, modified, title)
│   ├── app.xml                         # Application metadata (Page count, Template, Manager)
│   ├── custom.xml                      # Optional custom document properties
│   └── thumbnail.emf / thumbnail.jpeg  # Preview thumbnail
└── visio/
    ├── _rels/document.xml.rels         # Links to masters.xml, pages.xml, windows.xml, themes
    ├── document.xml                    # DocumentSheet, Colors, FaceNames, StyleSheets, DocumentSettings
    ├── windows.xml                     # Viewport zoom, scroll offsets, active page, stencil window state
    ├── masters/
    │   ├── masters.xml                 # Index of Masters (ID, Name, NameU, UniqueID, BaseID, Icon)
    │   ├── _rels/masters.xml.rels      # Maps rId -> master1.xml, master2.xml...
    │   └── master1.xml                 # Master PageSheet + Master Shapes
    ├── pages/
    │   ├── pages.xml                   # Ordered list of Pages (ID, Name, NameU, Background, BackPage)
    │   ├── _rels/pages.xml.rels        # Maps rId -> page1.xml, page2.xml...
    │   └── page1.xml                   # PageSheet, Shapes tree, Connects list
    ├── theme/
    │   └── theme1.xml                  # Office DrawingML theme (colors, fonts, effects)
    └── media/
        └── image1.png                  # Embedded raster/EMF/SVG foreign images
```

### 1.2 XML Namespaces
- Main Visio 2013+ namespace: `http://schemas.microsoft.com/office/visio/2012/main`
- Relationships namespace: `http://schemas.openxmlformats.org/officeDocument/2006/relationships` (`r:id`)
- Package Relationships: `http://schemas.openxmlformats.org/package/2006/relationships`
- Content Types: `http://schemas.openxmlformats.org/package/2006/content-types`

### 1.3 Key XML Structures Inside `pageN.xml`
```xml
<PageContents xmlns="http://schemas.microsoft.com/office/visio/2012/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Shapes>
    <Shape ID="1" NameU="Process" Type="Shape" Master="2" LineStyle="3" FillStyle="3" TextStyle="3">
      <Cell N="PinX" V="4.25" U="IN" />
      <Cell N="PinY" V="6.5" U="IN" />
      <Cell N="Width" V="1.5" U="IN" F="Inh" />
      <Cell N="Height" V="0.75" U="IN" F="Inh" />
      <Section N="Geometry" IX="0">
        <Cell N="NoFill" V="0" />
        <Cell N="NoLine" V="0" />
        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0" /><Cell N="Y" V="0" F="Height*0" /></Row>
        <Row T="LineTo" IX="2"><Cell N="X" V="1.5" F="Width*1" /><Cell N="Y" V="0" F="Height*0" /></Row>
        <Row T="LineTo" IX="3"><Cell N="X" V="1.5" F="Width*1" /><Cell N="Y" V="0.75" F="Height*1" /></Row>
        <Row T="LineTo" IX="4"><Cell N="X" V="0" F="Width*0" /><Cell N="Y" V="0.75" F="Height*1" /></Row>
        <Row T="LineTo" IX="5"><Cell N="X" V="0" F="Geometry1.X1" /><Cell N="Y" V="0" F="Geometry1.Y1" /></Row>
      </Section>
      <Section N="Property">
        <Row N="Cost">
          <Cell N="Value" V="150" U="CY" />
          <Cell N="Label" V="Cost" />
          <Cell N="Type" V="7" />
        </Row>
      </Section>
      <Text><cp IX="0"/><pp IX="0"/>Review Request</Text>
    </Shape>
  </Shapes>
  <Connects>
    <Connect FromSheet="5" FromCell="BeginX" FromPart="9" ToSheet="1" ToCell="PinX" ToPart="3" />
  </Connects>
</PageContents>
```

### 1.4 Lossless Round-Trip Rules
1. Retain the original `JSZip` archive buffer in memory when a `.vsdx`/`.vssx` is opened.
2. Preserve all unknown/unedited XML files (`theme1.xml`, `vbaProject.bin`, `customXml/*`, `media/*`, `docProps/*`).
3. When serializing edited pages/masters/document, preserve unknown attributes (`Del`, `UniqueID`, `MasterShape`, `OriginalID`) and unknown `<Cell>`/`<Section>` elements verbatim so Visio Desktop never reports file corruption.
4. Always update `V` (cached evaluated value) alongside `F` (formula) on every `<Cell>` so Microsoft Visio and third-party viewers render the exact geometry immediately without requiring a forced recalculation pass.

---

## 2. Legacy Binary OLE2 Formats (`.vsd`, `.vss`, `.vst`)
Visio 5 through Visio 2010 store data in a **Microsoft Compound File Binary (OLE2 / CFB)** container.

### 2.1 Parsing Pipeline (Zero-Server, Pure TypeScript)
1. **OLE2 Container (`cfb` npm package):**
   - Call `CFB.read(uint8Array, { type: 'array' })`.
   - Find entry `VisioDocument` (`CFB.find(container, '/VisioDocument')`).
2. **Header Inspection:**
   - Magic string at offset `0x00`: `"Visio (TM) Drawing
"` (21 bytes).
   - Version byte at offset `0x1A` (26): `6` (Visio 2000/2002) or `11` (Visio 2003–2010).
   - Trailer pointer at offset `0x24` (36): 18-byte pointer structure (`type`, `address`, `offset`, `length`, `format`).
3. **Stream Decompression:**
   - If `(format & 2) !== 0`, the stream is compressed using Visio's LZSS variant (4096-byte ring buffer, initial write index `0xFEE`, flag byte controlling 8 literal/back-reference tokens). Implement a dedicated unit-tested `decompressVsdStream(bytes)` function.
4. **Pointer Tree & Chunks:**
   - Trailer stream points to `PageList`, `MasterList`, `StyleList`, `ColorTable`, `FontList`, `NameList`.
   - Each stream contains sequential chunks with a 19-byte header (v11): `type (u32)`, `id (u32)`, `list (u32)`, `dataLength (u32)`, `level (u16)`, `unknown (u8)`.
   - Key chunk type IDs (cross-reference `libvisio` / `libvisio-ng`):
     - `0x0D` / `0x14` / `0x15`: Document / Page / PageSheet
     - `0x46` / `0x47` / `0x48` / `0x4A` / `0x4D`: Master / Shape / Group / Foreign / Guide
     - `0x64` / `0x65` / `0x66`: `XFormData` (PinX/Y, Width/Height, Angle, Flip), `TxtXForm`, `XForm1D` (BeginX/Y, EndX/Y)
     - `0x68` / `0x69` / `0x6A`: `Line`, `Fill`, `TextBlock`
     - `0x83`..`0x9C`: Geometry rows (`MoveTo`, `LineTo`, `ArcTo`, `EllipticalArcTo`, `NURBS`, `SplineStart`, `SplineKnot`, `PolylineTo`, `Ellipse`, `InfiniteLine`)
     - `0x87`: `Text` chunk (UTF-16LE in v11, codepage in v6)
     - `0x89` / `0x8A`: `CharIX`, `ParaIX`
     - `0x92` / `0x93`: `ShapeData` (`Property` rows) & `User` cells
     - `0x6E`: `Connects` (`FromSheet`, `ToSheet`, `FromPart`, `ToPart`)
5. **Normalization:**
   - Map all decoded binary structures directly into the unified `VDocument` model so rendering, ShapeSheet editing, and saving to `.vsdx` work identically to native `.vsdx` files.
