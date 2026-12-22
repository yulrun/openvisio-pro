# Visio ShapeSheet & Formula Engine Specification

## 1. Cell Data Structure
Every property in Visio lives in a `VCell`:
```ts
interface VCell {
  name: string;         // e.g. "PinX", "Width", "LineColor", "X"
  value: string;        // Cached evaluated value (e.g. "4.25", "#2B579A", "1")
  unit?: string;        // Visio unit code (e.g. "IN", "MM", "DEG", "RAD", "PT", "DL", "STR", "CY")
  formula?: string;     // Formula expression (e.g. "GUARD(Width*0.5)", "Inh", "No Formula")
  err?: string;         // Optional evaluation error (e.g. "#REF!", "#DIV/0!", "#NAME?")
}
```

## 2. Inheritance Resolution Order
When reading cell `(section, row, cellName)` on a Shape `S`:
1. If `S` has a local cell AND `formula !== "Inh"`, use `S`'s local formula/value.
2. Else if `S` references a `Master` (`S.masterId`, or `S.masterShapeId` for group sub-shapes), check the Master shape's cell.
3. Else if the cell belongs to a styled category:
   - Line cells -> walk `S.lineStyle` StyleSheet chain (`StyleSheet.lineStyle` parent).
   - Fill cells -> walk `S.fillStyle` StyleSheet chain.
   - Text/Char/Para cells -> walk `S.textStyle` StyleSheet chain.
4. Else fall back to **Visio Factory Defaults** (`src/core/document/factory.ts`).

**UI Indicator (1:1 Visio Rule):**
- Locally defined formulas render in **Blue (`#0000FF`)** inside the ShapeSheet spreadsheet.
- Inherited formulas render in **Black (`#000000`)**.

## 3. Core ShapeSheet Sections
### Singleton Sections (Direct `<Cell>` children of `<Shape>` in `.vsdx`)
- **Shape Transform:** `PinX`, `PinY`, `Width`, `Height`, `LocPinX`, `LocPinY`, `Angle`, `FlipX`, `FlipY`, `ResizeMode`
- **1-D Endpoints:** `BeginX`, `BeginY`, `EndX`, `EndY`
- **Line Format:** `LineWeight`, `LineColor`, `LinePattern`, `Rounding`, `BeginArrow`, `EndArrow`, `BeginArrowSize`, `EndArrowSize`, `LineCap`, `LineColorTrans`
- **Fill Format:** `FillForegnd`, `FillBkgnd`, `FillPattern`, `FillForegndTrans`, `FillBkgndTrans`, `ShdwForegnd`, `ShdwBkgnd`, `ShdwPattern`, `ShapeShdwOffsetX`, `ShapeShdwOffsetY`, `ShapeShdwBlur`, `ShapeShdwType`
- **Text Transform:** `TxtPinX`, `TxtPinY`, `TxtWidth`, `TxtHeight`, `TxtLocPinX`, `TxtLocPinY`, `TxtAngle`
- **Text Block Format:** `LeftMargin`, `RightMargin`, `TopMargin`, `BottomMargin`, `VerticalAlign`, `TextBkgnd`, `TextBkgndTrans`, `DefaultTabStop`
- **Protection:** `LockWidth`, `LockHeight`, `LockMoveX`, `LockMoveY`, `LockAspect`, `LockDelete`, `LockBegin`, `LockEnd`, `LockRotate`, `LockVtxEdit`, `LockTextEdit`, `LockFormat`, `LockGroup`, `LockSelect`
- **Miscellaneous:** `NoObjHandles`, `NonPrinting`, `NoCtlHandles`, `HideText`, `GlueType`, `ObjType`, `Comment`, `BegTrigger`, `EndTrigger`
- **Shape Layout:** `ShapeRouteStyle`, `ConLineRouteExt`, `ConLineJumpCode`, `ConLineJumpStyle`, `ShapePlowCode`, `ShapeFixedCode`

### Tabular Sections (`<Section N="...">` containing `<Row>` items)
- `Geometry` (multiple allowed, indexed `IX="0"`, `IX="1"`, ...): `MoveTo`, `LineTo`, `ArcTo`, `EllipticalArcTo`, `RelMoveTo`, `RelLineTo`, `RelCubBezTo`, `RelQuadBezTo`, `Ellipse`, `InfiniteLine`, `PolylineTo`, `SplineStart`, `SplineKnot`, `NURBSTo`
- `Connection` (Connection Points): `X`, `Y`, `DirX`, `DirY`, `Type`, `Prompt`
- `Control` (Yellow Control Handles): `X`, `Y`, `XDyn`, `YDyn`, `XCon`, `YCon`, `CanGlue`, `Tip`
- `Property` (Shape Data): `Label`, `Prompt`, `Type`, `Format`, `Value`, `SortKey`, `Invisible`, `Ask`
- `User` (User-defined Cells): `Value`, `Prompt`
- `Character`: `Font`, `Color`, `Style` (bitmask: 1=Bold, 2=Italic, 4=Underline, 8=SmallCaps), `Size`, `ColorTrans`
- `Paragraph`: `IndFirst`, `IndLeft`, `IndRight`, `SpLine`, `SpBefore`, `SpAfter`, `HorzAlign` (0=Left, 1=Center, 2=Right, 3=Justify), `Bullet`
- `Field`: `Value`, `Format`, `Type`
- `Actions`: `Menu`, `Action`, `Checked`, `Disabled`, `Invisible`
- `Hyperlink`: `Description`, `Address`, `SubAddress`, `NewWindow`
- `Layer` (PageSheet only): `Name`, `Color`, `Status`, `Visible`, `Print`, `Active`, `Lock`, `Snap`, `Glue`, `ColorTrans`
- `LayerMember` (Shape singleton cell): semicolon-separated layer indices (e.g. `"0;2"`).
- `Scratch`: `X`, `Y`, `A`, `B`, `C`, `D`

## 4. Essential Formula Grammar & Built-Ins
- **References:**
  - Local cell: `Width`, `PinX`, `Geometry1.X1`, `Prop.Cost`, `User.Version`, `Controls.Row_1`, `Scratch.X1`
  - Cross-sheet: `Sheet.5!PinX`, `ThePage!PageWidth`, `TheDoc!OutputFormat`, `Pages[Page-1]!PageWidth`
- **Core Functions (Phase 2 Priority):**
  - Control: `GUARD(x)`, `IF(c, t, f)`, `AND(...)`, `OR(...)`, `NOT(x)`, `SETATREF(...)`, `DEPENDSON(...)`, `ISERR(x)`
  - Math: `ABS`, `SIGN`, `MIN`, `MAX`, `BOUND(val, type, min, max)`, `INT`, `ROUND`, `FLOOR`, `CEILING`, `SQRT`, `POW`, `MODULUS`, `PI`, `SIN`, `COS`, `TAN`, `ASIN`, `ACOS`, `ATAN2`, `RAD`, `DEG`, `ANG360`
  - Coordinate/Glue: `PNT(x, y)`, `PNTX(p)`, `PNTY(p)`, `PAR(p)`, `LOC(p)`, `LOCTOPAR(p, src, dst)`, `PARTOLOC(p, src, dst)`, `WALKGLUE(...)`
  - String/List: `FORMAT(v, fmt)`, `INDEX(i, list, delim)`, `LOOKUP(k, list, delim)`, `STRSAME(a, b, ignoreCase)`, `LEN`, `LEFT`, `RIGHT`, `MID`, `UPPER`, `LOWER`, `TRIM`
  - Color/Theme: `RGB(r,g,b)`, `RGBA(r,g,b,a)`, `HSL(h,s,l)`, `THEMEVAL(name, fallback)`, `THEMEGUARD(x)`, `TINT(c, amt)`, `SHADE(c, amt)`
