# Native SmartArt Layout Catalog

## 1. Purpose

This document catalogs all native SmartArt layout URNs, color URNs, and quick-style URNs
supported in Phase 4. It also records the donor file source for each layout and notes
any known quirks in the layout XML.

For the full part-graph architecture and builder design, see:
- [native-smartart-builder-design.md](native-smartart-builder-design.md)
- [detail-design-phase-4-smartart-native.md](detail-design-phase-4-smartart-native.md)

---

## 2. Layout URN Catalog

### Priority group: List

| URN | Display name | File | PptxSmartArtLayoutType | Status |
|---|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/layout/list1` | Basic Block List | `list1.xml` | `List` (default) | Priority |
| `urn:microsoft.com/office/officeart/2005/8/layout/vList5` | Vertical Bullet List | `vList5.xml` | `List` (via URN override) | Priority |

**Notes:**
- `list1` is the default for `PptxSmartArtLayoutType.List`.
- `vList5` is available via `PptxNativeSmartArtOptions.LayoutUrnOverride`.
- Both URNs confirmed via Phase 3 WS5 donor file reverse-engineering.

### Priority group: Process

| URN | Display name | File | PptxSmartArtLayoutType | Status |
|---|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/layout/chevronList` | Chevron List | `chevronList.xml` | `Process` (default) | Priority |
| `urn:microsoft.com/office/officeart/2005/8/layout/process1` | Basic Process | `process1.xml` | `Process` (via URN override) | To Extract |

**Notes:**
- `chevronList` is the default for `PptxSmartArtLayoutType.Process`.
- `process1` is a horizontal arrow-connected process; extract from donor if needed.

### Priority group: Hierarchy

| URN | Display name | File | PptxSmartArtLayoutType | Status |
|---|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/layout/orgChart1` | Organization Chart | `orgChart1.xml` | `Hierarchy` (default) | Priority |
| `urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1` | Hierarchy | `hierarchy1.xml` | `Hierarchy` (via URN override) | To Extract |

**Notes:**
- `orgChart1` URN was confirmed via Phase 3 WS5 donor file research (`orgChart1#3` variant observed).
- `hierarchy1` is a labeled non-org-chart hierarchy; extract from donor if shape differs from orgChart1.
- `cxn` element type for hierarchy is `parOf`; `srcOrd`/`destOrd` control sibling ordering.

### Priority group: Cycle

| URN | Display name | File | PptxSmartArtLayoutType | Status |
|---|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/layout/cycle1` | Basic Cycle | `cycle1.xml` | `Cycle` (default) | To Extract |
| `urn:microsoft.com/office/officeart/2005/8/layout/blockCycle1` | Block Cycle | `blockCycle1.xml` | `Cycle` (via URN override) | To Extract |

**Notes:**
- `cycle1` is a circular flow with arrow connectors between nodes.
- `blockCycle1` uses block shapes with rounded corners; visually distinct from `cycle1`.

### Priority group: Matrix / Relationship

| URN | Display name | File | PptxSmartArtLayoutType | Status |
|---|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/layout/matrix1` | Basic Matrix | `matrix1.xml` | `Matrix` (default) | To Extract |
| `urn:microsoft.com/office/officeart/2005/8/layout/radialList1` | Radial List | `radialList1.xml` | `Relationship` (default) | To Extract |

**Notes:**
- `matrix1` places nodes in a 2×2 grid with a center element; requires exactly 4 node pts.
- `radialList1` places a center node with satellite nodes; suitable for relationship diagrams.
- If node count does not match layout expectations, PowerPoint may show placeholder nodes.

### Priority group: Pyramid

| URN | Display name | File | PptxSmartArtLayoutType | Status |
|---|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/layout/pyramid1` | Basic Pyramid | `pyramid1.xml` | `Pyramid` (default) | To Extract |
| `urn:microsoft.com/office/officeart/2005/8/layout/invertedPyramid1` | Inverted Pyramid | `invertedPyramid1.xml` | `Pyramid` (via URN override) | To Extract |

**Notes:**
- `pyramid1` stacks nodes from wide-base to narrow-top; semantic stacking order is node[0] = widest.
- `invertedPyramid1` reverses the taper; node[0] = narrowest (top).

---

## 3. Colors URN Catalog

| URN | Display name | File | Maps from PptxSmartArtStylePreset |
|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/colors/colorful1` | Colorful - Accent Colors | `colorful1.xml` | `Professional` |
| `urn:microsoft.com/office/officeart/2005/8/colors/colorful3` | Colorful - Accent Colors 3 to 4 | `colorful3.xml` | `Natural` |
| `urn:microsoft.com/office/officeart/2005/8/colors/darkLine1` | Dark Line | `darkLine1.xml` | `Contrast` |

**Notes:**
- Color XML references theme accent colors (`dk1`, `lt1`, `accent1`–`accent6`).
- Colors are theme-aware: actual rendered colors depend on the presentation's theme.
- Override via `PptxNativeSmartArtOptions.ColorsUrnOverride`.

---

## 4. Quick-Style URN Catalog

| URN | Display name | File | Maps from PptxSmartArtStylePreset |
|---|---|---|---|
| `urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1` | Simple - Flat | `simple1.xml` | `Professional` |
| `urn:microsoft.com/office/officeart/2005/8/quickstyle/simple2` | Simple - Inset | `simple2.xml` | `Natural` |
| `urn:microsoft.com/office/officeart/2005/8/quickstyle/intense1` | Intense Effect | `intense1.xml` | `Contrast` |

**Notes:**
- Quick styles define fill, line, and effect styles applied uniformly across all nodes.
- `intense1` applies 3D/emboss-like fills; may trigger additional rendering work in PowerPoint.
- Override via `PptxNativeSmartArtOptions.QuickStyleUrnOverride`.

---

## 5. Unsupported URNs (Phase 4)

The following popular SmartArt layouts are **not** supported in Phase 4 and will throw
`PptxSmartArtNotSupportedException` if referenced via `LayoutUrnOverride`:

| URN | Reason deferred |
|---|---|
| `urn:…/accentProcess1` | Complex multi-level layout; Phase 5 candidate |
| `urn:…/stackedList1` | Requires hierarchical pt nesting beyond Phase 4 scope |
| `urn:…/gear1` | Contains custom DrawingML shape paths; not diagram-part authoring |
| `urn:…/venn1` | Overlapping shape rendering; not representable in DiagramDataPart model |
| `urn:…/funnel1` | Single-path funnel; complex geometry; Phase 5 candidate |

---

## 6. Donor File Sources

All layout, colors, and style XML embedded resources are extracted from real `.pptx` files
opened in PowerPoint Desktop. The extraction procedure is:

1. Create a SmartArt in PowerPoint using the target layout (Insert > SmartArt).
2. Save the file.
3. Rename `.pptx` to `.zip` and extract.
4. Locate `ppt/diagrams/layout*.xml`, `colors*.xml`, `quickStyle*.xml`.
5. Copy the relevant file to the embedded resource folder.
6. Remove any machine-specific or file-specific metadata (e.g., `ctime`, `mtime` attributes if present).
7. Validate that the extracted XML represents the intended layout by checking `uniqueId` attribute.

Donor files are stored in the repository under:
```
SIUTeam.PPT/Resources/SmartArt/DonorSources/
  [layout-family]-donor.pptx.notes.txt  ← extraction notes, date, PowerPoint version
```

---

## 7. Adding a New Layout URN

To support a new layout URN in a future phase:

1. Extract the layout XML from a donor file (see section 6).
2. Add the XML file to `SIUTeam.PPT/Resources/SmartArt/Layouts/`.
3. Register the embedded resource in the project file.
4. Add entry to `DiagramLayoutPartBuilder._urnToResource`.
5. Add entry to this catalog document.
6. Add a test asserting the new layout passes OpenXmlValidator.
7. Add a golden snapshot for the new layout.
