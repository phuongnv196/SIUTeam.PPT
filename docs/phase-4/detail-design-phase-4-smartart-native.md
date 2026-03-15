# SIUTeam.PPT Detail Design - Phase 4 Native SmartArt

## 1. Purpose

This document translates the Phase 4 native SmartArt plan into a concrete engineering design.
It covers native part-graph architecture, builder component design, public API contracts,
relationship orchestration detail, XML authoring patterns, and validation strategy.

Phase 4 is the productization phase. Phase 3 WS5 answered "can we do this?" — Phase 4 answers "how do we ship it?"

## 2. Design Principles

1. Additive API evolution.
   - Shape-based SmartArt APIs (`AddSmartArt`, `ConvertShapesToSmartArt`, etc.) are unchanged.
   - Native APIs are new names with explicit `Native` qualifier.

2. Open XML correctness first.
   - All generated packages must pass OpenXmlValidator.
   - Relationship graph must be structurally complete before any test passes.

3. Donor-file fidelity as the baseline.
   - When in doubt about layout XML structure, match the donor file exactly and reduce from there.
   - Do not invent layout XML; extract from donor and adapt.

4. Minimal DiagramPersistLayoutPart content.
   - Persist-layout cache is the most fragile part of native SmartArt.
   - Ship with minimal/empty geometry cache and let PowerPoint auto-layout on first open.
   - Update cache only after roundtrip confirmation.

5. Content-agnostic data encoding.
   - DiagramDataPart must accept arbitrary node text from caller input.
   - No hard-coded node labels in production code.

6. Coexistence with shape-based path.
   - Both paths share `PptxSmartArtLayoutType` and `PptxSmartArtOptions`.
   - Caller chooses path; no implicit fallback from native to shape-based (fail explicitly).

## 3. Target Architecture

### 3.1 Layer overview

```
Public Fluent API (slide.AddNativeSmartArt(...))
  ↓
NativeSmartArtFacade (maps public options → builder parameters)
  ↓
NativeSmartArtBuilder (orchestrates all part builders)
  ├── DiagramDataPartBuilder
  ├── DiagramLayoutPartBuilder
  ├── DiagramColorsPartBuilder
  ├── DiagramStylePartBuilder
  ├── DiagramPersistLayoutPartBuilder
  └── DiagramRelationshipOrchestrator
  ↓
Slide graphicFrame element (final assembly on slide XML)
```

### 3.2 Package structure for one native SmartArt

After adding one native SmartArt to a slide, the package must contain:

```
ppt/
  slides/slide1.xml                ← graphicFrame with dgm:relIds, data/layout/colors/style
  diagrams/
    data1.xml                      ← DiagramDataPart
    layout1.xml                    ← DiagramLayoutDefinitionPart
    colors1.xml                    ← DiagramColorsPart
    quickStyle1.xml                ← DiagramStylePart
    drawing1.xml                   ← DiagramPersistLayoutPart  (persistence/geometry cache)
  slides/_rels/slide1.xml.rels     ← 5 new relationships pointing to diagrams/*
  [Content_Types].xml              ← 5 new content type entries
```

### 3.3 graphicFrame element on slide

```xml
<p:sp>  <!-- not applicable; native SmartArt uses graphicFrame, not sp -->
<p:graphicFrame>
  <p:nvGraphicFramePr>
    <p:cNvPr id="..." name="SmartArt 1"/>
    <p:cNvGraphicFramePr/>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm>
    <a:off x="685800" y="1371600"/>
    <a:ext cx="8229600" cy="4914000"/>
  </p:xfrm>
  <a:graphic>
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
      <dgm:relIds
        r:dm="rId1"
        r:lo="rId2"
        r:qs="rId3"
        r:cs="rId4"
        xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>
```

Note: `dgm:relIds` attributes map to: `r:dm` = diagramData, `r:lo` = diagramLayout,
`r:qs` = diagramQuickStyle, `r:cs` = diagramColors.
DiagramPersistLayoutPart is referenced from DiagramDataPart, not from the slide directly.

## 4. DiagramDataPart Design

### 4.1 Root element structure

```xml
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <dgm:ptLst>
    <!-- one <dgm:pt> per node + one root pt (type="doc") + one "bg" pt -->
  </dgm:ptLst>
  <dgm:cxnLst>
    <!-- one <dgm:cxn> per directed edge (for hierarchy/process) -->
  </dgm:cxnLst>
  <dgm:bg/>
  <dgm:whole/>
  <dgm:extLst>
    <a:ext uri="{...}">
      <dsp:dataModelExt relId="rId5" minVer="12.0"/>  <!-- points to DiagramPersistLayoutPart -->
    </a:ext>
  </dgm:extLst>
</dgm:dataModel>
```

### 4.2 Point (pt) element

```xml
<dgm:pt modelId="{GUID}" type="node">
  <dgm:prSet/>
  <dgm:spPr/>
  <dgm:t>
    <a:bodyPr/>
    <a:lstStyle/>
    <a:p>
      <a:r><a:t>Node Label Text</a:t></a:r>
    </a:p>
  </dgm:t>
</dgm:pt>
```

Point types relevant for Phase 4:
- `doc` — document root (exactly one per diagram, no visible label)
- `node` — data node (carries text, visible in diagram)
- `parTrans` — parent-transition (for hierarchy connectors)
- `sibTrans` — sibling-transition (for process ordering)

### 4.3 Connection (cxn) element

```xml
<dgm:cxn modelId="{GUID}" type="parOf" srcId="{parent-GUID}" destId="{child-GUID}" srcOrd="0" destOrd="0"/>
```

Connection types:
- `parOf` — parent-of relationship (hierarchy trees)
- `presOf` — presentation relationship (layout binding hints)

### 4.4 Node GUID management

All `modelId` values must be unique GUIDs formatted as `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`.
The `DiagramDataPartBuilder` allocates GUIDs at construction time and caches them for relationship building.

## 5. DiagramLayoutDefinitionPart Design

### 5.1 Structure overview

The layout definition XML is a complex schema-driven document. Phase 4 uses the donor-derived
approach: extract layout XML from a real PowerPoint file for each layout URN, then adapt the
`<dgm:t>` (title) and `<dgm:desc>` elements, keeping the rest verbatim.

Key elements in the layout definition:

```xml
<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/list1">
  <dgm:title val="Basic Block List"/>
  <dgm:desc val="..."/>
  <dgm:sampData>...</dgm:sampData>
  <dgm:styleData>...</dgm:styleData>
  <dgm:clrData>...</dgm:clrData>
  <!-- snip: layout rules via <dgm:layoutNode>, <dgm:forEach>, <dgm:choose>, <dgm:alg> -->
</dgm:layoutDef>
```

### 5.2 Layout URN to file mapping

| Layout family | Layout URN | Source file |
|---|---|---|
| List (block) | `urn:microsoft.com/office/officeart/2005/8/layout/list1` | Extracted from donor list1.pptx |
| List (vertical) | `urn:microsoft.com/office/officeart/2005/8/layout/vList5` | Extracted from donor vList.pptx |
| Process (chevron) | `urn:microsoft.com/office/officeart/2005/8/layout/chevronList` | To be extracted |
| Hierarchy/Org | `urn:microsoft.com/office/officeart/2005/8/layout/orgChart1` | Extracted from donor orgChart.pptx |
| Cycle | `urn:microsoft.com/office/officeart/2005/8/layout/cycle1` | To be extracted |
| Matrix | `urn:microsoft.com/office/officeart/2005/8/layout/matrix1` | To be extracted |
| Pyramid | `urn:microsoft.com/office/officeart/2005/8/layout/pyramid1` | To be extracted |
| Relationship | `urn:microsoft.com/office/officeart/2005/8/layout/radialList1` | To be extracted |

Full URN catalog: see [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md).

### 5.3 Layout XML embedding strategy

Layout XML is embedded as a string resource (embedded resource in the assembly) keyed by URN.
`DiagramLayoutPartBuilder.GetLayoutXml(urn)` returns the raw XML string for a given URN.
Layout XML is never generated programmatically; it is always loaded from embedded resources.

## 6. DiagramColorsPart and DiagramStylePart Design

### 6.1 Colors part structure

```xml
<dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/colorful1">
  <!-- accent-based colorTransform elements -->
</dgm:colorsDef>
```

Phase 4 maps `PptxSmartArtStylePreset` to a colors URN:
- `Professional` → `colorful1`
- `Natural` → `colorful3`
- `Contrast` → `darkLine1`

### 6.2 Style (QuickStyle) part structure

```xml
<dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
              uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1">
  <!-- effectStyle, lineStyle, fillStyle references -->
</dgm:styleDef>
```

Phase 4 maps `PptxSmartArtStylePreset` to a quick-style URN:
- `Professional` → `simple1` (flat, no 3D)
- `Natural` → `simple2`
- `Contrast` → `intense1`

### 6.3 Embedding strategy

Same as layout XML: embedded string resources keyed by URN.
`DiagramColorsPartBuilder.GetColorsXml(urn)` and `DiagramStylePartBuilder.GetStyleXml(urn)`.

## 7. DiagramPersistLayoutPart Design

### 7.1 Strategy

Ship with an empty/minimal persist-layout part for Phase 4 initial release.
Rationale: PowerPoint Desktop will auto-layout on first open; the cache is rebuilt on save.
An incorrect cache causes rendering artifacts harder to debug than a missing cache.

### 7.2 Minimal structure

```xml
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram">
  <!-- empty spTree; PowerPoint will populate geometry on first open -->
  <dsp:spTree>
    <p:cNvGrpSpPr/>
    <p:grpSpPr>
      <a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>
    </p:grpSpPr>
  </dsp:spTree>
</dsp:drawing>
```

### 7.3 Post-roundtrip update (Phase 5 consideration)

After Desktop roundtrip, the persist-layout part will be populated by PowerPoint's engine.
Phase 5 could capture and embed these populated caches to avoid the "auto-layout on first open" behavior.
This is explicitly out of scope for Phase 4.

## 8. DiagramRelationshipOrchestrator Design

### 8.1 Responsibilities

- Add all 5 diagram parts to the package.
- Add 5 relationships from the slide part to the diagram parts.
- Set correct content types in `[Content_Types].xml`.
- Generate consecutive part names: `data1.xml`, `layout1.xml`, etc. (increment for multiple SmartArts).

### 8.2 Content type map

| Part | Content Type |
|---|---|
| DiagramDataPart | `application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml` |
| DiagramLayoutDefinitionPart | `application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml` |
| DiagramColorsPart | `application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml` |
| DiagramStylePart | `application/vnd.openxmlformats-officedocument.drawingml.diagramQuickStyle+xml` |
| DiagramPersistLayoutPart | `application/vnd.ms-office.activeX+xml` | (see note) |

Note: DiagramPersistLayoutPart content type is `application/vnd.ms-office.drawing.diagramDrawing+xml`
in modern packages. Verify against donor file content types before shipping WS1.

### 8.3 Relationship type map

| Part | Relationship type |
|---|---|
| DiagramDataPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData` |
| DiagramLayoutDefinitionPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout` |
| DiagramColorsPart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors` |
| DiagramStylePart | `http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle` |
| DiagramPersistLayoutPart | Referenced from DiagramDataPart `extLst`, not from slide rels |

## 9. Public API Design

### 9.1 New methods on slide entry point

```csharp
public PptxSlide AddNativeSmartArt(
    IEnumerable<string> items,
    PptxSmartArtLayoutType layout,
    PptxNativeSmartArtOptions? options = null);

public PptxSlide AddNativeSmartArt(
    PptxSmartArtDefinition definition,
    PptxNativeSmartArtOptions? options = null);

public PptxSlide AddNativeSmartArtFromCollection<T>(
    IEnumerable<T> source,
    Func<T, string> labelSelector,
    PptxSmartArtLayoutType layout,
    PptxNativeSmartArtOptions? options = null);

public PptxSlide AddNativeOrgChartSmartArtFromParentChild<T>(
    IEnumerable<T> source,
    Func<T, string> idSelector,
    Func<T, string?> parentIdSelector,
    Func<T, string> labelSelector,
    PptxNativeSmartArtOptions? options = null);

public PptxSlide AddNativeOrgChartSmartArtFromTree<T>(
    IEnumerable<T> roots,
    Func<T, IEnumerable<T>?> childrenSelector,
    Func<T, string> labelSelector,
    Func<T, string>? idSelector = null,
    PptxNativeSmartArtOptions? options = null);
```

### 9.2 PptxNativeSmartArtOptions

```csharp
public sealed class PptxNativeSmartArtOptions : PptxSmartArtOptions
{
    /// <summary>Override the layout URN. If null, derived from LayoutType.</summary>
    public string? LayoutUrnOverride { get; init; }

    /// <summary>Override the colors URN. If null, derived from StylePreset.</summary>
    public string? ColorsUrnOverride { get; init; }

    /// <summary>Override the quick-style URN. If null, derived from StylePreset.</summary>
    public string? QuickStyleUrnOverride { get; init; }

    /// <summary>
    /// If true, persist-layout part is written as empty (default).
    /// If false, skip persist-layout part (advanced use only).
    /// </summary>
    public bool WriteEmptyPersistLayout { get; init; } = true;
}
```

## 10. Validation Strategy

### 10.1 OpenXmlValidator

Run `OpenXmlValidator.Validate(package)` after every build for every test.
Target: zero errors for all layout families.

### 10.2 Golden snapshot testing

Each layout family has a dedicated golden snapshot file for its DiagramDataPart XML.
Snapshot comparison should be deterministic: GUIDs in node `modelId` values must be seeded or replaced
with placeholder values before comparison (to avoid GUID churn breaking snapshots).

Strategy: replace all `{GUID}` values with sequential `{00000000-0000-0000-0000-00000000000N}` before snapshot comparison.

### 10.3 Relationship count assertion

A test helper should assert that the slide part `.Relationships.Count` is >= 5 after each native SmartArt addition.

### 10.4 PowerPoint Desktop roundtrip

Same COM automation script used in Phase 3 (`Get-ComObject PowerPoint.Application`).
Pass criteria: status = "PASS", slide count stable, no exception thrown.

## 11. Migration from Shape-based Path

See [migration-notes-phase-4-smartart-native.md](migration-notes-phase-4-smartart-native.md) for full details.

Summary:
- Shape-based APIs (`AddSmartArt`, `ConvertShapesToSmartArt`) are unchanged.
- Native APIs require no migration from existing callers — they are additive.
- Users who want native SmartArt call `AddNativeSmartArt` instead of `AddSmartArt`.
- No flag or option on existing APIs switches to native mode.

## 12. Related Documents

- [plan-phase-4-smartart-native.md](plan-phase-4-smartart-native.md)
- [checklist-phase-4-smartart-native.md](checklist-phase-4-smartart-native.md)
- [native-smartart-builder-design.md](native-smartart-builder-design.md)
- [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md)
- [phase3-to-phase4-handoff.md](phase3-to-phase4-handoff.md)
