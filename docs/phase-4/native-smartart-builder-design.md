# Native SmartArt Builder Design

## 1. Purpose

This document provides the detailed component-level design for `NativeSmartArtBuilder` and its
sub-builders. It is the engineering reference for WS1 implementation.

This document builds on:
- Phase 3 WS5 research: `ws5-native-smartart-research.md` (donor file analysis, URNs, relationships)
- Phase 4 detail design: `detail-design-phase-4-smartart-native.md` (architecture and API contracts)

---

## 2. Component Map

```
NativeSmartArtFacade
│  Translates PptxSmartArtDefinition + PptxNativeSmartArtOptions
│  into NativeSmartArtBuildContext
│
└─► NativeSmartArtBuilder
      │
      ├─► DiagramDataPartBuilder
      │     Builds DiagramDataPart XML:
      │       - allocates node GUIDs
      │       - encodes <dgm:ptLst> (doc pt + node pts)
      │       - encodes <dgm:cxnLst> (edges as cxn elements)
      │       - encodes extLst referencing DiagramPersistLayoutPart relId
      │
      ├─► DiagramLayoutPartBuilder
      │     Selects layout XML from embedded resource by URN
      │     Embeds as DiagramLayoutDefinitionPart content
      │
      ├─► DiagramColorsPartBuilder
      │     Selects colors XML from embedded resource by colors URN
      │     (maps PptxSmartArtStylePreset → colorsUrn)
      │
      ├─► DiagramStylePartBuilder
      │     Selects styleDef XML from embedded resource by quick-style URN
      │     (maps PptxSmartArtStylePreset → quickStyleUrn)
      │
      ├─► DiagramPersistLayoutPartBuilder
      │     Builds minimal empty geometry cache XML
      │     (DiagramPersistLayoutPart content)
      │
      └─► DiagramRelationshipOrchestrator
            Adds all 5 parts to the OpenXmlPackage
            Adds 4 relationships from slide → diagram parts
            Adds 1 relationship from DiagramDataPart → DiagramPersistLayoutPart
            Adds content types for all 5 new parts
            Builds graphicFrame element with correct r:dm/r:lo/r:qs/r:cs attributes
```

---

## 3. NativeSmartArtBuildContext

Internal context object passed between builder stages:

```csharp
internal sealed class NativeSmartArtBuildContext
{
    // Input
    public required PptxSmartArtDefinition Definition { get; init; }
    public required PptxNativeSmartArtOptions Options { get; init; }
    public required string LayoutUrn { get; init; }
    public required string ColorsUrn { get; init; }
    public required string QuickStyleUrn { get; init; }

    // GUID registry: node index → GUID string {XXXXXXXX-...}
    public Dictionary<int, string> NodeGuids { get; } = new();

    // Doc root GUID (always index 0)
    public string DocRootGuid { get; set; } = string.Empty;

    // rId values assigned by orchestrator
    public string RIdData { get; set; } = string.Empty;      // r:dm
    public string RIdLayout { get; set; } = string.Empty;    // r:lo
    public string RIdQuickStyle { get; set; } = string.Empty;// r:qs
    public string RIdColors { get; set; } = string.Empty;    // r:cs
    public string RIdPersist { get; set; } = string.Empty;   // from DiagramDataPart extLst
}
```

---

## 4. DiagramDataPartBuilder

### 4.1 Responsibilities

- Allocate a GUID for the `doc` root point.
- Allocate a GUID for each input node.
- Build the `<dgm:ptLst>` with doc root + one `node` pt per input.
- Build the `<dgm:cxnLst>` with one `parOf` cxn per edge in the definition.
- Build the `<dgm:extLst>` referencing the DiagramPersistLayoutPart via `dsp:dataModelExt relId`.
- Return the full XML string for DiagramDataPart content.

### 4.2 GUID allocation

```csharp
private static string NewGuid() => $"{{{Guid.NewGuid().ToString("D").ToUpperInvariant()}}}";
```

All GUIDs are allocated during `BuildContext` initialization, before any XML is written.
This ensures consistent ordering within a single build context.

For snapshot testing, replace `Guid.NewGuid()` with a seeded counter when a test flag is active:

```csharp
// In test mode: deterministic GUIDs
private int _guidCounter = 0;
private string NextTestGuid() => $"{{00000000-0000-0000-0000-{_guidCounter++:D12}}}";
```

### 4.3 ptLst structure

```
doc-root pt (type="doc", no <dgm:t>)
bg pt       (type="bg", no <dgm:t>)
node pt × N (type="node", <dgm:t> contains label text)
```

For hierarchy layouts, `parTrans` and `sibTrans` pts are inserted between parent and each child.
These intermediate points are required by hierarchy layout algorithms in PowerPoint.

Hierarchy pt sequence per parent-child relationship:
```
parent-node pt
  parTrans pt (modelId = new GUID, type="parTrans", ptType="parTrans")
  sibTransSeparator pt (type="sibTrans")
  child-node pt
```

### 4.4 cxnLst structure

For flat layouts (List, Process, Cycle, Matrix, Pyramid):
- One `parOf` cxn from doc-root to each node.
- Optional `presOf` cxns for ordering in Process layouts.

For Hierarchy layout:
- One `parOf` cxn from parent node to each child node (srcId = parent GUID, destId = child GUID).
- One `parTrans` cxn for each parent-child transition point.

---

## 5. DiagramLayoutPartBuilder

### 5.1 Embedded resource layout

Layout XML files are stored as embedded resources in the assembly:

```
SIUTeam.PPT/Resources/SmartArt/Layouts/
  list1.xml
  vList5.xml
  chevronList.xml
  orgChart1.xml
  cycle1.xml
  matrix1.xml
  radialList1.xml
  pyramid1.xml
```

### 5.2 URN-to-resource mapping

```csharp
private static readonly Dictionary<string, string> _urnToResource = new()
{
    ["urn:microsoft.com/office/officeart/2005/8/layout/list1"]       = "list1.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/vList5"]      = "vList5.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/chevronList"] = "chevronList.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"]   = "orgChart1.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/cycle1"]      = "cycle1.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/matrix1"]     = "matrix1.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/radialList1"] = "radialList1.xml",
    ["urn:microsoft.com/office/officeart/2005/8/layout/pyramid1"]    = "pyramid1.xml",
};
```

Unsupported URNs throw `PptxSmartArtNotSupportedException(urn)`.

### 5.3 Layout type to URN mapping

Default URNs for each `PptxSmartArtLayoutType`:

```csharp
private static string GetDefaultUrn(PptxSmartArtLayoutType layoutType) => layoutType switch
{
    PptxSmartArtLayoutType.List        => "urn:microsoft.com/office/officeart/2005/8/layout/list1",
    PptxSmartArtLayoutType.Process     => "urn:microsoft.com/office/officeart/2005/8/layout/chevronList",
    PptxSmartArtLayoutType.Hierarchy   => "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1",
    PptxSmartArtLayoutType.Cycle       => "urn:microsoft.com/office/officeart/2005/8/layout/cycle1",
    PptxSmartArtLayoutType.Matrix      => "urn:microsoft.com/office/officeart/2005/8/layout/matrix1",
    PptxSmartArtLayoutType.Relationship=> "urn:microsoft.com/office/officeart/2005/8/layout/radialList1",
    PptxSmartArtLayoutType.Pyramid     => "urn:microsoft.com/office/officeart/2005/8/layout/pyramid1",
    _ => throw new PptxSmartArtNotSupportedException(
             $"PptxSmartArtLayoutType.{layoutType} has no native layout URN mapping."),
};
```

---

## 6. DiagramColorsPartBuilder and DiagramStylePartBuilder

Same embedded resource pattern as layout:

```
SIUTeam.PPT/Resources/SmartArt/Colors/
  colorful1.xml
  colorful3.xml
  darkLine1.xml

SIUTeam.PPT/Resources/SmartArt/Styles/
  simple1.xml
  simple2.xml
  intense1.xml
```

Style preset to URN mapping:

```csharp
// Colors
PptxSmartArtStylePreset.Professional => "urn:…/colors/colorful1"
PptxSmartArtStylePreset.Natural      => "urn:…/colors/colorful3"
PptxSmartArtStylePreset.Contrast     => "urn:…/colors/darkLine1"

// Quick styles
PptxSmartArtStylePreset.Professional => "urn:…/quickstyle/simple1"
PptxSmartArtStylePreset.Natural      => "urn:…/quickstyle/simple2"
PptxSmartArtStylePreset.Contrast     => "urn:…/quickstyle/intense1"
```

---

## 7. DiagramPersistLayoutPartBuilder

### 7.1 Output

Produces a minimal empty drawing XML string:

```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram">
  <dsp:spTree>
    <p:cNvGrpSpPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>
    <p:grpSpPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <a:xfrm xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:off x="0" y="0"/>
        <a:ext cx="0" cy="0"/>
        <a:chOff x="0" y="0"/>
        <a:chExt cx="0" cy="0"/>
      </a:xfrm>
    </p:grpSpPr>
  </dsp:spTree>
</dsp:drawing>
```

PowerPoint repopulates this on first open and save.

---

## 8. DiagramRelationshipOrchestrator

### 8.1 Step sequence

1. Generate consecutive part URIs:
   - Query existing `diagrams/data*.xml` count → next index N
   - Parts: `diagrams/dataN.xml`, `diagrams/layoutN.xml`, `diagrams/colorsN.xml`, `diagrams/quickStyleN.xml`, `diagrams/drawingN.xml`

2. Add each part to the package with correct content type.

3. Add 4 relationships from `SlidePart` to diagram parts:
   - `rId = slidePart.GetNextRelationshipId()`
   - Store assigned rIds in `NativeSmartArtBuildContext`

4. Add 1 relationship from `DiagramDataPart` to `DiagramPersistLayoutPart`.

5. Set `RIdPersist` in context (needed for `extLst` in DiagramDataPart).

6. Build the `<p:graphicFrame>` element and append to slide `spTree`.

### 8.2 graphicFrame bounds

Convert `PptxNativeSmartArtOptions.Bounds` (pixels) to EMUs:
- EMU = pixel × 9144 (at 96 DPI: 914400 EMU per inch, 96 px per inch → 9525 EMU/px)
- Standard conversion: `emus = (long)(pixels * 9525)` at 96 DPI

---

## 9. Test Harness Design

### 9.1 WS1 smoke test

```csharp
[Fact]
public void AddNativeSmartArt_SingleNode_PassesValidator()
{
    using var ms = new MemoryStream();
    using var ppt = PptxDocument.Create(ms);
    var slide = ppt.AddSlide();

    slide.AddNativeSmartArt(
        new[] { "Only Node" },
        PptxSmartArtLayoutType.List);

    ppt.Save();
    ms.Position = 0;

    using var pkg = PresentationDocument.Open(ms, false);
    var errors = new OpenXmlValidator().Validate(pkg).ToList();
    Assert.Empty(errors);
}
```

### 9.2 Relationship count test

```csharp
[Fact]
public void AddNativeSmartArt_CreatesExactlyFiveDiagramPartRelationships()
{
    using var ms = new MemoryStream();
    using var ppt = PptxDocument.Create(ms);
    var slide = ppt.AddSlide();
    slide.AddNativeSmartArt(new[] { "A", "B" }, PptxSmartArtLayoutType.Process);
    ppt.Save();
    ms.Position = 0;

    using var pkg = PresentationDocument.Open(ms, false);
    var slideRels = pkg.PresentationPart!.SlideParts.First().Relationships;
    var diagramRels = slideRels
        .Where(r => r.RelationshipType.Contains("diagram"))
        .ToList();
    Assert.Equal(4, diagramRels.Count); // 4 from slide; persist is from DataPart
}
```

---

## 10. Related Documents

- [detail-design-phase-4-smartart-native.md](detail-design-phase-4-smartart-native.md)
- [native-smartart-layout-catalog.md](native-smartart-layout-catalog.md)
- [phase3-to-phase4-handoff.md](phase3-to-phase4-handoff.md)
- Phase 3: `ws5-native-smartart-research.md`
- Phase 3: `ws5-native-smartart-viability-memo.md`
