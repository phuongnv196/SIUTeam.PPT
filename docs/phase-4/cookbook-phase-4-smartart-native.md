# Cookbook Phase 4 - Native SmartArt

This cookbook documents the implemented Phase 4 native SmartArt APIs.

## Create a Native Process SmartArt from an Array of Labels

```csharp
using var ppt = PptxDocument.Create(outputPath);
var slide = ppt.AddSlide();

slide.AddNativeSmartArt(
    new[] { "Collect", "Validate", "Transform", "Publish" },
    PptxSmartArtLayoutType.Process,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 120, 960, 180),
        StylePreset = PptxSmartArtStylePreset.Professional,
    });

ppt.Save();
```

## Create a Native List SmartArt from an Array of Labels

```csharp
slide.AddNativeSmartArt(
    new[] { "Requirements", "Design", "Build", "Test", "Deploy" },
    PptxSmartArtLayoutType.List,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 120, 420, 300),
        StylePreset = PptxSmartArtStylePreset.Natural,
    });
```

## Create a Native Org Chart from Parent-Child Records

```csharp
var people = new[]
{
    new { Id = "ceo",  ParentId = (string?)null, Name = "CEO" },
    new { Id = "eng",  ParentId = "ceo",         Name = "Engineering" },
    new { Id = "ops",  ParentId = "ceo",         Name = "Operations" },
    new { Id = "qa",   ParentId = "eng",         Name = "QA" },
    new { Id = "dev",  ParentId = "eng",         Name = "Dev" },
};

slide.AddNativeOrgChartSmartArtFromParentChild(
    people,
    x => x.Id,
    x => x.ParentId,
    x => x.Name,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 250, 960, 300),
        StylePreset = PptxSmartArtStylePreset.Professional,
    });
```

## Create a Native Org Chart from a Tree Object

```csharp
var roots = new[]
{
    new OrgNode("CEO", new[]
    {
        new OrgNode("Product"),
        new OrgNode("Engineering", new[]
        {
            new OrgNode("QA"),
            new OrgNode("Dev"),
        }),
    }),
};

slide.AddNativeOrgChartSmartArtFromTree(
    roots,
    x => x.Children,
    x => x.Name);

public sealed record OrgNode(string Name, IReadOnlyList<OrgNode>? Children = null);
```

## Create a Native Relationship SmartArt

```csharp
slide.AddNativeSmartArt(
    new[] { "Input", "Mapping", "Outcome" },
    PptxSmartArtLayoutType.Relationship,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(160, 140, 700, 260),
        StylePreset = PptxSmartArtStylePreset.Contrast,
    });
```

## Create a Native Cycle SmartArt

```csharp
slide.AddNativeSmartArt(
    new[] { "Plan", "Execute", "Review", "Improve" },
    PptxSmartArtLayoutType.Cycle,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(200, 150, 600, 400),
    });
```

## Create a Native Matrix SmartArt

```csharp
slide.AddNativeSmartArt(
    new[] { "Strategy", "People", "Process", "Technology" },
    PptxSmartArtLayoutType.Matrix,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(100, 150, 700, 400),
    });
```

## Create a Native Pyramid SmartArt

```csharp
slide.AddNativeSmartArt(
    new[] { "Vision", "Strategy", "Tactics", "Operations" },
    PptxSmartArtLayoutType.Pyramid,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(200, 100, 600, 450),
        StylePreset = PptxSmartArtStylePreset.Contrast,
    });
```

## Create Native SmartArt from a Definition Object

```csharp
var definition = new PptxSmartArtDefinition
{
    LayoutType = PptxSmartArtLayoutType.Process,
    Nodes = new[]
    {
        new PptxSmartArtNode { Id = "n1", Text = "Step A" },
        new PptxSmartArtNode { Id = "n2", Text = "Step B" },
        new PptxSmartArtNode { Id = "n3", Text = "Step C" },
    },
};

slide.AddNativeSmartArt(definition, new PptxNativeSmartArtOptions
{
    Bounds = PptxRect.FromPixels(60, 120, 960, 180),
});
```

## Override Layout URN (Advanced)

```csharp
// Use a specific SmartArt layout URN not in the default mapping
slide.AddNativeSmartArt(
    new[] { "A", "B", "C", "D", "E" },
    PptxSmartArtLayoutType.List,
    new PptxNativeSmartArtOptions
    {
        LayoutUrnOverride = "urn:microsoft.com/office/officeart/2005/8/layout/vList5",
        Bounds = PptxRect.FromPixels(60, 120, 400, 450),
    });
```

## Validation Loop Pattern

```csharp
using var ppt = PptxDocument.Create(outputPath);
var slide = ppt.AddSlide();

slide.AddNativeSmartArt(
    new[] { "Alpha", "Beta", "Gamma" },
    PptxSmartArtLayoutType.Cycle,
    new PptxNativeSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(200, 160, 600, 380),
    });

ppt.Save();

// After save, validate with OpenXmlValidator
using var pkg = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(outputPath, false);
var validator = new DocumentFormat.OpenXml.Validation.OpenXmlValidator();
var errors = validator.Validate(pkg).ToList();
Console.WriteLine($"Validation errors: {errors.Count}");
foreach (var e in errors)
    Console.WriteLine($"  [{e.ErrorType}] {e.Description} @ {e.Path?.XPath}");
```

## Notes

- `AddNativeSmartArt*` methods produce native Open XML diagram parts, not shapes.
  PowerPoint can fully edit the diagram after opening the file.
- If you need shape-based fallback for compatibility with older non-standard viewers,
  use `AddSmartArt*` (Phase 3 methods) instead.
- `PptxNativeSmartArtOptions` supports `Bounds`, `StylePreset`, and optional layout/colors/quick-style URN overrides.
- `LayoutUrnOverride`, `ColorsUrnOverride`, and `QuickStyleUrnOverride` let you force specific donor-derived URNs.
- DiagramPersistLayoutPart is written as an empty geometry cache by default.
  PowerPoint auto-layouts on first open and populates the cache on save.
