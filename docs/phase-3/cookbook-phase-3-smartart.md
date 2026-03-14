# Cookbook Phase 3 SmartArt

## Create Process from Collection

```csharp
using var ppt = PptxDocument.Create(outputPath);
var slide = ppt.AddSlide();

slide.AddSmartArtFromCollection(
    new[] { "Collect", "Validate", "Transform", "Publish" },
    x => x,
    PptxSmartArtLayoutType.Process,
    new PptxSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 120, 960, 180),
        StylePreset = PptxSmartArtStylePreset.Professional,
    });

ppt.Save();
```

## Create Org Chart from Parent-Child Records

```csharp
var people = new[]
{
    new { Id = "ceo", ParentId = (string?)null, Name = "CEO" },
    new { Id = "eng", ParentId = "ceo", Name = "Engineering" },
    new { Id = "ops", ParentId = "ceo", Name = "Operations" },
};

slide.AddOrgChartSmartArtFromParentChild(
    people,
    x => x.Id,
    x => x.ParentId,
    x => x.Name,
    new PptxSmartArtOptions
    {
        Bounds = PptxRect.FromPixels(60, 250, 960, 260),
        StylePreset = PptxSmartArtStylePreset.Natural,
    });
```

## Create Org Chart from Tree

```csharp
var roots = new[]
{
    new OrgNode("CEO", new[]
    {
        new OrgNode("Product"),
        new OrgNode("Engineering", new[] { new OrgNode("QA") }),
    }),
};

slide.AddOrgChartSmartArtFromTree(
    roots,
    x => x.Children,
    x => x.Name,
    x => x.Name);

public sealed record OrgNode(string Name, IReadOnlyList<OrgNode>? Children = null);
```

## Convert Existing Shapes to SmartArt

```csharp
var names = slide.GetShapeNames()
    .Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase))
    .ToArray();

slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
{
    SourceShapeNames = names,
    AutoDetectLayout = true,
});
```

## Recommended Validation Loop

1. Run tests:
- `dotnet test .\\SIUTeam.PPT.Tests\\SIUTeam.PPT.Tests.csproj`

2. Build example deck:
- `dotnet run --project .\\SIUTeam.PPT.Example\\SIUTeam.PPT.Example.csproj`

3. Inspect SmartArt golden tests:
- `SmartArtXmlMatchesGoldenFile`
- `SmartArtDataBindingXmlMatchesGoldenFile`
