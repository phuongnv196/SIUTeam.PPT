# Cookbook Phase 2

## Template Binding

Use `BindTemplate(data, options)` when the deck contains placeholders, conditional blocks, or repeat blocks.

```csharp
using var ppt = PptxDocument.Create(outputPath);
ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Hello {{customer.name}}");
ppt.BindTemplate(new { customer = new { name = "Contoso" } });
ppt.Save();
```

Supported patterns:
- `{{key}}`
- `{{customer.name}}`
- `{{#if flags.show}}...{{/if}}`
- `{{#each items}}...{{/each}}`
- `{{this}}`
- Split placeholders across multiple DrawingML runs in the same paragraph
- Slide repeat marker: `{{#each items}}{{/each}}`

## Repeating Template Slide

Create a hidden marker shape on the template slide, then use normal placeholders elsewhere on that same slide.

```csharp
slide.AddTextBox(PptxRect.FromPixels(10, 10, 10, 10), new[] { PptxParagraph.FromText("{{#each users}}{{/each}}") }, name: "Repeat Marker");
slide.AddTextBox(PptxRect.FromPixels(60, 140, 900, 70), "Name: {{name}}");
```

## Repeating Shapes

Use `#each` as the full content of a shape or text box to clone that shape once per item.

```csharp
slide.AddTextBox(
    PptxRect.FromPixels(60, 200, 320, 60),
    new[] { PptxParagraph.FromText("{{#each highlights}}{{title}} - {{value}}{{/each}}") },
    name: "Repeated Highlight");
```

## Repeating Table Rows

Use `#each` in every templated cell of the row. All repeated cells in that row must point to the same collection.

```csharp
slide.AddTable(PptxRect.FromPixels(50, 50, 500, 180), 2, 2, name: "Users Table");
slide.SetTableCellText("Users Table", 1, 0, "{{#each users}}{{name}}{{/each}}");
slide.SetTableCellText("Users Table", 1, 1, "{{#each users}}{{score}}{{/each}}");
```

## Chart Native Path

Prefer `RenderStrategy = NativePreferred` and `EmbedWorkbookData = true` for editable chart data.

```csharp
slide.AddChart(
    PptxRect.FromPixels(60, 100, 620, 320),
    PptxChartType.Line,
    data,
    "Revenue",
    new PptxChartOptions
    {
        RenderStrategy = PptxChartRenderStrategy.NativePreferred,
        EmbedWorkbookData = true,
    });
```

## Reliability Guard Rails

The library throws `PptxOperationException` with stable `DetailCode` values for unsupported inputs and malformed packages.

Use these codes in tests and automation instead of matching raw messages.

## Performance Workflow

1. Run local metrics: `./scripts/run-benchmarks.ps1`
2. Compare to baseline: `./scripts/check-perf-regression.ps1`
3. Inspect `Artifacts/Benchmarks/Latest/phase-2-metrics.md`
