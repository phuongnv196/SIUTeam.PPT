# SIUTeam.PPT

SIUTeam.PPT is a .NET library for creating and editing PowerPoint (PPTX) files with Open XML.

## Current Status

- v1 roadmap implementation is complete.
- The library covers new deck creation and existing deck editing.
- Core areas include charts, shapes, text/table, animations, and theme/layout/master flows.
- Test coverage includes package validation and golden snapshot regression.

## Implemented in v1

- Create new presentations.
- Open and edit existing PPTX files (`Open`, list slides, delete/move/duplicate, update content).
- Add slides with default or custom layouts.
- Add text boxes and rich text (run style, bullets/numbering, alignment, spacing, autofit, vertical text).
- Add shapes, lines/connectors, action-style buttons, and equation shapes.
- Add images from path/base64/byte[]/stream with crop/rotate/flip/transparency support.
- Add tables (styles, borders/fills, merge/split, rich text in cells).
- Add charts through a unified `AddChart(...)` API with legend/labels/axes/markers/secondary-axis options.
- Set solid, gradient, and image slide backgrounds.
- Set basic transitions (none, fade, push, wipe).
- Add detailed object animations (timing, trigger, text animation, repeat/rewind/auto-reverse, update/remove/reorder).
- Apply theme/layout/master APIs (`ApplyTheme`, `AddSlideLayout`, `CreateFromTemplate`).

## Test and Stability

- OpenXml package validation for key scenarios.
- Golden-file snapshot regression for slide/chart/image/animation outputs.
- Example deck generation with 0 validator errors.

## Chart Type Support

Supported chart families include:

- Column: ClusteredColumn, StackedColumn, Column3D
- Bar: ClusteredBar, StackedBar, Bar3D
- Line
- Pie, Doughnut
- Area
- Scatter
- Stock
- Radar
- ComboColumnLine
- Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, Funnel

Important note:

- Newer Office chart types (Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, Funnel) currently use safe fallback mappings to keep files stable across PowerPoint environments.

## Phase 2 Backlog (Summary)

- Interop matrix across PowerPoint Desktop, Web, and Mac.
- Native chart extensions for newer Office chart schemas.
- Reliability and security hardening (input limits and richer diagnostics).
- Template engine (placeholder binding and conditional/repeat composition).
- DevEx improvements (benchmarks/perf gates and tooling for data-driven deck generation).

## Animation Support

Detailed animation authoring is supported:

- Start mode: `OnClick`, `WithPrevious`, `AfterPrevious`
- Timing: `DurationMs`, `DelayMs`
- Trigger: `TriggerShapeName`
- Text animation: `None`, `AllAtOnce`, `ByParagraph` + paragraph delay + reverse order
- Effect groups: Entrance, Emphasis, Exit, Motion Path

Example:

```csharp
slide.AddAnimation(2, PptxAnimationEffect.Fade, opt =>
{
    opt.Start = PptxAnimationStartMode.OnClick;
    opt.DurationMs = 700;
    opt.TextAnimation = PptxTextAnimationMode.ByParagraph;
    opt.TextParagraphDelayMs = 220;
});

slide.AddAnimation(4, PptxAnimationEffect.GrowShrink, opt =>
{
    opt.Start = PptxAnimationStartMode.WithPrevious;
    opt.DurationMs = 900;
    opt.DelayMs = 200;
});
```

## Quick Example

```csharp
using SIUTeam.PPT;

using var ppt = PptxDocument.Create("demo.pptx");

var slide = ppt.AddSlide()
    .SetSolidBackground(new PptxColor(245, 247, 250))
    .AddTextBox(PptxRect.FromPixels(80, 60, 800, 100), "Hello SIUTeam.PPT", 3200, "Calibri", new PptxColor(20, 20, 20))
    .AddRectangle(PptxRect.FromPixels(80, 180, 300, 180), new PptxColor(0, 112, 192))
    .SetTransition(PptxTransitionType.Fade, 500);

ppt.Save();
```