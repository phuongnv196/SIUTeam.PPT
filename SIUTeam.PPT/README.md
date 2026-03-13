# SIUTeam.PPT

Thu vien .NET su dung Microsoft DocumentFormat.OpenXml de tao/chinh sua file PowerPoint (PPTX).

## Trang thai hien tai

- V1 roadmap da hoan tat (Uu tien 1 -> 8).
- Thu vien da bao phu tao moi, edit file co san, chart, shape, animation, text/table, theme/layout/master.
- Test suite hien co da co golden file regression va package validation.

## Da co san trong v1

- Tao presentation moi.
- Mo va edit file PPTX co san (`Open`, doc danh sach slide, xoa/move/duplicate, sua noi dung).
- Tao slide theo layout mac dinh hoac layout tuy chinh.
- Them text box va rich text (run style, bullet/numbering, alignment, spacing, autofit, vertical text).
- Them shape, line/connector, action button, equation shape.
- Them image tu path/base64/byte[]/stream, ho tro crop/rotate/flip/transparency va metadata.
- Them table (style, border/fill, merge/split, rich text tung o).
- Them chart voi API thong nhat `AddChart(...)` va chart options (legend/label/axis/marker/secondary axis).
- Dat background solid color.
- Dat gradient background va image background.
- Dat transition co ban (none, fade, push, wipe).
- Them animation cho object voi Start/Duration/Delay/Trigger, text animation, repeat/rewind/auto-reverse, update/remove/reorder.
- Them theme/layout/master APIs (`ApplyTheme`, `AddSlideLayout`, `CreateFromTemplate`).

## Test va on dinh

- OpenXml package validation cho cac scenario chinh.
- Golden-file snapshot regression cho slide/chart/image/animation.
- Example deck sinh ra va validate 0 loi.

## Chart type support

Da co API cho tat ca nhom chart type duoi day:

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

Ghi chu quan trong:

- Cac chart Office moi (Map, Treemap, Sunburst, Histogram, BoxWhisker, Waterfall, Funnel) hien duoc map ve chart fallback an toan de dam bao file mo on dinh tren PowerPoint.

## Backlog Phase 2 (tom tat)

- Interop matrix: test toi thieu cho PowerPoint Desktop, PowerPoint Web, PowerPoint Mac.
- Chart native extensions: thay fallback chart Office moi bang extension schema phu hop.
- Reliability/Security: hardening input, gioi han payload, loi co context de debug.
- Template engine: binding placeholders + dieu kien lap/ghep noi dung.
- DevEx: benchmark/perf gates va tooling ho tro tao deck tu data.

## Animation support

Da ho tro API animation chi tiet cho object:

- Start mode: `OnClick`, `WithPrevious`, `AfterPrevious`
- Timing: `DurationMs`, `DelayMs`
- Trigger: `TriggerShapeName` (click vao shape khac de kich hoat)
- Text Animation: `None`, `AllAtOnce`, `ByParagraph` + `TextParagraphDelayMs` + `TextReverseOrder`
- Effect groups: Entrance, Emphasis, Exit, Motion Path

Vi du:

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

## Vi du nhanh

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