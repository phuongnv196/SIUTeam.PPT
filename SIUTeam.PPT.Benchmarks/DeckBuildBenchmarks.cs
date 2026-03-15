using BenchmarkDotNet.Attributes;
using SIUTeam.PPT;

namespace SIUTeam.PPT.Benchmarks;

[MemoryDiagnoser]
public class DeckBuildBenchmarks
{
    private const string TinyPngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7+6VQAAAAASUVORK5CYII=";

    private string _workspaceRoot = string.Empty;
    private string _seedDeckPath = string.Empty;
    private byte[] _tinyPng = Array.Empty<byte>();

    [GlobalSetup]
    public void GlobalSetup()
    {
        _workspaceRoot = Path.Combine(Path.GetTempPath(), "SIUTeam.PPT.Benchmarks", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_workspaceRoot);

        _tinyPng = Convert.FromBase64String(TinyPngBase64);
        _seedDeckPath = Path.Combine(_workspaceRoot, "seed-existing.pptx");

        using (var ppt = PptxDocument.Create(_seedDeckPath))
        {
            for (var i = 0; i < 8; i++)
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(48, 48, 640, 80),
                    $"Seed slide {i + 1}");
            }
        }
    }

    [GlobalCleanup]
    public void GlobalCleanup()
    {
        if (Directory.Exists(_workspaceRoot))
        {
            Directory.Delete(_workspaceRoot, recursive: true);
        }
    }

    [Benchmark]
    public long SmallDeck_Create10Slides()
    {
        var path = Path.Combine(_workspaceRoot, $"small-{Guid.NewGuid():N}.pptx");
        return CreateTextDeck(path, slideCount: 10);
    }

    [Benchmark]
    public long MediumDeck_Create50Slides()
    {
        var path = Path.Combine(_workspaceRoot, $"medium-{Guid.NewGuid():N}.pptx");
        return CreateTextDeck(path, slideCount: 50);
    }

    [Benchmark]
    public long LargeDeck_Create200Slides()
    {
        var path = Path.Combine(_workspaceRoot, $"large-{Guid.NewGuid():N}.pptx");
        return CreateTextDeck(path, slideCount: 200);
    }

    private static long CreateTextDeck(string path, int slideCount)
    {
        using (var ppt = PptxDocument.Create(path))
        {
            for (var i = 0; i < slideCount; i++)
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(72, 72, 700, 90),
                    $"Slide {i + 1}: baseline text");
            }
        }

        return new FileInfo(path).Length;
    }

    [Benchmark]
    public long ChartHeavy_Create12Charts()
    {
        var path = Path.Combine(_workspaceRoot, $"chart-heavy-{Guid.NewGuid():N}.pptx");
        var data = BuildChartData(pointCount: 16, seriesCount: 3);

        using (var ppt = PptxDocument.Create(path))
        {
            for (var i = 0; i < 12; i++)
            {
                var slide = ppt.AddSlide();
                slide.AddTextBox(
                    PptxRect.FromPixels(40, 30, 720, 50),
                    $"Chart slide {i + 1}");

                slide.AddChart(
                    PptxRect.FromPixels(60, 100, 620, 320),
                    PptxChartType.Line,
                    data,
                    $"Series set {i + 1}",
                    new PptxChartOptions
                    {
                        RenderStrategy = PptxChartRenderStrategy.Auto,
                        EmbedWorkbookData = true,
                        ShowLegend = true,
                        ShowDataLabels = false,
                    });
            }
        }

        return new FileInfo(path).Length;
    }

    [Benchmark]
    public long ImageHeavy_Create40Images()
    {
        var path = Path.Combine(_workspaceRoot, $"image-heavy-{Guid.NewGuid():N}.pptx");

        using (var ppt = PptxDocument.Create(path))
        {
            for (var i = 0; i < 10; i++)
            {
                var slide = ppt.AddSlide();
                for (var j = 0; j < 4; j++)
                {
                    var x = 60 + (j * 160);
                    slide.AddImage(
                        PptxRect.FromPixels(x, 100, 120, 120),
                        _tinyPng,
                        ".png");
                }
            }
        }

        return new FileInfo(path).Length;
    }

    [Benchmark]
    public int EditExisting_OpenAndAppend()
    {
        var path = Path.Combine(_workspaceRoot, $"edit-existing-{Guid.NewGuid():N}.pptx");
        File.Copy(_seedDeckPath, path, overwrite: true);

        using (var ppt = PptxDocument.Open(path))
        {
            for (var i = 0; i < 4; i++)
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(64, 64, 680, 80),
                    $"Appended slide {i + 1}");
            }

            return ppt.GetSlideCount();
        }
    }

    [Benchmark]
    public long SmartArt_Process100Nodes()
    {
        var path = Path.Combine(_workspaceRoot, $"smartart-process-100-{Guid.NewGuid():N}.pptx");
        var items = Enumerable.Range(1, 100).Select(i => $"Step {i}").ToArray();

        using (var ppt = PptxDocument.Create(path))
        {
            var slide = ppt.AddSlide();
            slide.AddSmartArtFromCollection(
                items,
                textSelector: x => x,
                layoutType: PptxSmartArtLayoutType.Process,
                options: new PptxSmartArtOptions
                {
                    Bounds = PptxRect.FromPixels(40, 90, 1180, 240),
                    NodeGapEmu = 0,
                    ShowConnectors = true,
                    StylePreset = PptxSmartArtStylePreset.Professional,
                });
        }

        return new FileInfo(path).Length;
    }

    [Benchmark]
    public long SmartArt_Hierarchy50Nodes()
    {
        var path = Path.Combine(_workspaceRoot, $"smartart-hierarchy-50-{Guid.NewGuid():N}.pptx");
        var nodes = BuildHierarchyNodes(50);

        using (var ppt = PptxDocument.Create(path))
        {
            var slide = ppt.AddSlide();
            slide.AddOrgChartSmartArtFromParentChild(
                nodes,
                idSelector: x => x.Id,
                parentIdSelector: x => x.ParentId,
                textSelector: x => x.Label,
                options: new PptxSmartArtOptions
                {
                    Bounds = PptxRect.FromPixels(40, 70, 1180, 560),
                    ShowConnectors = true,
                    StylePreset = PptxSmartArtStylePreset.Natural,
                });
        }

        return new FileInfo(path).Length;
    }

    [Benchmark]
    public long NativeSmartArt_Process100Nodes()
    {
        var path = Path.Combine(_workspaceRoot, $"native-smartart-process-100-{Guid.NewGuid():N}.pptx");
        var items = Enumerable.Range(1, 100).Select(i => $"Step {i}").ToArray();

        using (var ppt = PptxDocument.Create(path))
        {
            var slide = ppt.AddSlide();
            slide.AddNativeSmartArt(
                items,
                PptxSmartArtLayoutType.Process,
                new PptxNativeSmartArtOptions
                {
                    Bounds = PptxRect.FromPixels(40, 90, 1180, 240),
                    StylePreset = PptxSmartArtStylePreset.Professional,
                });
        }

        return new FileInfo(path).Length;
    }

    [Benchmark]
    public long NativeSmartArt_Hierarchy50Nodes()
    {
        var path = Path.Combine(_workspaceRoot, $"native-smartart-hierarchy-50-{Guid.NewGuid():N}.pptx");
        var nodes = BuildHierarchyNodes(50);

        using (var ppt = PptxDocument.Create(path))
        {
            var slide = ppt.AddSlide();
            slide.AddNativeOrgChartSmartArtFromParentChild(
                nodes,
                idSelector: x => x.Id,
                parentIdSelector: x => x.ParentId,
                textSelector: x => x.Label,
                options: new PptxNativeSmartArtOptions
                {
                    Bounds = PptxRect.FromPixels(40, 70, 1180, 560),
                    StylePreset = PptxSmartArtStylePreset.Natural,
                });
        }

        return new FileInfo(path).Length;
    }

    private static IReadOnlyList<HierarchyNode> BuildHierarchyNodes(int count)
    {
        var nodes = new List<HierarchyNode>(count);
        for (var i = 0; i < count; i++)
        {
            var id = $"n{i + 1}";
            var parentId = i == 0 ? null : $"n{((i - 1) / 2) + 1}";
            nodes.Add(new HierarchyNode(id, parentId, $"Role {i + 1}"));
        }

        return nodes;
    }

    private sealed record HierarchyNode(string Id, string? ParentId, string Label);

    private static PptxChartData BuildChartData(int pointCount, int seriesCount)
    {
        var categories = Enumerable.Range(1, pointCount)
            .Select(i => $"P{i}")
            .ToArray();

        var series = Enumerable.Range(1, seriesCount)
            .Select(seriesIndex => new PptxChartSeries(
                $"S{seriesIndex}",
                Enumerable.Range(1, pointCount)
                    .Select(pointIndex => (double)(pointIndex * (seriesIndex + 1)))
                    .ToArray()))
            .ToArray();

        return PptxChartData.Create(categories, series);
    }
}
