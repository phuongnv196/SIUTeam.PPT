using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using SIUTeam.PPT;
using Xunit;

namespace SIUTeam.PPT.Tests;

public class ChartRenderStrategyTests
{
    // ── NativePreferred on natively-supported types ───────────────────────────

    [Theory]
    [InlineData(PptxChartType.ClusteredColumn)]
    [InlineData(PptxChartType.Line)]
    [InlineData(PptxChartType.Pie)]
    [InlineData(PptxChartType.Radar)]
    [InlineData(PptxChartType.Scatter)]
    public void NativePreferred_NativeType_BuildsAndValidates(PptxChartType chartType)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"rs-native-{chartType}");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 400),
                    chartType,
                    SampleData(chartType),
                    chartTitle: null,
                    options: new PptxChartOptions { RenderStrategy = PptxChartRenderStrategy.NativePreferred });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var errors = new OpenXmlValidator().Validate(doc).ToList();
            Assert.Empty(errors);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── NativePreferred now supports chartEx-priority families ───────────────

    [Theory]
    [InlineData(PptxChartType.Map)]
    [InlineData(PptxChartType.Treemap)]
    [InlineData(PptxChartType.Sunburst)]
    [InlineData(PptxChartType.Histogram)]
    [InlineData(PptxChartType.BoxWhisker)]
    [InlineData(PptxChartType.Waterfall)]
    [InlineData(PptxChartType.Funnel)]
    public void NativePreferred_ChartExType_BuildsAndValidates(PptxChartType chartType)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"rs-native-chartex-{chartType}");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 400),
                    chartType,
                    SampleData(chartType),
                    chartTitle: null,
                    options: new PptxChartOptions
                    {
                        RenderStrategy = PptxChartRenderStrategy.NativePreferred,
                        EmbedWorkbookData = true,
                    });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var errors = new OpenXmlValidator().Validate(doc).ToList();
            Assert.Empty(errors);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── FallbackOnly succeeds for approximated types ─────────────────────────

    [Theory]
    [InlineData(PptxChartType.Map)]
    [InlineData(PptxChartType.Treemap)]
    [InlineData(PptxChartType.Waterfall)]
    [InlineData(PptxChartType.Funnel)]
    public void FallbackOnly_ApproximatedType_BuildsSuccessfully(PptxChartType chartType)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"rs-fallback-{chartType}");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 400),
                    chartType,
                    SampleData(chartType),
                    chartTitle: null,
                    options: new PptxChartOptions { RenderStrategy = PptxChartRenderStrategy.FallbackOnly });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            Assert.True(doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Any());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── Auto strategy allows all types ───────────────────────────────────────

    [Theory]
    [InlineData(PptxChartType.ClusteredColumn)]
    [InlineData(PptxChartType.Map)]
    [InlineData(PptxChartType.Sunburst)]
    public void AutoStrategy_AllowsAnyChartType(PptxChartType chartType)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"rs-auto-{chartType}");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 400),
                    chartType,
                    SampleData(chartType),
                    chartTitle: null,
                    options: new PptxChartOptions { RenderStrategy = PptxChartRenderStrategy.Auto });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            Assert.True(doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Any());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── Test data helpers ─────────────────────────────────────────────────────

    private static readonly string[] DefaultCategories = ["A", "B", "C", "D", "E"];

    private static PptxChartData SampleData(PptxChartType t) => t switch
    {
        PptxChartType.Scatter =>
            PptxChartData.Create(
                [],
                new PptxChartSeries("S1", [1.0, 2.0, 3.0], [10.0, 20.0, 30.0])),

        PptxChartType.Histogram =>
            PptxChartData.Create(
                [],
                new PptxChartSeries("Dist", [1.0, 2.1, 2.9, 3.5, 4.0, 4.7, 5.1, 5.8])),

        PptxChartType.BoxWhisker =>
            PptxChartData.Create(
                DefaultCategories,
                new PptxChartSeries("Low",    [4.0, 5.0, 3.0, 6.0, 4.0]),
                new PptxChartSeries("Q1",     [6.0, 7.0, 5.0, 8.0, 6.0]),
                new PptxChartSeries("Median", [8.0, 9.0, 7.0, 10.0, 8.0]),
                new PptxChartSeries("Q3",     [10.0, 11.0, 9.0, 12.0, 10.0]),
                new PptxChartSeries("High",   [12.0, 13.0, 11.0, 14.0, 12.0])),

        PptxChartType.Stock =>
            PptxChartData.Create(
                DefaultCategories,
                new PptxChartSeries("High",  [19.0, 21.0, 18.5, 23.0, 22.0]),
                new PptxChartSeries("Low",   [14.0, 16.0, 13.2, 17.0, 16.5]),
                new PptxChartSeries("Close", [16.0, 19.0, 15.0, 20.0, 18.4]),
                new PptxChartSeries("Open",  [15.0, 18.0, 14.0, 19.0, 17.6])),

        PptxChartType.ComboColumnLine =>
            PptxChartData.Create(
                DefaultCategories,
                new PptxChartSeries("Col",  [10.0, 12.0, 9.0, 14.0, 11.0]),
                new PptxChartSeries("Line", [5.0,  6.0,  4.5, 7.0,  5.5])),

        _ =>
            PptxChartData.Create(
                DefaultCategories,
                new PptxChartSeries("Series1", [10.0, 7.0, 12.0, 9.0, 5.0]))
    };
}
