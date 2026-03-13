using System.Text;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;

namespace SIUTeam.PPT.Tests;

public class ChartNativeExtensionSnapshotTests
{
    private static readonly PptxChartType[] ChartExTypes =
    [
        PptxChartType.Map,
        PptxChartType.Treemap,
        PptxChartType.Sunburst,
        PptxChartType.Histogram,
        PptxChartType.BoxWhisker,
        PptxChartType.Waterfall,
        PptxChartType.Funnel,
    ];

    [Fact]
    public void NativeChartExGroup_HasStableSnapshotAndValidPackage()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("chart-native-group");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                foreach (var chartType in ChartExTypes)
                {
                    ppt.AddSlide().AddChart(
                        PptxRect.FromPixels(80, 80, 800, 450),
                        chartType,
                        BuildDataFor(chartType),
                        chartTitle: chartType.ToString(),
                        options: new PptxChartOptions
                        {
                            RenderStrategy = PptxChartRenderStrategy.NativePreferred,
                            EmbedWorkbookData = true,
                            ShowDataLabels = true,
                            ShowMarkers = true,
                        });
                }

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var chartParts = document.PresentationPart!.SlideParts
                .SelectMany(x => x.ChartParts)
                .ToArray();

            Assert.Equal(ChartExTypes.Length, chartParts.Length);

            var snapshot = BuildSnapshot(chartParts);
            var baselinePath = Path.Combine(OpenXmlTestHelper.GetTestsProjectRoot(), "Baselines", "chart.native-extensions.snapshot.txt");
            var expected = File.ReadAllText(baselinePath).Trim();
            Assert.Equal(expected, snapshot.Trim());
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    private static string BuildSnapshot(IReadOnlyList<ChartPart> chartParts)
    {
        var builder = new StringBuilder();
        for (var i = 0; i < chartParts.Count; i++)
        {
            var chartPart = chartParts[i];
            var chart = chartPart.ChartSpace?.GetFirstChild<Chart>();
            var plotArea = chart?.PlotArea;
            var chartNodeName = plotArea?.ChildElements
                .Select(x => x.LocalName)
                .FirstOrDefault(x => x.EndsWith("Chart", StringComparison.Ordinal));

            var formulas = chartPart.ChartSpace?
                .Descendants<Formula>()
                .Select(x => x.Text)
                .Where(x => !string.IsNullOrWhiteSpace(x) && x!.Contains("'Chart Data'!", StringComparison.Ordinal))
                .ToList() ?? [];

            builder.AppendLine(
                $"{ChartExTypes[i]}|{chartNodeName}|Embedded={(chartPart.EmbeddedPackagePart is not null)}|ExternalData={(chartPart.ChartSpace?.GetFirstChild<ExternalData>() is not null)}|FormulaCount={formulas.Count}");
        }

        return builder.ToString();
    }

    private static PptxChartData BuildDataFor(PptxChartType chartType)
    {
        var categories = new[] { "A", "B", "C", "D", "E" };

        return chartType switch
        {
            PptxChartType.BoxWhisker => PptxChartData.Create(
                categories,
                new PptxChartSeries("Low", new[] { 4.0, 5.0, 3.0, 6.0, 4.0 }),
                new PptxChartSeries("Q1", new[] { 6.0, 7.0, 5.0, 8.0, 6.0 }),
                new PptxChartSeries("Median", new[] { 8.0, 9.0, 7.0, 10.0, 8.0 }),
                new PptxChartSeries("Q3", new[] { 10.0, 11.0, 9.0, 12.0, 10.0 }),
                new PptxChartSeries("High", new[] { 12.0, 13.0, 11.0, 14.0, 12.0 })),
            PptxChartType.Histogram => PptxChartData.Create(
                categories,
                new PptxChartSeries("Distribution", new[] { 1.0, 2.1, 2.9, 3.2, 3.9, 4.0, 4.7, 5.1, 5.8, 6.0 })),
            _ => PptxChartData.Create(
                categories,
                new PptxChartSeries("Series 1", new[] { 10.0, 7.0, 12.0, 9.0, 5.0 }))
        };
    }
}
