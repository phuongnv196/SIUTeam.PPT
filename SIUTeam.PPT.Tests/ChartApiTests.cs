using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;

namespace SIUTeam.PPT.Tests;

public class ChartApiTests
{
    [Theory]
    [InlineData(PptxChartType.Map)]
    [InlineData(PptxChartType.Treemap)]
    [InlineData(PptxChartType.Sunburst)]
    [InlineData(PptxChartType.Histogram)]
    [InlineData(PptxChartType.BoxWhisker)]
    [InlineData(PptxChartType.Waterfall)]
    [InlineData(PptxChartType.Funnel)]
    public void AddChartSupportsPriority3Families(PptxChartType chartType)
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"chart-family-{chartType}-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    chartType,
                    BuildDataFor(chartType),
                    chartTitle: chartType.ToString(),
                    options: new PptxChartOptions
                    {
                        ShowDataLabels = true,
                        ShowMarkers = true,
                        CategoryAxisTitle = "Category",
                        ValueAxisTitle = "Value"
                    });
                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var validator = new OpenXmlValidator();
            var errors = validator.Validate(document).ToList();
            Assert.Empty(errors);

            var chartParts = document.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).ToList();
            Assert.Single(chartParts);
            Assert.NotNull(chartParts[0].ChartSpace?.GetFirstChild<Chart>());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void StockChartUsesNativeStockChartElementWithHlocSeries()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"stock-chart-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.Stock,
                    BuildDataFor(PptxChartType.Stock),
                    chartTitle: "Stock",
                    options: new PptxChartOptions { ShowMarkers = true, ShowDataLabels = true });
                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var chartPart = document.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();
            var stockChart = chartPart.ChartSpace!.Descendants<StockChart>().Single();
            var seriesCount = stockChart.Elements<LineChartSeries>().Count();

            Assert.Equal(4, seriesCount);
            Assert.NotNull(stockChart.GetFirstChild<HighLowLines>());
            Assert.NotNull(stockChart.GetFirstChild<UpDownBars>());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ComboChartSupportsLegendDataLabelsMarkerAndSecondaryAxis()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"combo-chart-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var data = PptxChartData.Create(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    new PptxChartSeries("Revenue", new[] { 120.0, 145.0, 132.0, 160.0 }),
                    new PptxChartSeries("Growth", new[] { 8.0, 12.0, 7.0, 15.0 }));

                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.ComboColumnLine,
                    data,
                    chartTitle: "Combo",
                    options: new PptxChartOptions
                    {
                        ShowLegend = true,
                        ShowDataLabels = true,
                        ShowMarkers = true,
                        EnableSecondaryAxis = true,
                        CategoryAxisTitle = "Quarter",
                        ValueAxisTitle = "Revenue",
                        SecondaryValueAxisTitle = "Growth %"
                    });

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var chartPart = document.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();
            var chart = chartPart.ChartSpace!.GetFirstChild<Chart>()!;

            Assert.NotNull(chart.GetFirstChild<Legend>());
            Assert.NotNull(chartPart.ChartSpace.Descendants<DataLabels>().FirstOrDefault());
            Assert.True(chartPart.ChartSpace.Descendants<ValueAxis>().Count() >= 2);
            Assert.NotNull(chartPart.ChartSpace.Descendants<Marker>().FirstOrDefault());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    private static PptxChartData BuildDataFor(PptxChartType chartType)
    {
        var categories = new[] { "A", "B", "C", "D", "E" };

        return chartType switch
        {
            PptxChartType.Stock => PptxChartData.Create(
                categories,
                new PptxChartSeries("High", new[] { 19.0, 21.0, 18.5, 23.0, 22.0 }),
                new PptxChartSeries("Low", new[] { 14.0, 16.0, 13.2, 17.0, 16.5 }),
                new PptxChartSeries("Close", new[] { 16.0, 19.0, 15.0, 20.0, 18.4 }),
                new PptxChartSeries("Open", new[] { 15.0, 18.0, 14.0, 19.0, 17.6 })),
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
