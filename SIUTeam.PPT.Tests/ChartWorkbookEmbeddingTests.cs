using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using SIUTeam.PPT;
using Xunit;

namespace SIUTeam.PPT.Tests;

public class ChartWorkbookEmbeddingTests
{
    private static readonly PptxChartData SampleData = PptxChartData.Create(
        new[] { "Q1", "Q2", "Q3", "Q4" },
        new PptxChartSeries("Revenue", new[] { 10.0, 12.0, 9.0, 14.0 }),
        new PptxChartSeries("Cost",    new[] { 6.0,  7.0,  5.5, 8.0  }));

    [Fact]
    public void EmbedWorkbookData_True_AddsExtendedPartToChartPart()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("chart-wb-ext-part");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.ClusteredColumn,
                    SampleData,
                    chartTitle: null,
                    options: new PptxChartOptions { EmbedWorkbookData = true });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var chartPart = doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();

            var embeddedPart = chartPart.EmbeddedPackagePart;
            Assert.NotNull(embeddedPart);
            Assert.Equal(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                embeddedPart!.ContentType);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void EmbedWorkbookData_True_ChartSpaceHasExternalDataElement()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("chart-wb-extdata");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.Line,
                    SampleData,
                    chartTitle: null,
                    options: new PptxChartOptions { EmbedWorkbookData = true });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var chartPart = doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();
            var externalData = chartPart.ChartSpace?.GetFirstChild<ExternalData>();

            Assert.NotNull(externalData);
            Assert.False(string.IsNullOrEmpty(externalData.Id));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void EmbedWorkbookData_False_NoExtendedPartAdded()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("chart-wb-noembed");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.ClusteredColumn,
                    SampleData,
                    chartTitle: null,
                    options: new PptxChartOptions { EmbedWorkbookData = false });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var chartPart = doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();

            Assert.Null(chartPart.EmbeddedPackagePart);
            Assert.Null(chartPart.ChartSpace?.GetFirstChild<ExternalData>());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void EmbedWorkbookData_EmbeddedXlsx_ContainsCategoriesAndSeriesData()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("chart-wb-contents");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.ClusteredColumn,
                    SampleData,
                    chartTitle: null,
                    options: new PptxChartOptions { EmbedWorkbookData = true });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var chartPart = doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();
            var extPart = chartPart.EmbeddedPackagePart;
            Assert.NotNull(extPart);

            using var wb = SpreadsheetDocument.Open(extPart!.GetStream(), false);
            var workbookPart = wb.WorkbookPart;
            Assert.NotNull(workbookPart);

            var worksheet = workbookPart!.WorksheetParts.Single().Worksheet;
            Assert.NotNull(worksheet);

            var cells = worksheet!.Descendants<Cell>().ToList();

            // Header row should contain category names.
            var cellValues = cells
                .Where(c => c.DataType?.Value == CellValues.InlineString)
                    .Select(c => c.InlineString is null ? string.Empty : c.InlineString.Text?.Text ?? string.Empty)
                .ToList();

            Assert.Contains("Q1", cellValues);
            Assert.Contains("Q4", cellValues);
            Assert.Contains("Revenue", cellValues);
            Assert.Contains("Cost", cellValues);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void EmbedWorkbookData_True_BindsChartReferencesToWorksheetRanges()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("chart-wb-formulas");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.Map,
                    SampleData,
                    chartTitle: null,
                    options: new PptxChartOptions
                    {
                        RenderStrategy = PptxChartRenderStrategy.NativePreferred,
                        EmbedWorkbookData = true,
                    });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var chartPart = doc.PresentationPart!.SlideParts.SelectMany(x => x.ChartParts).Single();

            var formulas = chartPart.ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>()
                .Select(x => x.Text)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            Assert.Contains(formulas, x => x!.Contains("'Chart Data'!$B$1:$E$1", StringComparison.Ordinal));
            Assert.Contains(formulas, x => x!.Contains("'Chart Data'!$B$2:$E$2", StringComparison.Ordinal));

            var errors = new OpenXmlValidator().Validate(doc).ToList();
            Assert.Empty(errors);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }
}
