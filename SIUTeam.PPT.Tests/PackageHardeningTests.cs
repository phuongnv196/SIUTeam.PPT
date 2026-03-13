using System.Xml.Linq;
using SIUTeam.PPT;
using Xunit;

namespace SIUTeam.PPT.Tests;

public class PackageHardeningTests
{
    [Fact]
    public void Open_RejectsMalformedSlidePart()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("malformed-slide-part");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(30, 30, 140, 40), "seed");
                ppt.Save();
            }

            OpenXmlTestHelper.ReplacePackageEntryText(
                filePath,
                "ppt/slides/slide1.xml",
                "<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"");

            var exception = Assert.Throws<PptxOperationException>(() => PptxDocument.Open(filePath, false));
            Assert.Equal("Open", exception.Operation);
            Assert.Equal("OPENXML_PART_MALFORMED", exception.DetailCode);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void Open_RejectsDuplicateSlideRelationshipIds()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("duplicate-slide-rel");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(30, 30, 140, 40), "one");
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(30, 30, 140, 40), "two");
                ppt.Save();
            }

            OpenXmlTestHelper.UpdatePackageEntryXml(filePath, "ppt/presentation.xml", document =>
            {
                XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
                XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var slideIds = document.Descendants(p + "sldId").ToList();
                var firstRelationshipId = slideIds[0].Attribute(r + "id")!.Value;
                slideIds[1].SetAttributeValue(r + "id", firstRelationshipId);
            });

            var exception = Assert.Throws<PptxOperationException>(() => PptxDocument.Open(filePath, false));
            Assert.Equal("PRESENTATION_DUPLICATE_SLIDE_RELATIONSHIP_ID", exception.DetailCode);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void Open_RejectsMissingSlideRelationshipId()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("missing-slide-rel");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(30, 30, 140, 40), "one");
                ppt.Save();
            }

            OpenXmlTestHelper.UpdatePackageEntryXml(filePath, "ppt/presentation.xml", document =>
            {
                XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
                XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var slideId = document.Descendants(p + "sldId").Single();
                slideId.Attribute(r + "id")!.Remove();
            });

            var exception = Assert.Throws<PptxOperationException>(() => PptxDocument.Open(filePath, false));
            Assert.Equal("PRESENTATION_SLIDE_RELATIONSHIP_ID_MISSING", exception.DetailCode);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void Open_RejectsInvalidChartPartRelationshipId()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("invalid-chart-rel");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddChart(
                    PptxRect.FromPixels(80, 80, 800, 450),
                    PptxChartType.ClusteredColumn,
                    PptxChartData.Create(
                        new[] { "Q1", "Q2", "Q3", "Q4" },
                        new PptxChartSeries("Revenue", new[] { 10.0, 12.0, 9.0, 14.0 })),
                    chartTitle: "Chart");
                ppt.Save();
            }

            OpenXmlTestHelper.UpdatePackageEntryXml(filePath, "ppt/slides/slide1.xml", document =>
            {
                XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
                XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var chartRef = document.Descendants(c + "chart").Single();
                chartRef.SetAttributeValue(r + "id", "rId404");
            });

            var exception = Assert.Throws<PptxOperationException>(() => PptxDocument.Open(filePath, false));
            Assert.Equal("SLIDE_CHART_PART_ID_INVALID", exception.DetailCode);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }
}
