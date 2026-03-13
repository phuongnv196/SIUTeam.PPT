using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class DocumentEditTests
{
    private const string SamplePngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7Zx0cAAAAASUVORK5CYII=";

    [Fact]
    public void OpenExistingPresentationSupportsSlideListDeleteMoveAndDuplicate()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"ppt-open-edit-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(10, 10, 200, 40), "Slide A");
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(10, 10, 200, 40), "Slide B");
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(10, 10, 200, 40), "Slide C");
                ppt.Save();
            }

            using (var ppt = PptxDocument.Open(filePath))
            {
                Assert.Equal(3, ppt.GetSlideCount());
                Assert.Equal(3, ppt.GetSlides().Count);

                var duplicated = ppt.DuplicateSlide(0);
                Assert.True(duplicated.SetText("TextBox 2", "Slide A Copy"));

                ppt.MoveSlide(1, 3);
                ppt.DeleteSlide(1);
                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slideTexts = document.PresentationPart!
                .Presentation!
                .SlideIdList!
                .Elements<P.SlideId>()
                .Select(x => (SlidePart)document.PresentationPart.GetPartById(x.RelationshipId!))
                .Select(GetSlideText)
                .ToList();

            Assert.Equal(3, slideTexts.Count);
            Assert.Equal("Slide A", slideTexts[0]);
            Assert.Equal("Slide C", slideTexts[1]);
            Assert.Equal("Slide A Copy", slideTexts[2]);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void OpenExistingPresentationCanFindAndEditTextShapePictureAndChart()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"ppt-edit-content-{Guid.NewGuid():N}.pptx");
        var imagePath = IOPath.Combine(IOPath.GetTempPath(), $"ppt-edit-content-{Guid.NewGuid():N}.png");
        var replacementImagePath = IOPath.Combine(IOPath.GetTempPath(), $"ppt-edit-content-replacement-{Guid.NewGuid():N}.png");

        File.WriteAllBytes(imagePath, Convert.FromBase64String(SamplePngBase64));
        File.WriteAllBytes(replacementImagePath, Convert.FromBase64String(SamplePngBase64));

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide()
                    .AddTextBox(PptxRect.FromPixels(10, 10, 200, 40), "Original Text")
                    .AddRectangle(PptxRect.FromPixels(10, 60, 120, 60), new PptxColor(0, 0, 255))
                    .AddImage(PptxRect.FromPixels(10, 140, 80, 80), imagePath, new PptxPictureOptions { AltText = "Original Image" });

                var chartData = PptxChartData.Create(
                    new[] { "A", "B" },
                    new PptxChartSeries("Series 1", new double[] { 1, 2 }));

                slide.AddChart(PptxRect.FromPixels(150, 60, 240, 180), PptxChartType.Line, chartData, "Original Chart");
                ppt.Save();
            }

            using (var ppt = PptxDocument.Open(filePath))
            {
                var slide = ppt.GetSlide(0);
                Assert.Contains("TextBox 2", slide.GetShapeNames());
                Assert.Contains("Rectangle 3", slide.GetShapeNames());
                Assert.Contains("Picture 4", slide.GetPictureNames());
                Assert.Contains("Original Chart 5", slide.GetChartNames());

                Assert.True(slide.SetText("TextBox 2", "Updated Text"));
                Assert.True(slide.SetShapeFillColor("Rectangle 3", new PptxColor(255, 0, 0)));
                Assert.True(slide.SetShapeOutlineColor("Rectangle 3", new PptxColor(0, 0, 0)));
                Assert.True(slide.ReplaceImage("Picture 4", replacementImagePath, new PptxPictureOptions { AltText = "Updated Image", Description = "Updated Image Description" }));
                Assert.True(slide.SetChartTitle("Original Chart 5", "Updated Chart"));
                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var slideXml = slidePart.Slide!;

            Assert.Contains("Updated Text", slideXml.Descendants<Text>().Select(x => x.Text));

            var rectangle = slideXml.Descendants<P.Shape>()
                .Single(x => x.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value == "Rectangle 3");
            Assert.Equal("FF0000", rectangle.ShapeProperties!.GetFirstChild<SolidFill>()!.RgbColorModelHex!.Val!.Value);

            var picture = slideXml.Descendants<P.Picture>()
                .Single(x => x.NonVisualPictureProperties!.NonVisualDrawingProperties!.Name!.Value == "Picture 4");
            Assert.Equal("Updated Image", picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Title!.Value);
            Assert.Equal("Updated Image Description", picture.NonVisualPictureProperties.NonVisualDrawingProperties.Description!.Value);
            Assert.Single(slidePart.ImageParts);

            var chartFrame = slideXml.Descendants<P.GraphicFrame>()
                .Single(x => x.NonVisualGraphicFrameProperties!.NonVisualDrawingProperties!.Name!.Value == "Updated Chart");
            var chartReference = chartFrame.Descendants<ChartReference>().Single();
            var chartPart = (ChartPart)slidePart.GetPartById(chartReference.Id!);
            var chartTitleText = chartPart.ChartSpace!.Descendants<Text>().First().Text;
            Assert.Equal("Updated Chart", chartTitleText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
            if (File.Exists(imagePath)) File.Delete(imagePath);
            if (File.Exists(replacementImagePath)) File.Delete(replacementImagePath);
        }
    }

    private static string GetSlideText(SlidePart slidePart)
    {
        return slidePart.Slide!.Descendants<Text>().First().Text;
    }
}