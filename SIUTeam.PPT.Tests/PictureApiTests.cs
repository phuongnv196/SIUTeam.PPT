using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class PictureApiTests
{
    private const string SamplePngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7Zx0cAAAAASUVORK5CYII=";

    [Fact]
    public void AddImageSerializesPictureOptions()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"picture-options-{Guid.NewGuid():N}.pptx");
        var imagePath = IOPath.Combine(IOPath.GetTempPath(), $"picture-options-{Guid.NewGuid():N}.png");
        File.WriteAllBytes(imagePath, Convert.FromBase64String(SamplePngBase64));

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddImage(
                    PptxRect.FromPixels(10, 10, 100, 100),
                    imagePath,
                    new PptxPictureOptions
                    {
                        RotationDegrees = 15,
                        HorizontalFlip = true,
                        VerticalFlip = true,
                        CropLeft = 1000,
                        CropTop = 2000,
                        CropRight = 3000,
                        CropBottom = 4000,
                        TransparencyPercent = 25000,
                        BrightnessOffset = 10,
                        ContrastOffset = 20,
                        GrayscalePercent = 100000,
                        EnableShadow = true,
                        EnableReflection = true,
                        AltText = "Alt sample",
                        Description = "Description sample"
                    });

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var picture = slidePart.Slide!.Descendants<P.Picture>().Single();

            Assert.Equal("Alt sample", picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Title!.Value);
            Assert.Equal("Description sample", picture.NonVisualPictureProperties.NonVisualDrawingProperties.Description!.Value);

            var transform = picture.ShapeProperties!.Transform2D!;
            Assert.Equal(15 * 60000, transform.Rotation!.Value);
            Assert.True(transform.HorizontalFlip!.Value);
            Assert.True(transform.VerticalFlip!.Value);

            var blipFill = picture.BlipFill!;
            Assert.NotNull(blipFill.SourceRectangle);
            Assert.Equal(1000, blipFill.SourceRectangle!.Left!.Value);
            Assert.Equal(2000, blipFill.SourceRectangle.Top!.Value);
            Assert.Equal(3000, blipFill.SourceRectangle.Right!.Value);
            Assert.Equal(4000, blipFill.SourceRectangle.Bottom!.Value);

            var blip = blipFill.Blip!;
            Assert.NotNull(blip.GetFirstChild<AlphaModulationFixed>());
            Assert.NotNull(blip.GetFirstChild<LuminanceEffect>());
            Assert.NotNull(blip.GetFirstChild<Grayscale>());

            var effectList = picture.ShapeProperties.GetFirstChild<EffectList>();
            Assert.NotNull(effectList);
            Assert.NotNull(effectList!.GetFirstChild<OuterShadow>());
            Assert.NotNull(effectList.GetFirstChild<Reflection>());
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
            if (File.Exists(imagePath)) File.Delete(imagePath);
        }
    }

    [Fact]
    public void AddImageSupportsPathBase64ByteArrayAndStream()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"picture-inputs-{Guid.NewGuid():N}.pptx");
        var imageBytes = Convert.FromBase64String(SamplePngBase64);
        var imagePath = IOPath.Combine(IOPath.GetTempPath(), $"picture-inputs-{Guid.NewGuid():N}.png");
        File.WriteAllBytes(imagePath, imageBytes);

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddImage(PptxRect.FromPixels(10, 10, 50, 50), imagePath);
                ppt.AddSlide().AddImageFromBase64(PptxRect.FromPixels(10, 10, 50, 50), $"data:image/png;base64,{Convert.ToBase64String(imageBytes)}");
                ppt.AddSlide().AddImage(PptxRect.FromPixels(10, 10, 50, 50), imageBytes, ".png");

                using var stream = new MemoryStream(imageBytes, writable: false);
                ppt.AddSlide().AddImage(PptxRect.FromPixels(10, 10, 50, 50), stream, ".png");
                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var pictureCount = document.PresentationPart!.SlideParts.Sum(x => x.Slide!.Descendants<P.Picture>().Count());
            Assert.Equal(4, pictureCount);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
            if (File.Exists(imagePath)) File.Delete(imagePath);
        }
    }

    [Theory]
    [InlineData(".png", PptxPictureRenderSupportLevel.NativeLikely)]
    [InlineData(".svg", PptxPictureRenderSupportLevel.CodecDependent)]
    [InlineData(".heic", PptxPictureRenderSupportLevel.CodecDependent)]
    [InlineData(".webp", PptxPictureRenderSupportLevel.CodecDependent)]
    [InlineData(".ico", PptxPictureRenderSupportLevel.FallbackRecommended)]
    public void PictureFormatSupportCatalogReturnsExpectedSupport(string extension, PptxPictureRenderSupportLevel expected)
    {
        var support = PptxPictureFormatSupportCatalog.Evaluate(extension);
        Assert.Equal(expected, support.SupportLevel);
        Assert.False(string.IsNullOrWhiteSpace(support.Notes));
    }
}