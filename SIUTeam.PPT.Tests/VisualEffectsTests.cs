using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using SIUTeam.PPT;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using IOPath = System.IO.Path;

namespace SIUTeam.PPT.Tests;

public class VisualEffectsTests
{
    [Fact]
    public void ShapeTextBoxAndPictureSupportMaxVisualEffects()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"visual-effects-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();

                slide.AddTextBox(
                    PptxRect.FromPixels(40, 40, 420, 120),
                    new[]
                    {
                        new PptxParagraph
                        {
                            Runs = new[]
                            {
                                new PptxTextRun("A") { Color = PptxColor.Red },
                                new PptxTextRun("b") { Bold = true, Color = PptxColor.Black },
                                new PptxTextRun("c") { Italic = true, Color = new PptxColor(128, 0, 128) },
                                new PptxTextRun("d") { Underline = true, Color = PptxColor.Black }
                            }
                        }
                    },
                    effects: PptxVisualEffectsOptions.Max,
                    name: "Fx Text");

                slide.AddShape(
                    PptxRect.FromPixels(40, 190, 240, 120),
                    PptxShapeType.RoundRectangle,
                    fillColor: new PptxColor(40, 110, 200),
                    lineColor: PptxColor.White,
                    text: "Shape FX",
                    effects: PptxVisualEffectsOptions.Max);

                var png = Convert.FromBase64String(
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO3ZxJ8AAAAASUVORK5CYII=");

                slide.AddImage(
                    PptxRect.FromPixels(320, 190, 140, 120),
                    png,
                    ".png",
                    new PptxPictureOptions
                    {
                        Effects = PptxVisualEffectsOptions.Max,
                        AltText = "FX image"
                    });

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var slideXml = slidePart.Slide!;

            var textShape = slideXml.Descendants<P.Shape>()
                .Single(s => s.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value == "Fx Text");
            var textProps = textShape.ShapeProperties!;

            var textEffects = textProps.GetFirstChild<A.EffectList>();
            Assert.NotNull(textEffects);
            Assert.NotNull(textEffects!.GetFirstChild<A.OuterShadow>());
            Assert.NotNull(textEffects.GetFirstChild<A.Reflection>());
            Assert.NotNull(textEffects.GetFirstChild<A.SoftEdge>());
            Assert.Contains(textProps.ChildElements, e => e.LocalName == "scene3d");
            Assert.Contains(textProps.ChildElements, e => e.LocalName == "sp3d");

            var picture = slideXml.Descendants<P.Picture>().Single();
            var pictureProps = picture.ShapeProperties!;
            var pictureEffects = pictureProps.GetFirstChild<A.EffectList>();
            Assert.NotNull(pictureEffects);
            Assert.NotNull(pictureEffects!.GetFirstChild<A.OuterShadow>());
            Assert.NotNull(pictureEffects.GetFirstChild<A.Reflection>());
            Assert.NotNull(pictureEffects.GetFirstChild<A.SoftEdge>());
            Assert.Contains(pictureProps.ChildElements, e => e.LocalName == "scene3d");
            Assert.Contains(pictureProps.ChildElements, e => e.LocalName == "sp3d");

            var validator = new OpenXmlValidator();
            Assert.Empty(validator.Validate(document));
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
