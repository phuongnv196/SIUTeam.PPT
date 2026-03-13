using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class ThemeLayoutMasterTests
{
    private const string SamplePngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7Zx0cAAAAASUVORK5CYII=";

    [Fact]
    public void ApplyThemeAddLayoutAndAdvancedBackgroundsValidate()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("theme-layout");
        var imagePath = OpenXmlTestHelper.CreateTempPath("theme-layout-bg", ".png");
        File.WriteAllBytes(imagePath, Convert.FromBase64String(SamplePngBase64));

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.ApplyTheme(new PptxThemeOptions
                {
                    Name = "SIU Theme",
                    MajorLatinFont = "Aptos Display",
                    MinorLatinFont = "Georgia",
                    Accent1 = new PptxColor(12, 98, 180),
                    Accent2 = new PptxColor(220, 94, 32)
                });

                ppt.AddSlideLayout(new PptxSlideLayoutOptions
                {
                    Name = "Dashboard",
                    Kind = PptxSlideLayoutKind.TitleAndContent,
                    Placeholders = new[]
                    {
                        new PptxPlaceholderDefinition(PptxPlaceholderKind.Title, PptxRect.FromPixels(40, 30, 900, 60), "Dashboard Title") { Index = 0 },
                        new PptxPlaceholderDefinition(PptxPlaceholderKind.Content, PptxRect.FromPixels(40, 120, 900, 380), "Dashboard Content") { Index = 1 }
                    }
                });

                Assert.Contains("Dashboard", ppt.GetLayoutNames());
                Assert.Equal("SIU Theme", ppt.GetThemeName());

                ppt.AddSlide("Dashboard")
                    .SetGradientBackground(new PptxGradientBackgroundOptions
                    {
                        AngleDegrees = 45,
                        Stops = new[]
                        {
                            new PptxGradientStop(0, new PptxColor(245, 247, 252)),
                            new PptxGradientStop(100, new PptxColor(201, 220, 247))
                        }
                    })
                    .AddTextBox(PptxRect.FromPixels(80, 80, 320, 60), "Dashboard slide");

                ppt.AddSlide()
                    .SetImageBackground(imagePath)
                    .AddTextBox(PptxRect.FromPixels(60, 60, 300, 40), "Image background");

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var theme = document.PresentationPart!.SlideMasterParts.Single().ThemePart!.Theme!;
            Assert.Equal("SIU Theme", theme.Name!.Value);

            var fontScheme = theme.ThemeElements!.FontScheme!;
            Assert.Equal("Aptos Display", fontScheme.MajorFont!.LatinFont!.Typeface!.Value);
            Assert.Equal("Georgia", fontScheme.MinorFont!.LatinFont!.Typeface!.Value);

            var colorScheme = theme.ThemeElements.ColorScheme!;
            Assert.Equal("0C62B4", colorScheme.Accent1Color!.RgbColorModelHex!.Val!.Value);
            Assert.Equal("DC5E20", colorScheme.Accent2Color!.RgbColorModelHex!.Val!.Value);

            var layoutPart = document.PresentationPart.SlideMasterParts.Single().SlideLayoutParts
                .Single(x => x.SlideLayout!.CommonSlideData!.Name!.Value == "Dashboard");
            var placeholders = layoutPart.SlideLayout!.Descendants<P.PlaceholderShape>().ToList();
            Assert.Equal(2, placeholders.Count);
            Assert.Contains(placeholders, x => x.Type!.Value == P.PlaceholderValues.Title);
            Assert.Contains(placeholders, x => x.Type!.Value == P.PlaceholderValues.Object);

            var slides = document.PresentationPart.SlideParts.ToList();
            Assert.NotNull(slides[0].Slide!.CommonSlideData!.Background!.BackgroundProperties!.GetFirstChild<GradientFill>());
            Assert.NotNull(slides[1].Slide!.CommonSlideData!.Background!.BackgroundProperties!.GetFirstChild<BlipFill>());
            Assert.Single(slides[1].ImageParts);

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
            if (File.Exists(imagePath)) File.Delete(imagePath);
        }
    }

    [Fact]
    public void CreateFromTemplatePreservesThemeAndLayouts()
    {
        var templatePath = OpenXmlTestHelper.CreateTempPath("template-source");
        var outputPath = OpenXmlTestHelper.CreateTempPath("template-copy");

        try
        {
            using (var template = PptxDocument.Create(templatePath))
            {
                template.ApplyTheme(new PptxThemeOptions
                {
                    Name = "Template Theme",
                    MajorLatinFont = "Montserrat",
                    MinorLatinFont = "Source Sans Pro"
                });

                template.AddSlideLayout(new PptxSlideLayoutOptions
                {
                    Name = "Template Layout",
                    Kind = PptxSlideLayoutKind.Title,
                    Placeholders = new[]
                    {
                        new PptxPlaceholderDefinition(PptxPlaceholderKind.Title, PptxRect.FromPixels(60, 40, 900, 80), "Template Title") { Index = 0 }
                    }
                });

                template.AddSlide("Template Layout").AddTextBox(PptxRect.FromPixels(60, 150, 300, 40), "Template Source");
                template.Save();
            }

            using (var imported = PptxDocument.CreateFromTemplate(templatePath, outputPath))
            {
                Assert.Equal("Template Theme", imported.GetThemeName());
                Assert.Contains("Template Layout", imported.GetLayoutNames());

                imported.AddSlide("Template Layout")
                    .SetSolidBackground(new PptxColor(250, 250, 250))
                    .AddTextBox(PptxRect.FromPixels(60, 150, 320, 40), "Imported Copy");

                imported.Save();
            }

            using var templateDocument = PresentationDocument.Open(templatePath, false);
            using var outputDocument = PresentationDocument.Open(outputPath, false);

            Assert.Single(templateDocument.PresentationPart!.SlideParts);
            Assert.Equal(2, outputDocument.PresentationPart!.SlideParts.Count());
            Assert.Equal("Template Theme", outputDocument.PresentationPart.SlideMasterParts.Single().ThemePart!.Theme!.Name!.Value);

            var importedLayout = outputDocument.PresentationPart.SlideMasterParts.Single().SlideLayoutParts
                .Single(x => x.SlideLayout!.CommonSlideData!.Name!.Value == "Template Layout");
            Assert.Single(importedLayout.SlideLayout!.Descendants<P.PlaceholderShape>());

            OpenXmlTestHelper.AssertPackageValid(outputPath);
        }
        finally
        {
            if (File.Exists(templatePath)) File.Delete(templatePath);
            if (File.Exists(outputPath)) File.Delete(outputPath);
        }
    }
}