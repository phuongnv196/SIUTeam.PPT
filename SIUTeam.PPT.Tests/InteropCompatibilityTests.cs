using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class InteropCompatibilityTests
{
    private const string SamplePngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7Zx0cAAAAASUVORK5CYII=";

    [Theory]
    [InlineData("desktop-windows")]
    [InlineData("powerpoint-web")]
    [InlineData("macos")]
    public void InteropMinimalProfilesGenerateCompatiblePackages(string profile)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"interop-{profile}");

        try
        {
            BuildInteropScenario(profile, filePath);
            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var presentationPart = document.PresentationPart;
            Assert.NotNull(presentationPart);

            var slides = presentationPart!.SlideParts.ToList();
            Assert.True(slides.Count >= 2, "Expected at least two slides in interop package.");

            Assert.NotNull(presentationPart.SlideMasterParts.SingleOrDefault());
            Assert.NotNull(presentationPart.SlideMasterParts.Single().ThemePart);

            Assert.Contains(slides, x => x.ChartParts.Any());
            Assert.Contains(slides, x => x.ImageParts.Any());
            Assert.Contains(slides, x => x.Slide!.Descendants<A.Table>().Any());

            switch (profile)
            {
                case "desktop-windows":
                    Assert.Contains(slides, x => x.Slide!.Timing is not null);
                    Assert.Contains(slides, x => x.Slide!.Transition is not null);
                    break;
                case "powerpoint-web":
                    Assert.All(slides, x => Assert.NotNull(x.Slide!.CommonSlideData));
                    Assert.Contains(slides, x => x.Slide!.CommonSlideData!.Background is not null);
                    break;
                case "macos":
                    var layoutNames = presentationPart.SlideMasterParts.Single().SlideLayoutParts
                        .Select(x => x.SlideLayout?.CommonSlideData?.Name?.Value)
                        .Where(x => !string.IsNullOrWhiteSpace(x))
                        .ToList();
                    Assert.Contains("Interop Layout", layoutNames);
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unknown interop profile.");
            }
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    private static void BuildInteropScenario(string profile, string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);

        ppt.ApplyTheme(new PptxThemeOptions
        {
            Name = "Interop Theme",
            MajorLatinFont = "Aptos Display",
            MinorLatinFont = "Aptos",
            Accent1 = new PptxColor(21, 91, 170)
        });

        ppt.AddSlideLayout(new PptxSlideLayoutOptions
        {
            Name = "Interop Layout",
            Kind = PptxSlideLayoutKind.TitleAndContent,
            Placeholders = new[]
            {
                new PptxPlaceholderDefinition(PptxPlaceholderKind.Title, PptxRect.FromPixels(50, 30, 980, 70), "Interop Title") { Index = 0 },
                new PptxPlaceholderDefinition(PptxPlaceholderKind.Content, PptxRect.FromPixels(50, 120, 980, 470), "Interop Content") { Index = 1 }
            }
        });

        var intro = ppt.AddSlide("Interop Layout")
            .SetGradientBackground(new PptxGradientBackgroundOptions
            {
                AngleDegrees = 35,
                Stops = new[]
                {
                    new PptxGradientStop(0, new PptxColor(245, 248, 252)),
                    new PptxGradientStop(100, new PptxColor(226, 236, 249))
                }
            })
            .AddTextBox(PptxRect.FromPixels(80, 80, 620, 70), $"Interop profile: {profile}", 2200, "Aptos Display", new PptxColor(30, 50, 90));

        intro.AddTable(
            PptxRect.FromPixels(80, 180, 480, 190),
            2,
            2,
            new PptxTableOptions { BandRow = false },
            "Interop Table");
        intro.SetTableCellText("Interop Table", 0, 0, "Env", 1600, "Aptos", PptxColor.Black);
        intro.SetTableCellText("Interop Table", 0, 1, profile, 1600, "Aptos", PptxColor.Black);
        intro.SetTableCellText("Interop Table", 1, 0, "Mode", 1600, "Aptos", PptxColor.Black);
        intro.SetTableCellText("Interop Table", 1, 1, "Smoke", 1600, "Aptos", PptxColor.Black);

        var chartSlide = ppt.AddSlide("Interop Layout");
        var data = PptxChartData.Create(
            new[] { "Q1", "Q2", "Q3", "Q4" },
            new PptxChartSeries("Value", new[] { 10.0, 14.0, 12.0, 16.0 }));

        chartSlide.AddChart(
            PptxRect.FromPixels(90, 130, 760, 360),
            PptxChartType.ClusteredColumn,
            data,
            chartTitle: "Interop Chart",
            options: new PptxChartOptions
            {
                ShowLegend = false,
                ShowDataLabels = true,
                CategoryAxisTitle = "Quarter",
                ValueAxisTitle = "Value"
            });

        chartSlide.AddImage(
            PptxRect.FromPixels(880, 130, 80, 80),
            Convert.FromBase64String(SamplePngBase64),
            ".png",
            new PptxPictureOptions
            {
                AltText = "Interop pixel",
                Description = "Compatibility marker"
            });

        if (profile == "desktop-windows")
        {
            intro.SetTransition(PptxTransitionType.Fade, 500);
            intro.AddAnimation("TextBox 2", PptxAnimationEffect.Fade, opt =>
            {
                opt.Start = PptxAnimationStartMode.OnClick;
                opt.DurationMs = 600;
            });
        }

        ppt.Save();
    }
}
