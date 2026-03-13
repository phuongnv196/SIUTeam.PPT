using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT.Tests.Interop;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace SIUTeam.PPT.Tests;

public class InteropMatrixTests
{
    private const string SamplePngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7Zx0cAAAAASUVORK5CYII=";

    [Fact]
    public void InteropScenarioCatalog_HasTenScenariosPerEnvironment()
    {
        var scenarioCount = InteropScenarioCatalog.GetScenarios().Count;
        var environmentCount = InteropScenarioCatalog.GetEnvironments().Count;

        Assert.Equal(10, scenarioCount);
        Assert.Equal(3, environmentCount);
        Assert.Equal(30, InteropScenarioCatalog.GetMatrixTheoryData().Count());
    }

    [Theory]
    [MemberData(nameof(GetMatrixData))]
    public void InteropMatrixScenariosGenerateCompatiblePackages(InteropEnvironment environment, InteropScenarioDefinition scenario)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"interop-{environment}-{scenario.Name}");
        try
        {
            BuildInteropScenario(environment, scenario, filePath);
            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var presentationPart = document.PresentationPart;
            Assert.NotNull(presentationPart);

            var slides = presentationPart!.SlideParts.ToList();
            Assert.NotEmpty(slides);
            Assert.NotNull(presentationPart.SlideMasterParts.SingleOrDefault());
            Assert.NotNull(presentationPart.SlideMasterParts.Single().ThemePart);

            if (scenario.IncludeTable)
            {
                Assert.Contains(slides, x => x.Slide!.Descendants<A.Table>().Any());
            }

            if (scenario.IncludeChart)
            {
                Assert.Contains(slides, x => x.ChartParts.Any());
            }

            if (scenario.IncludeImage)
            {
                Assert.Contains(slides, x => x.ImageParts.Any());
            }

            if (scenario.UseCustomLayout || environment == InteropEnvironment.MacOS)
            {
                var layoutNames = presentationPart.SlideMasterParts.Single().SlideLayoutParts
                    .Select(x => x.SlideLayout?.CommonSlideData?.Name?.Value)
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .ToList();
                Assert.Contains("Interop Layout", layoutNames);
            }

            if (environment == InteropEnvironment.DesktopWindows && scenario.IncludeTransition)
            {
                Assert.Contains(slides, x => x.Slide!.Transition is not null);
            }

            if (environment == InteropEnvironment.DesktopWindows && scenario.IncludeAnimation)
            {
                Assert.Contains(slides, x => x.Slide!.Timing is not null);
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

    [Fact]
    public void InteropReportWriter_EmitsMarkdownAndJsonArtifacts()
    {
        var outputDirectory = Path.Combine(Path.GetTempPath(), $"interop-report-{Guid.NewGuid():N}");
        try
        {
            var results = InteropScenarioCatalog.GetMatrixTheoryData()
                .Select(x => new InteropScenarioResult(
                    ((InteropScenarioDefinition)x[1]).Name,
                    (InteropEnvironment)x[0],
                    Passed: true,
                    Notes: null))
                .ToList();

            var artifactPaths = InteropReportWriter.WriteArtifacts(outputDirectory, results);

            Assert.True(File.Exists(artifactPaths.MarkdownPath));
            Assert.True(File.Exists(artifactPaths.JsonPath));

            var markdown = File.ReadAllText(artifactPaths.MarkdownPath);
            Assert.Contains("# Interop Matrix Report", markdown);
            Assert.Contains("Pass rate", markdown);

            var json = File.ReadAllText(artifactPaths.JsonPath);
            Assert.Contains("\"scenarioName\"", json, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            if (Directory.Exists(outputDirectory))
            {
                Directory.Delete(outputDirectory, recursive: true);
            }
        }
    }

    [Fact]
    public void InteropReportWriter_EmitsReleaseArtifactsToFixedRepoPath()
    {
        var results = InteropScenarioCatalog.GetMatrixTheoryData()
            .Select(x => new InteropScenarioResult(
                ((InteropScenarioDefinition)x[1]).Name,
                (InteropEnvironment)x[0],
                Passed: true,
                Notes: null))
            .ToList();

        var testsRoot = OpenXmlTestHelper.GetTestsProjectRoot();
        var artifactPaths = InteropReportWriter.WriteReleaseArtifacts(testsRoot, results);

        Assert.True(File.Exists(artifactPaths.MarkdownPath));
        Assert.True(File.Exists(artifactPaths.JsonPath));

        var markdown = File.ReadAllText(artifactPaths.MarkdownPath);
        Assert.Contains("# Interop Matrix Report", markdown);

        var json = File.ReadAllText(artifactPaths.JsonPath);
        Assert.Contains("\"environment\"", json, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void InteropMatrixPassRateGate_IsAtLeast95PercentPerEnvironment()
    {
        var results = new List<InteropScenarioResult>();

        foreach (var row in InteropScenarioCatalog.GetMatrixTheoryData())
        {
            var environment = (InteropEnvironment)row[0];
            var scenario = (InteropScenarioDefinition)row[1];
            var filePath = OpenXmlTestHelper.CreateTempPath($"interop-gate-{environment}-{scenario.Name}");

            try
            {
                BuildInteropScenario(environment, scenario, filePath);
                OpenXmlTestHelper.AssertPackageValid(filePath);
                results.Add(new InteropScenarioResult(scenario.Name, environment, Passed: true, Notes: null));
            }
            catch (Exception ex)
            {
                results.Add(new InteropScenarioResult(scenario.Name, environment, Passed: false, Notes: ex.Message));
            }
            finally
            {
                if (File.Exists(filePath))
                {
                    File.Delete(filePath);
                }
            }
        }

        var testsRoot = OpenXmlTestHelper.GetTestsProjectRoot();
        InteropReportWriter.WriteReleaseArtifacts(testsRoot, results);

        foreach (var envGroup in results.GroupBy(x => x.Environment))
        {
            var total = envGroup.Count();
            var passed = envGroup.Count(x => x.Passed);
            var passRate = total == 0 ? 0 : (passed * 100.0 / total);

            Assert.True(
                passRate >= 95.0,
                $"Interop pass-rate gate failed for {envGroup.Key}: {passed}/{total} ({passRate:0.##}%).");
        }
    }

    public static IEnumerable<object[]> GetMatrixData() => InteropScenarioCatalog.GetMatrixTheoryData();

    private static void BuildInteropScenario(InteropEnvironment environment, InteropScenarioDefinition scenario, string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);

        ppt.ApplyTheme(new PptxThemeOptions
        {
            Name = "Interop Theme",
            MajorLatinFont = "Aptos Display",
            MinorLatinFont = "Aptos",
            Accent1 = new PptxColor(21, 91, 170),
        });

        ppt.AddSlideLayout(new PptxSlideLayoutOptions
        {
            Name = "Interop Layout",
            Kind = PptxSlideLayoutKind.TitleAndContent,
            Placeholders =
            [
                new PptxPlaceholderDefinition(PptxPlaceholderKind.Title, PptxRect.FromPixels(50, 30, 980, 70), "Interop Title") { Index = 0 },
                new PptxPlaceholderDefinition(PptxPlaceholderKind.Content, PptxRect.FromPixels(50, 120, 980, 470), "Interop Content") { Index = 1 },
            ],
        });

        var slide = scenario.UseCustomLayout ? ppt.AddSlide("Interop Layout") : ppt.AddSlide();
        slide.AddTextBox(
            PptxRect.FromPixels(80, 80, 720, 70),
            $"Interop: {environment} / {scenario.Name}",
            2000,
            "Aptos Display",
            new PptxColor(30, 50, 90));

        if (scenario.IncludeGradientBackground)
        {
            slide.SetGradientBackground(new PptxGradientBackgroundOptions
            {
                AngleDegrees = 35,
                Stops =
                [
                    new PptxGradientStop(0, new PptxColor(245, 248, 252)),
                    new PptxGradientStop(100, new PptxColor(226, 236, 249)),
                ],
            });
        }

        if (scenario.IncludeTable)
        {
            slide.AddTable(
                PptxRect.FromPixels(80, 180, 520, 190),
                2,
                2,
                new PptxTableOptions { BandRow = false },
                "Interop Table");
            slide.SetTableCellText("Interop Table", 0, 0, "Env", 1600, "Aptos", PptxColor.Black);
            slide.SetTableCellText("Interop Table", 0, 1, environment.ToString(), 1600, "Aptos", PptxColor.Black);
            slide.SetTableCellText("Interop Table", 1, 0, "Scenario", 1600, "Aptos", PptxColor.Black);
            slide.SetTableCellText("Interop Table", 1, 1, scenario.Name, 1600, "Aptos", PptxColor.Black);
        }

        if (scenario.IncludeImage)
        {
            slide.AddImage(
                PptxRect.FromPixels(880, 130, 80, 80),
                Convert.FromBase64String(SamplePngBase64),
                ".png",
                new PptxPictureOptions { AltText = "Interop pixel", Description = "Compatibility marker" });
        }

        if (environment == InteropEnvironment.DesktopWindows && scenario.IncludeTransition)
        {
            slide.SetTransition(PptxTransitionType.Fade, 500);
        }

        if (environment == InteropEnvironment.DesktopWindows && scenario.IncludeAnimation)
        {
            slide.AddAnimation("TextBox 2", PptxAnimationEffect.Fade, opt =>
            {
                opt.Start = PptxAnimationStartMode.OnClick;
                opt.DurationMs = 600;
            });
        }

        if (scenario.IncludeChart || scenario.IncludeSecondSlide)
        {
            var chartSlide = scenario.IncludeSecondSlide
                ? (scenario.UseCustomLayout ? ppt.AddSlide("Interop Layout") : ppt.AddSlide())
                : slide;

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
                    ValueAxisTitle = "Value",
                });
        }

        ppt.Save();
    }
}
