using SIUTeam.PPT;

namespace SIUTeam.PPT.Tests;

public static class GoldenFileScenarioBuilder
{
    private const string SamplePngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7Zx0cAAAAASUVORK5CYII=";

    public static void CreateSlideSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));

        slide.AddTextBox(
            PptxRect.FromPixels(40, 32, 580, 120),
            new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Quarterly summary")
                        {
                            Bold = true,
                            FontFamily = "Aptos Display",
                            FontSize = 2400,
                            Color = new PptxColor(30, 60, 120)
                        }
                    },
                    Alignment = PptxTextAlignment.Center,
                    SpaceAfterPoints = 8
                },
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Revenue up 12% and margin stable.")
                        {
                            Italic = true,
                            Underline = true,
                            FontFamily = "Georgia",
                            FontSize = 1800,
                            Color = new PptxColor(70, 70, 90)
                        }
                    },
                    Bullet = new PptxBulletOptions { Type = PptxBulletType.Symbol, Character = '•', FontFamily = "Calibri" },
                    LeftMargin = 228600,
                    Indent = -228600
                }
            },
            new PptxTextBodyOptions
            {
                AutoFit = PptxTextAutoFitMode.Normal,
                MarginLeft = 45720,
                MarginTop = 22860,
                MarginRight = 45720,
                MarginBottom = 22860,
                Anchor = PptxTextAnchor.Middle
            },
            "Rich Slide Text");

        slide.AddTable(
            PptxRect.FromPixels(80, 190, 520, 180),
            2,
            2,
            new PptxTableOptions
            {
                BandRow = false,
                StyleId = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
                ColumnWidths = new long[] { 2400000, 2400000 }
            },
            "Summary Table");

        slide.SetTableCell("Summary Table", 0, 0, new PptxTableCellOptions
        {
            Paragraphs = new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Region") { Bold = true, Color = PptxColor.White, FontSize = 1800 }
                    },
                    Alignment = PptxTextAlignment.Center
                }
            },
            FillColor = new PptxColor(45, 95, 160),
            BorderColor = PptxColor.White,
            BorderWidthEmu = 12700
        });

        slide.SetTableCellText("Summary Table", 0, 1, "North", 1800, "Calibri", PptxColor.Black);
        slide.SetTableCellText("Summary Table", 1, 0, "Revenue", 1800, "Calibri", PptxColor.Black);
        slide.SetTableCellText("Summary Table", 1, 1, "$1.2M", 1800, "Consolas", new PptxColor(20, 120, 40));
        ppt.Save();
    }

    public static void CreateChartSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide();

        var data = PptxChartData.Create(
            new[] { "Q1", "Q2", "Q3", "Q4" },
            new PptxChartSeries("Revenue", new[] { 110.0, 125.0, 132.0, 148.0 }),
            new PptxChartSeries("Target", new[] { 100.0, 120.0, 128.0, 140.0 }));

        slide.AddChart(
            PptxRect.FromPixels(60, 60, 820, 420),
            PptxChartType.ComboColumnLine,
            data,
            chartTitle: "Revenue vs Target",
            options: new PptxChartOptions
            {
                ShowLegend = true,
                ShowDataLabels = true,
                ShowMarkers = true,
                CategoryAxisTitle = "Quarter",
                ValueAxisTitle = "Revenue"
            });

        ppt.Save();
    }

    public static void CreatePictureSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(255, 255, 255));

        slide.AddImage(
            PptxRect.FromPixels(80, 70, 220, 220),
            Convert.FromBase64String(SamplePngBase64),
            ".png",
            new PptxPictureOptions
            {
                BorderColor = new PptxColor(15, 90, 180),
                BorderWidthEmu = 12700,
                RotationDegrees = 12,
                HorizontalFlip = true,
                TransparencyPercent = 15000,
                EnableShadow = true,
                AltText = "Golden sample image",
                Description = "Golden sample image with effects"
            });

        ppt.Save();
    }

    public static void CreateAnimationSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide()
            .AddTextBox(PptxRect.FromPixels(60, 70, 280, 60), "Animated")
            .AddTextBox(PptxRect.FromPixels(60, 170, 280, 60), "Trigger");

        slide.AddAnimation("TextBox 2", PptxAnimationEffect.Fade, opt =>
        {
            opt.TriggerType = PptxAnimationTriggerType.OnClickShape;
            opt.TriggerShapeName = "TextBox 3";
            opt.DurationMs = 900;
            opt.DelayMs = 140;
            opt.RepeatCount = 2;
            opt.AutoReverse = true;
            opt.TextAnimation = PptxTextAnimationMode.ByWord;
            opt.TextParagraphDelayMs = 100;
        });

        ppt.Save();
    }

    public static void CreateSmartArtSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));

        slide.AddSmartArt(new[] { "Collect", "Validate", "Transform", "Publish" });

        ppt.Save();
    }

    public static void CreateSmartArtDataBindingSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));

        var pipeline = new[]
        {
            new { Label = "Collect" },
            new { Label = "Validate" },
            new { Label = "Transform" },
            new { Label = "Publish" },
        };

        slide.AddSmartArtFromCollection(
            pipeline,
            x => x.Label,
            PptxSmartArtLayoutType.Process,
            new PptxSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 80, 960, 150),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });

        var org = new[]
        {
            new OrgNode("ceo", "CEO", null),
            new OrgNode("prod", "Head of Product", "ceo"),
            new OrgNode("eng", "Head of Engineering", "ceo"),
            new OrgNode("qa", "QA Lead", "eng"),
        };

        slide.AddOrgChartSmartArtFromParentChild(
            org,
            x => x.Id,
            x => x.ParentId,
            x => x.Title,
            new PptxSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 250, 960, 240),
                StylePreset = PptxSmartArtStylePreset.Natural,
                ShowConnectors = true,
            });

        ppt.Save();
    }

    public static void CreateNativeSmartArtListSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeSmartArt(
            new[] { "Requirements", "Design", "Build", "Ship" },
            PptxSmartArtLayoutType.List,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 120, 880, 220),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });
        ppt.Save();
    }

    public static void CreateNativeSmartArtProcessSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeSmartArt(
            new[] { "Collect", "Validate", "Transform", "Publish" },
            PptxSmartArtLayoutType.Process,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 120, 960, 180),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });
        ppt.Save();
    }

    public static void CreateNativeSmartArtHierarchySnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeOrgChartSmartArtFromParentChild(
            new[]
            {
                new OrgNode("ceo", "CEO", null),
                new OrgNode("eng", "Engineering", "ceo"),
                new OrgNode("ops", "Operations", "ceo"),
                new OrgNode("qa", "QA", "eng"),
            },
            x => x.Id,
            x => x.ParentId,
            x => x.Title,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 100, 960, 320),
                StylePreset = PptxSmartArtStylePreset.Natural,
            });
        ppt.Save();
    }

    public static void CreateNativeSmartArtCycleSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeSmartArt(
            new[] { "Plan", "Build", "Run", "Learn" },
            PptxSmartArtLayoutType.Cycle,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(160, 100, 700, 320),
                StylePreset = PptxSmartArtStylePreset.Natural,
            });
        ppt.Save();
    }

    public static void CreateNativeSmartArtMatrixSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeSmartArt(
            new[] { "People", "Process", "Data", "Platform" },
            PptxSmartArtLayoutType.Matrix,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(140, 110, 720, 300),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });
        ppt.Save();
    }

    public static void CreateNativeSmartArtRelationshipSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeSmartArt(
            new[] { "Input", "Mapping", "Outcome" },
            PptxSmartArtLayoutType.Relationship,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(180, 120, 680, 260),
                StylePreset = PptxSmartArtStylePreset.Contrast,
            });
        ppt.Save();
    }

    public static void CreateNativeSmartArtPyramidSnapshot(string filePath)
    {
        using var ppt = PptxDocument.Create(filePath);
        var slide = ppt.AddSlide().SetSolidBackground(new PptxColor(247, 249, 252));
        slide.AddNativeSmartArt(
            new[] { "Foundation", "Execution", "Outcome" },
            PptxSmartArtLayoutType.Pyramid,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(220, 90, 600, 340),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });
        ppt.Save();
    }

    private sealed record OrgNode(string Id, string Title, string? ParentId);
}