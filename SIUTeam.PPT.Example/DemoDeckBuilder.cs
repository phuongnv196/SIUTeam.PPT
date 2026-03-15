using SIUTeam.PPT;

namespace SIUTeam.PPT.Example;

internal static class DemoDeckBuilder
{
    private static readonly PptxColor Canvas = new(247, 249, 252);
    private static readonly PptxColor Ink = new(28, 36, 54);
    private static readonly PptxColor Accent = new(42, 98, 192);

    public static void Build(string outputPath)
    {
        using var ppt = PptxDocument.Create(outputPath);

        ppt.ApplyTheme(new PptxThemeOptions
        {
            Name = "SIU Demo Theme",
            MajorLatinFont = "Aptos Display",
            MinorLatinFont = "Aptos",
            Accent1 = Accent,
            Accent2 = new PptxColor(226, 116, 39),
            Accent3 = new PptxColor(64, 160, 114)
        });

        ppt.AddSlideLayout(new PptxSlideLayoutOptions
        {
            Name = "Section Layout",
            Kind = PptxSlideLayoutKind.TitleAndContent,
            Placeholders = new[]
            {
                new PptxPlaceholderDefinition(PptxPlaceholderKind.Title, PptxRect.FromPixels(50, 26, 980, 56), "Section Title") { Index = 0 },
                new PptxPlaceholderDefinition(PptxPlaceholderKind.Content, PptxRect.FromPixels(50, 100, 980, 460), "Section Content") { Index = 1 }
            }
        });

        AddCoverSlide(ppt);
        AddThemeLayoutSlide(ppt);
        AddShapeGallerySlide(ppt, "Basic Shapes", new[]
        {
            (PptxShapeType.Rectangle, new PptxColor(77, 132, 218)),
            (PptxShapeType.RoundRectangle, new PptxColor(70, 168, 104)),
            (PptxShapeType.Ellipse, new PptxColor(214, 80, 72)),
            (PptxShapeType.Diamond, new PptxColor(232, 154, 49)),
            (PptxShapeType.Hexagon, new PptxColor(135, 98, 190))
        });
        AddShapeGallerySlide(ppt, "Arrows", new[]
        {
            (PptxShapeType.UpArrow, Accent),
            (PptxShapeType.DownArrow, Accent),
            (PptxShapeType.LeftArrow, Accent),
            (PptxShapeType.RightArrow, Accent),
            (PptxShapeType.LeftRightArrow, Accent)
        });
        AddSmartArtSlide(ppt);
        AddSmartArtConversionSlide(ppt);
        AddAdvancedSmartArtHeuristicsSlide(ppt);
        AddSmartArtDataBindingSlide(ppt);
        AddNativeSmartArtSlide(ppt);
        AddNativeSmartArtFamiliesSlide(ppt);
        AddPerCharacterFormattingSlide(ppt);
        AddRichTextAndTableSlide(ppt);
        AddChartSlide(ppt);
        AddPictureSlides(ppt);

        AddTemplateBindingSlide(ppt);
        AddRepeatedTeamSlides(ppt);

        ppt.BindTemplate(new
        {
            customer = new { name = "Contoso" },
            flags = new { approved = true }
            ,
            highlights = new[]
            {
                new { title = "Fast packaging", value = "Zero validator errors" },
                new { title = "Template binding", value = "Nested parser tokens" },
            },
            team = new[]
            {
                new { name = "Alice", role = "PM", score = 92 },
                new { name = "Bob", role = "Engineer", score = 88 },
            }
        });

        ppt.Save();
    }

    private static void AddThemeLayoutSlide(PptxDocument ppt)
    {
        var slide = ppt.AddSlide("Section Layout")
            .SetGradientBackground(new PptxGradientBackgroundOptions
            {
                AngleDegrees = 32,
                Stops = new[]
                {
                    new PptxGradientStop(0, new PptxColor(246, 248, 252)),
                    new PptxGradientStop(100, new PptxColor(214, 228, 248))
                }
            })
            .AddTextBox(PptxRect.FromPixels(60, 34, 700, 50), "Theme, Layout, Master", 3000, "Aptos Display", Ink)
            .AddTextBox(
                PptxRect.FromPixels(60, 118, 980, 160),
                new[]
                {
                    new PptxParagraph
                    {
                        Runs = new[]
                        {
                            new PptxTextRun("Custom theme colors and fonts are applied at document scope.") { FontFamily = "Aptos", FontSize = 1800, Color = Ink }
                        },
                        Bullet = new PptxBulletOptions { Type = PptxBulletType.Symbol, Character = '•', FontFamily = "Calibri" },
                        LeftMargin = 228600,
                        Indent = -228600
                    },
                    new PptxParagraph
                    {
                        Runs = new[]
                        {
                            new PptxTextRun("Reusable layouts define title/content placeholders for new slides.") { FontFamily = "Aptos", FontSize = 1800, Color = Ink }
                        },
                        Bullet = new PptxBulletOptions { Type = PptxBulletType.Symbol, Character = '•', FontFamily = "Calibri" },
                        LeftMargin = 228600,
                        Indent = -228600
                    }
                },
                new PptxTextBodyOptions { MarginLeft = 45720, MarginTop = 22860, MarginRight = 45720, MarginBottom = 22860 },
                "Theme Layout Notes")
            .AddRectangle(PptxRect.FromPixels(700, 300, 250, 140), Accent, new PptxColor(24, 68, 140))
            .AddTextBox(PptxRect.FromPixels(735, 345, 180, 50), "Master-aware\nsection slide", 1800, "Aptos", PptxColor.White);

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddCoverSlide(PptxDocument ppt)
    {
        var slide = ppt.AddSlide()
            .SetSolidBackground(Canvas)
            .AddTextBox(
                PptxRect.FromPixels(70, 50, 980, 90),
                "SIUTeam.PPT Demo Deck",
                fontSize: 3400,
                fontColor: Ink)
            .AddTextBox(
                PptxRect.FromPixels(70, 145, 980, 60),
                "Shapes, charts, images, text and animation built on Open XML.",
                fontSize: 1800,
                fontColor: new PptxColor(92, 104, 124))
            .AddRectangle(
                PptxRect.FromPixels(72, 248, 430, 180),
                Accent,
                new PptxColor(24, 68, 140))
            .AddTextBox(
                PptxRect.FromPixels(100, 290, 340, 90),
                "Animated cover",
                fontSize: 2200,
                fontColor: PptxColor.White);

        slide.AddAnimation(2, PptxAnimationEffect.Fade, opt =>
        {
            opt.Start = PptxAnimationStartMode.OnClick;
            opt.DurationMs = 700;
            opt.TextAnimation = PptxTextAnimationMode.ByParagraph;
            opt.TextParagraphDelayMs = 180;
        });

        slide.AddAnimation(4, PptxAnimationEffect.GrowShrink, opt =>
        {
            opt.Start = PptxAnimationStartMode.WithPrevious;
            opt.DurationMs = 900;
            opt.DelayMs = 200;
        });

        slide.SetTransition(PptxTransitionType.Fade, 450);
    }

    private static void AddShapeGallerySlide(PptxDocument ppt, string title, IReadOnlyList<(PptxShapeType Shape, PptxColor Fill)> shapes)
    {
        var slide = CreateSectionSlide(ppt, title, null);

        for (var index = 0; index < shapes.Count; index++)
        {
            var x = 60 + (index * 200);
            slide.AddShape(
                PptxRect.FromPixels(x, 120, 150, 150),
                shapes[index].Shape,
                fillColor: shapes[index].Fill,
                text: shapes[index].Shape.ToString());
        }

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddRichTextAndTableSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Rich Text and Tables", "Text body options and per-cell formatting.");

        slide.AddTextBox(
            PptxRect.FromPixels(60, 110, 470, 240),
            new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Highlights") { Bold = true, FontFamily = "Aptos Display", FontSize = 2200, Color = Accent }
                    },
                    Alignment = PptxTextAlignment.Center,
                    SpaceAfterPoints = 8
                },
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Bold, italic, underline and custom font family.")
                        {
                            Italic = true,
                            Underline = true,
                            FontFamily = "Georgia",
                            FontSize = 1700,
                            Color = Ink
                        }
                    },
                    Bullet = new PptxBulletOptions { Type = PptxBulletType.Symbol, Character = '•', FontFamily = "Calibri" },
                    LeftMargin = 228600,
                    Indent = -228600
                },
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Numbered workflows and paragraph alignment.")
                        {
                            FontFamily = "Calibri",
                            FontSize = 1700,
                            Color = Ink
                        }
                    },
                    Bullet = new PptxBulletOptions { Type = PptxBulletType.Numbered, StartAt = 2, FontFamily = "Calibri" },
                    Alignment = PptxTextAlignment.Justify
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
            "Rich Text Demo");

        slide.AddTable(PptxRect.FromPixels(560, 110, 450, 220), 3, 2, name: "Metrics Table");
        slide.SetTableCell("Metrics Table", 0, 0, new PptxTableCellOptions
        {
            Paragraphs = new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Metric") { Bold = true, Color = PptxColor.White, FontSize = 1800 }
                    },
                    Alignment = PptxTextAlignment.Center
                }
            },
            FillColor = Accent,
            BorderColor = PptxColor.White
        });
        slide.SetTableCell("Metrics Table", 0, 1, new PptxTableCellOptions
        {
            Paragraphs = new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Value") { Bold = true, Color = PptxColor.White, FontSize = 1800 }
                    },
                    Alignment = PptxTextAlignment.Center
                }
            },
            FillColor = Accent,
            BorderColor = PptxColor.White
        });
        slide.SetTableCellText("Metrics Table", 1, 0, "Revenue", 1700, "Calibri", Ink);
        slide.SetTableCellText("Metrics Table", 1, 1, "$1.2M", 1700, "Consolas", new PptxColor(30, 120, 50));
        slide.SetTableCellText("Metrics Table", 2, 0, "Margin", 1700, "Calibri", Ink);
        slide.SetTableCellText("Metrics Table", 2, 1, "34%", 1700, "Consolas", new PptxColor(120, 90, 20));
        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddSmartArtSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "SmartArt (Phase 3 Baseline)", "Shape-based Process/List generation.");

        slide.AddSmartArt(
            new[] { "Collect", "Validate", "Transform", "Publish" },
            new PptxSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 140, 960, 180),
                StylePreset = PptxSmartArtStylePreset.Professional,
                UseRoundedNodes = true,
                ShowConnectors = true,
            });

        slide.AddTextBox(
            PptxRect.FromPixels(60, 350, 960, 70),
            "WS1/WS2 kickoff: AddSmartArt supports List/Process with deterministic linear layout.",
            1500,
            "Aptos",
            new PptxColor(76, 88, 106));

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddSmartArtConversionSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Convert Shapes -> SmartArt", "WS3 linear conversion baseline with heuristics.");

        slide.AddShape(PptxRect.FromPixels(90, 150, 220, 95), PptxShapeType.Rectangle, new PptxColor(223, 236, 252), Accent, "Capture", 1500)
            .AddShape(PptxRect.FromPixels(390, 150, 220, 95), PptxShapeType.Rectangle, new PptxColor(223, 236, 252), Accent, "Review", 1500)
            .AddShape(PptxRect.FromPixels(690, 150, 220, 95), PptxShapeType.Rectangle, new PptxColor(223, 236, 252), Accent, "Release", 1500);

        var sourceShapeNames = slide.GetShapeNames()
            .Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase))
            .ToArray();

        slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
        {
            SourceShapeNames = sourceShapeNames,
            AutoDetectLayout = true,
            SmartArtOptions = new PptxSmartArtOptions
            {
                DefaultNodeFillColor = new PptxColor(209, 228, 252),
                DefaultNodeOutlineColor = new PptxColor(52, 97, 171),
                ConnectorColor = new PptxColor(42, 98, 192),
                ShowConnectors = true,
                UseRoundedNodes = true,
            }
        });

        slide.AddTextBox(
            PptxRect.FromPixels(90, 320, 910, 70),
            "Source rectangles are detected left-to-right, converted, and replaced by SmartArt nodes.",
            1500,
            "Aptos",
            new PptxColor(76, 88, 106));

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddAdvancedSmartArtHeuristicsSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "WS3 Advanced Conversion", "Auto-detect hierarchy, cycle, and matrix topologies.");

        // Hierarchy source shapes
        var beforeHierarchy = slide.GetShapeNames();
        slide.AddShape(PptxRect.FromPixels(120, 120, 170, 70), PptxShapeType.Rectangle, text: "Lead")
            .AddShape(PptxRect.FromPixels(40, 230, 170, 70), PptxShapeType.Rectangle, text: "Dev")
            .AddShape(PptxRect.FromPixels(200, 230, 170, 70), PptxShapeType.Rectangle, text: "Ops");
        var hierarchyNames = slide.GetShapeNames().Except(beforeHierarchy).ToArray();

        slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
        {
            SourceShapeNames = hierarchyNames,
            AutoDetectLayout = true,
            SmartArtOptions = new PptxSmartArtOptions
            {
                DefaultNodeFillColor = new PptxColor(219, 236, 252),
                DefaultNodeOutlineColor = new PptxColor(56, 103, 178),
                ConnectorColor = new PptxColor(56, 103, 178),
                UseRoundedNodes = true,
                ShowConnectors = true,
            }
        });

        // Cycle source shapes
        var beforeCycle = slide.GetShapeNames();
        slide.AddShape(PptxRect.FromPixels(470, 115, 140, 60), PptxShapeType.Rectangle, text: "Plan")
            .AddShape(PptxRect.FromPixels(620, 185, 140, 60), PptxShapeType.Rectangle, text: "Build")
            .AddShape(PptxRect.FromPixels(570, 300, 140, 60), PptxShapeType.Rectangle, text: "Deploy")
            .AddShape(PptxRect.FromPixels(370, 300, 140, 60), PptxShapeType.Rectangle, text: "Measure")
            .AddShape(PptxRect.FromPixels(320, 185, 140, 60), PptxShapeType.Rectangle, text: "Learn");
        var cycleNames = slide.GetShapeNames().Except(beforeCycle).ToArray();

        slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
        {
            SourceShapeNames = cycleNames,
            TargetLayout = PptxSmartArtLayoutType.Cycle,
            AutoDetectLayout = false,
            SmartArtOptions = new PptxSmartArtOptions
            {
                DefaultNodeFillColor = new PptxColor(222, 246, 228),
                DefaultNodeOutlineColor = new PptxColor(49, 129, 84),
                ConnectorColor = new PptxColor(49, 129, 84),
                UseRoundedNodes = true,
                ShowConnectors = true,
            }
        });

        // Matrix source shapes
        var beforeMatrix = slide.GetShapeNames();
        slide.AddShape(PptxRect.FromPixels(760, 120, 150, 65), PptxShapeType.Rectangle, text: "Q1")
            .AddShape(PptxRect.FromPixels(930, 120, 150, 65), PptxShapeType.Rectangle, text: "Q2")
            .AddShape(PptxRect.FromPixels(760, 230, 150, 65), PptxShapeType.Rectangle, text: "Q3")
            .AddShape(PptxRect.FromPixels(930, 230, 150, 65), PptxShapeType.Rectangle, text: "Q4");
        var matrixNames = slide.GetShapeNames().Except(beforeMatrix).ToArray();

        slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
        {
            SourceShapeNames = matrixNames,
            TargetLayout = PptxSmartArtLayoutType.Matrix,
            AutoDetectLayout = false,
            SmartArtOptions = new PptxSmartArtOptions
            {
                DefaultNodeFillColor = new PptxColor(254, 236, 214),
                DefaultNodeOutlineColor = new PptxColor(188, 112, 39),
                ConnectorColor = new PptxColor(188, 112, 39),
                UseRoundedNodes = true,
                ShowConnectors = false,
            }
        });

        // Pyramid source shapes
        var beforePyramid = slide.GetShapeNames();
        slide.AddShape(PptxRect.FromPixels(760, 300, 150, 55), PptxShapeType.Rectangle, text: "Vision")
            .AddShape(PptxRect.FromPixels(685, 365, 150, 55), PptxShapeType.Rectangle, text: "Plan")
            .AddShape(PptxRect.FromPixels(835, 365, 150, 55), PptxShapeType.Rectangle, text: "Operate")
            .AddShape(PptxRect.FromPixels(610, 430, 150, 55), PptxShapeType.Rectangle, text: "Build")
            .AddShape(PptxRect.FromPixels(760, 430, 150, 55), PptxShapeType.Rectangle, text: "Ship")
            .AddShape(PptxRect.FromPixels(910, 430, 150, 55), PptxShapeType.Rectangle, text: "Scale");
        var pyramidNames = slide.GetShapeNames().Except(beforePyramid).ToArray();

        slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
        {
            SourceShapeNames = pyramidNames,
            AutoDetectLayout = true,
            SmartArtOptions = new PptxSmartArtOptions
            {
                DefaultNodeFillColor = new PptxColor(236, 225, 255),
                DefaultNodeOutlineColor = new PptxColor(108, 80, 176),
                ConnectorColor = new PptxColor(108, 80, 176),
                UseRoundedNodes = true,
                ShowConnectors = true,
            }
        });

        slide.AddTextBox(
            PptxRect.FromPixels(70, 350, 1000, 60),
            "Auto-detect now supports hierarchy, cycle, matrix, and pyramid topologies in WS3 advanced baseline.",
            1400,
            "Aptos",
            new PptxColor(82, 92, 108));

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddSmartArtDataBindingSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "WS4 Data Binding Helpers", "Create SmartArt from collections and tree models.");

        var pipeline = new[]
        {
            new { Label = "Intake" },
            new { Label = "Normalize" },
            new { Label = "Validate" },
            new { Label = "Publish" },
        };

        slide.AddSmartArtFromCollection(
            pipeline,
            x => x.Label,
            PptxSmartArtLayoutType.Process,
            new PptxSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 120, 960, 130),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });

        var orgRoots = new[]
        {
            new OrgTreeNode(
                "CEO",
                "Executive",
                new[]
                {
                    new OrgTreeNode("Head of Product", "Product"),
                    new OrgTreeNode(
                        "Head of Engineering",
                        "Engineering",
                        new[]
                        {
                            new OrgTreeNode("Platform", "Platform"),
                            new OrgTreeNode("QA", "Quality"),
                        }),
                }),
        };

        slide.AddOrgChartSmartArtFromTree(
            orgRoots,
            x => x.Children,
            x => $"{x.Title} - {x.Name}",
            x => x.Name,
            new PptxSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 270, 960, 220),
                StylePreset = PptxSmartArtStylePreset.Natural,
                UseRoundedNodes = true,
                ShowConnectors = true,
            });

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddPerCharacterFormattingSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Per-character Text Formatting", "Single textbox with mixed run-level styles.");

        slide.AddTextBox(
            PptxRect.FromPixels(80, 150, 900, 140),
            new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("A") { Color = PptxColor.Red, FontFamily = "Aptos Display", FontSize = 4600 },
                        new PptxTextRun("b") { Color = PptxColor.Black, Bold = true, FontFamily = "Aptos Display", FontSize = 4600 },
                        new PptxTextRun("c") { Color = new PptxColor(128, 0, 128), Italic = true, FontFamily = "Aptos Display", FontSize = 4600 },
                        new PptxTextRun("d") { Color = PptxColor.Black, Underline = true, FontFamily = "Aptos Display", FontSize = 4600 },
                    },
                    Alignment = PptxTextAlignment.Left
                },
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("A: red, b: black + bold, c: purple + italic, d: underline")
                        {
                            Color = new PptxColor(90, 98, 112),
                            FontFamily = "Aptos",
                            FontSize = 1600
                        }
                    }
                }
            },
            new PptxTextBodyOptions
            {
                Anchor = PptxTextAnchor.Middle,
                MarginLeft = 45720,
                MarginTop = 22860,
                MarginRight = 45720,
                MarginBottom = 22860
            },
            "Per Character Text Demo",
            effects: PptxVisualEffectsOptions.Max);

        slide.AddRectangle(
            PptxRect.FromPixels(80, 330, 340, 120),
            new PptxColor(34, 92, 180),
            PptxColor.White,
            effects: PptxVisualEffectsOptions.Max);

        slide.AddTextBox(
            PptxRect.FromPixels(100, 360, 300, 60),
            "MAX FX",
            2400,
            "Aptos Display",
            PptxColor.White);

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddChartSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Charts", "Native PowerPoint chart parts with labels and axes.");
        var data = PptxChartData.Create(
            new[] { "Q1", "Q2", "Q3", "Q4" },
            new PptxChartSeries("Revenue", new[] { 120.0, 145.0, 132.0, 160.0 }),
            new PptxChartSeries("Growth", new[] { 8.0, 12.0, 7.0, 15.0 }));

        slide.AddChart(
            PptxRect.FromPixels(90, 120, 860, 390),
            PptxChartType.ComboColumnLine,
            data,
            chartTitle: "Revenue and Growth",
            options: new PptxChartOptions
            {
                RenderStrategy = PptxChartRenderStrategy.NativePreferred,
                EmbedWorkbookData = true,
                ShowLegend = true,
                ShowDataLabels = true,
                ShowMarkers = true,
                EnableSecondaryAxis = true,
                CategoryAxisTitle = "Quarter",
                ValueAxisTitle = "Revenue",
                SecondaryValueAxisTitle = "Growth %"
            });

        slide.SetTransition(PptxTransitionType.Fade, 350);

        var chartExSlide = CreateSectionSlide(ppt, "ChartEx Native Path", "Map chart running NativePreferred with workbook range bindings.");
        var mapData = PptxChartData.Create(
            new[] { "VN", "TH", "MY", "ID", "PH" },
            new PptxChartSeries("Market Share", new[] { 22.0, 18.0, 14.0, 26.0, 20.0 }));

        chartExSlide.AddChart(
            PptxRect.FromPixels(90, 120, 860, 390),
            PptxChartType.Map,
            mapData,
            chartTitle: "Regional Share",
            options: new PptxChartOptions
            {
                RenderStrategy = PptxChartRenderStrategy.NativePreferred,
                EmbedWorkbookData = true,
                ShowLegend = true,
                ShowDataLabels = true,
                ShowLabelCategoryName = true,
            });

        chartExSlide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddPictureSlides(PptxDocument ppt)
    {
        var imageBytes = DemoAssets.LoadTestImageBytes();
        var imageDataUri = $"data:image/png;base64,{Convert.ToBase64String(imageBytes)}";

        var overview = CreateSectionSlide(ppt, "Pictures", "Path, Base64, byte[], stream and compatibility notes.");
        overview.AddTextBox(PptxRect.FromPixels(60, 110, 960, 40), "Path and stream based insertion with crop, rotation and effects.", 1600, "Calibri", Ink);
        overview.AddTextBox(PptxRect.FromPixels(60, 160, 960, 40), "Accessibility metadata: alt text, title and description.", 1600, "Calibri", Ink);
        overview.AddTextBox(PptxRect.FromPixels(60, 210, 960, 40), "Compatibility review for SVG, HEIC, AVIF and WEBP.", 1600, "Calibri", Ink);
        overview.SetTransition(PptxTransitionType.Fade, 350);

        using var stream = new MemoryStream(imageBytes, writable: false);
        var detail = CreateSectionSlide(ppt, "Image Input APIs", "Three equivalent insertion paths with different effects.");
        detail.AddTextBox(PptxRect.FromPixels(60, 95, 300, 30), "Base64", 1500, "Calibri", Ink)
            .AddTextBox(PptxRect.FromPixels(420, 95, 300, 30), "byte[]", 1500, "Calibri", Ink)
            .AddTextBox(PptxRect.FromPixels(780, 95, 300, 30), "Stream", 1500, "Calibri", Ink)
            .AddImageFromBase64(
                PptxRect.FromPixels(60, 130, 280, 280),
                imageDataUri,
                options: new PptxPictureOptions
                {
                    BorderColor = Accent,
                    BorderWidthEmu = 12700,
                    TransparencyPercent = 25000,
                    EnableShadow = true,
                    AltText = "Base64 image demo",
                    Description = "Inserted from Base64 with transparency and shadow",
                    Effects = PptxVisualEffectsOptions.Max
                })
            .AddImage(
                PptxRect.FromPixels(420, 130, 280, 280),
                imageBytes,
                ".png",
                new PptxPictureOptions
                {
                    BorderColor = new PptxColor(50, 150, 80),
                    BorderWidthEmu = 12700,
                    RotationDegrees = 15,
                    HorizontalFlip = true,
                    EnableReflection = true,
                    BrightnessOffset = 15,
                    ContrastOffset = 20,
                    AltText = "Byte array image demo",
                    Description = "Inserted from byte[] with rotate, flip, reflection, brightness, and contrast"
                })
            .AddImage(
                PptxRect.FromPixels(780, 130, 280, 280),
                stream,
                ".png",
                new PptxPictureOptions
                {
                    BorderColor = new PptxColor(180, 70, 30),
                    BorderWidthEmu = 12700,
                    CropLeft = 12000,
                    CropTop = 8000,
                    CropRight = 12000,
                    CropBottom = 8000,
                    VerticalFlip = true,
                    GrayscalePercent = 100000,
                    AltText = "Stream image demo",
                    Description = "Inserted from Stream with crop, flip, and grayscale"
                })
            .SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddTemplateBindingSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Template Binding", "Placeholder tokens split across multiple runs are resolved during bind.");

        slide.AddTextBox(
            PptxRect.FromPixels(60, 130, 900, 90),
            new[]
            {
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Customer: ") { FontFamily = "Aptos", FontSize = 1800, Color = Ink },
                        new PptxTextRun("{{cust") { Bold = true, FontFamily = "Aptos", FontSize = 1800, Color = Accent },
                        new PptxTextRun("omer.name}}") { Italic = true, FontFamily = "Aptos", FontSize = 1800, Color = Accent },
                    }
                },
                new PptxParagraph
                {
                    Runs = new[]
                    {
                        new PptxTextRun("Status: ") { FontFamily = "Aptos", FontSize = 1800, Color = Ink },
                        new PptxTextRun("{{#if flags.appr") { FontFamily = "Aptos", FontSize = 1800, Color = Ink },
                        new PptxTextRun("oved}}Approved{{/if}}") { Bold = true, FontFamily = "Aptos", FontSize = 1800, Color = new PptxColor(50, 150, 80) },
                    }
                }
            },
            new PptxTextBodyOptions { MarginLeft = 45720, MarginTop = 22860, MarginRight = 45720, MarginBottom = 22860 },
            "Template Binding Demo");

        slide.AddTextBox(
            PptxRect.FromPixels(60, 280, 360, 70),
            new[] { PptxParagraph.FromText("{{#each highlights}}{{title}} - {{value}}{{/each}}", 1800, "Aptos", Ink) },
            name: "Repeated Highlight");

        slide.AddTable(PptxRect.FromPixels(470, 250, 420, 170), 2, 2, name: "Team Summary");
        slide.SetTableCellText("Team Summary", 0, 0, "Member");
        slide.SetTableCellText("Team Summary", 0, 1, "Score");
        slide.SetTableCellText("Team Summary", 1, 0, "{{#each team}}{{name}}{{/each}}");
        slide.SetTableCellText("Team Summary", 1, 1, "{{#each team}}{{score}}{{/each}}");

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddRepeatedTeamSlides(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Team Member", "This template slide is duplicated once per team item during BindTemplate.");
        slide.AddTextBox(
            PptxRect.FromPixels(10, 10, 10, 10),
            new[] { PptxParagraph.FromText("{{#each team}}{{/each}}", 1200, "Aptos", Ink) },
            name: "Team Slide Repeat Marker");
        slide.AddTextBox(PptxRect.FromPixels(60, 140, 900, 70), "Name: {{name}}", 2200, "Aptos Display", Ink);
        slide.AddTextBox(PptxRect.FromPixels(60, 220, 900, 50), "Role: {{role}}", 1800, "Aptos", Ink);
        slide.AddTextBox(PptxRect.FromPixels(60, 290, 900, 50), "Score: {{score}}", 1800, "Consolas", Accent);
        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddNativeSmartArtSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Native SmartArt (Phase 4)", "Open XML diagram parts — Process, List, Hierarchy.");

        // Process layout
        slide.AddNativeSmartArt(
            new[] { "Collect", "Validate", "Transform", "Publish" },
            PptxSmartArtLayoutType.Process,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 130, 960, 160),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });

        // List layout
        slide.AddNativeSmartArt(
            new[] { "Reliability", "Performance", "Security" },
            PptxSmartArtLayoutType.List,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(60, 310, 450, 180),
            });

        // Hierarchy layout (org chart)
        slide.AddNativeOrgChartSmartArtFromTree(
            new[] { new OrgTreeNode("CEO", "Executive", new[]
            {
                new OrgTreeNode("Engineering", "Lead"),
                new OrgTreeNode("Product", "Lead"),
            }) },
            x => x.Children,
            x => x.Name,
            options: new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(530, 310, 490, 180),
            });

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static void AddNativeSmartArtFamiliesSlide(PptxDocument ppt)
    {
        var slide = CreateSectionSlide(ppt, "Native SmartArt Families", "Cycle, Matrix, Relationship, Pyramid.");

        slide.AddNativeSmartArt(
            new[] { "Plan", "Build", "Run", "Learn" },
            PptxSmartArtLayoutType.Cycle,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(50, 120, 460, 150),
                StylePreset = PptxSmartArtStylePreset.Natural,
            });

        slide.AddNativeSmartArt(
            new[] { "Strengths", "Weaknesses", "Opportunities", "Risks" },
            PptxSmartArtLayoutType.Matrix,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(530, 120, 460, 150),
                StylePreset = PptxSmartArtStylePreset.Professional,
            });

        slide.AddNativeSmartArt(
            new[] { "Input", "Mapping", "Outcome" },
            PptxSmartArtLayoutType.Relationship,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(50, 310, 460, 150),
                StylePreset = PptxSmartArtStylePreset.Contrast,
            });

        slide.AddNativeSmartArt(
            new[] { "Base", "Middle", "Top" },
            PptxSmartArtLayoutType.Pyramid,
            new PptxNativeSmartArtOptions
            {
                Bounds = PptxRect.FromPixels(530, 310, 460, 150),
            });

        slide.SetTransition(PptxTransitionType.Fade, 350);
    }

    private static PptxSlide CreateSectionSlide(PptxDocument ppt, string title, string? subtitle)
    {
        var slide = ppt.AddSlide("Section Layout").SetSolidBackground(PptxColor.White);
        slide.AddTextBox(PptxRect.FromPixels(60, 30, 1000, 60), title, 2800, "Calibri", Ink);

        if (!string.IsNullOrWhiteSpace(subtitle))
        {
            slide.AddTextBox(PptxRect.FromPixels(60, 78, 1000, 36), subtitle, 1500, "Calibri", new PptxColor(98, 108, 122));
        }

        return slide;
    }

    private sealed record OrgTreeNode(string Name, string Title, IReadOnlyList<OrgTreeNode>? Children = null);
}