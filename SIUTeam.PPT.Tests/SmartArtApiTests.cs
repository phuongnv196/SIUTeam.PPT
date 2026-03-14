using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class SmartArtApiTests
{
    [Fact]
    public void AddSmartArtFromCollectionCreatesProcessFromRecords()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-data-collection-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                var steps = new[]
                {
                    new PipelineStep("Collect"),
                    new PipelineStep("Transform"),
                    new PipelineStep("Publish"),
                };

                slide.AddSmartArtFromCollection(
                    steps,
                    x => x.Name ?? string.Empty,
                    PptxSmartArtLayoutType.Process,
                    new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(70, 120, 900, 200),
                    });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var roundedNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(3, roundedNodes.Count);
            Assert.Equal(2, connectors.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddSmartArtFromCollectionSupportsMissingAndLongText()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-data-labels-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                var items = new[]
                {
                    new PipelineStep(null),
                    new PipelineStep(new string('X', 180)),
                    new PipelineStep("Done"),
                };

                slide.AddSmartArtFromCollection(
                    items,
                    x => x.Name ?? string.Empty,
                    PptxSmartArtLayoutType.List,
                    new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(70, 120, 920, 220),
                        UseRoundedNodes = false,
                    });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var rectNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.Rectangle)
                .ToList();

            Assert.Equal(3, rectNodes.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddOrgChartSmartArtFromParentChildCreatesHierarchy()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-data-parent-child-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                var employees = new[]
                {
                    new OrgEmployee("ceo", null, "CEO"),
                    new OrgEmployee("eng", "ceo", "Engineering"),
                    new OrgEmployee("ops", "ceo", "Operations"),
                };

                slide.AddOrgChartSmartArtFromParentChild(
                    employees,
                    x => x.Id,
                    x => x.ParentId,
                    x => x.Name,
                    new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(70, 80, 940, 320),
                    });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var nodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(3, nodes.Count);
            Assert.Equal(2, connectors.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddOrgChartSmartArtFromTreeSupportsDeepHierarchy()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-data-tree-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                var roots = new[]
                {
                    new OrgTreeNode("n1", "CEO", new[]
                    {
                        new OrgTreeNode("n2", "VP", new[]
                        {
                            new OrgTreeNode("n3", "Director", new[]
                            {
                                new OrgTreeNode("n4", "Lead"),
                            }),
                        }),
                    }),
                };

                slide.AddOrgChartSmartArtFromTree(
                    roots,
                    x => x.Children,
                    x => x.Label,
                    x => x.Id,
                    new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(60, 70, 940, 430),
                    });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var nodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(4, nodes.Count);
            Assert.Equal(3, connectors.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void SmartArtDataHelpersThrowForEmptySources()
    {
        using var ppt = PptxDocument.Create(IOPath.Combine(IOPath.GetTempPath(), $"smartart-empty-{Guid.NewGuid():N}.pptx"));
        var slide = ppt.AddSlide();

        Assert.Throws<ArgumentException>(() =>
            slide.AddSmartArtFromCollection(Array.Empty<PipelineStep>(), x => x.Name ?? string.Empty));

        Assert.Throws<ArgumentException>(() =>
            slide.AddOrgChartSmartArtFromTree(
                Array.Empty<OrgTreeNode>(),
                x => x.Children,
                x => x.Label,
                x => x.Id));
    }

    [Fact]
    public void AddSmartArtProcessCreatesNodeShapesAndConnectors()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-process-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddSmartArt(
                    new[] { "Collect", "Validate", "Transform", "Publish" },
                    new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(60, 100, 960, 220),
                        ShowConnectors = true,
                    });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var shapes = slidePart.Slide!.Descendants<P.Shape>().ToList();

            var roundedRectNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectorLines = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(4, roundedRectNodes.Count);
            Assert.Equal(3, connectorLines.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddSmartArtListCanSuppressConnectors()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-list-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var definition = new PptxSmartArtDefinition
                {
                    LayoutType = PptxSmartArtLayoutType.List,
                    Nodes = new[]
                    {
                        new PptxSmartArtNode { Id = "n1", Text = "Plan" },
                        new PptxSmartArtNode { Id = "n2", Text = "Build" },
                        new PptxSmartArtNode { Id = "n3", Text = "Ship" },
                    }
                };

                ppt.AddSlide()
                    .AddSmartArt(definition, new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(80, 140, 860, 180),
                        ShowConnectors = false,
                        UseRoundedNodes = false,
                    });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var rectNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Rectangle)
                .ToList();
            var lineNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(3, rectNodes.Count);
            Assert.Empty(lineNodes);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddSmartArtProcessStylePresetAppliesNodePaletteAndConnectorStyle()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-style-preset-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddSmartArt(
                    new[] { "Collect", "Validate", "Transform", "Publish" },
                    new PptxSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(60, 100, 960, 220),
                        ShowConnectors = true,
                        StylePreset = PptxSmartArtStylePreset.Natural,
                    });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var shapes = slidePart.Slide!.Descendants<P.Shape>().ToList();

            var roundedRectNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.RoundRectangle)
                .OrderBy(x => x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value ?? 0U)
                .ToList();

            var connectorLines = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.Line)
                .OrderBy(x => x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value ?? 0U)
                .ToList();

            Assert.Equal(4, roundedRectNodes.Count);
            Assert.Equal(3, connectorLines.Count);

            var firstNodeHex = roundedRectNodes[0]
                .ShapeProperties?
                .GetFirstChild<A.SolidFill>()?
                .GetFirstChild<A.RgbColorModelHex>()?
                .Val?
                .Value;
            var secondNodeHex = roundedRectNodes[1]
                .ShapeProperties?
                .GetFirstChild<A.SolidFill>()?
                .GetFirstChild<A.RgbColorModelHex>()?
                .Val?
                .Value;

            Assert.Equal("E6F5EA", firstNodeHex);
            Assert.Equal("D1EAD6", secondNodeHex);

            var firstConnectorOutline = connectorLines[0].ShapeProperties?.GetFirstChild<A.Outline>();
            Assert.NotNull(firstConnectorOutline);
            Assert.Equal(19050, firstConnectorOutline!.Width?.Value);
            Assert.Equal(A.PresetLineDashValues.LargeDash, firstConnectorOutline.GetFirstChild<A.PresetDash>()?.Val?.Value);
            Assert.Equal(A.LineEndValues.Stealth, firstConnectorOutline.GetFirstChild<A.TailEnd>()?.Type?.Value);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddSmartArtPyramidCreatesTieredShapes()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("smartart-pyramid");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();

                var definition = new PptxSmartArtDefinition
                {
                    LayoutType = PptxSmartArtLayoutType.Pyramid,
                    Nodes = new[]
                    {
                        new PptxSmartArtNode { Id = "n1", Text = "Vision" },
                        new PptxSmartArtNode { Id = "n2", Text = "Product", ParentId = "n1" },
                        new PptxSmartArtNode { Id = "n3", Text = "Operations", ParentId = "n1" },
                        new PptxSmartArtNode { Id = "n4", Text = "Engineering", ParentId = "n2" },
                    }
                };

                slide.AddSmartArt(definition);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var nodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();

            Assert.Equal(4, nodes.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ConvertShapesToSmartArtReplacesLinearSourceShapes()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-convert-linear-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddShape(PptxRect.FromPixels(90, 120, 180, 80), PptxShapeType.Rectangle, text: "Collect")
                    .AddShape(PptxRect.FromPixels(330, 120, 180, 80), PptxShapeType.Rectangle, text: "Validate")
                    .AddShape(PptxRect.FromPixels(570, 120, 180, 80), PptxShapeType.Rectangle, text: "Publish");

                var sourceNames = slide.GetShapeNames().Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase)).ToArray();

                slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
                {
                    SourceShapeNames = sourceNames,
                    AutoDetectLayout = true,
                });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();

            var roundedNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();
            var remainingPlainRectangles = shapes
                .Where(x => x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value?.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase) == true)
                .ToList();

            Assert.Equal(3, roundedNodes.Count);
            Assert.Empty(remainingPlainRectangles);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ConvertShapesToSmartArtThrowsUnsupportedTopologyForVerticalStack()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-convert-unsupported-{Guid.NewGuid():N}.pptx");

        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();

            slide.AddShape(PptxRect.FromPixels(130, 110, 220, 80), PptxShapeType.Rectangle, text: "North")
                .AddShape(PptxRect.FromPixels(130, 260, 220, 80), PptxShapeType.Rectangle, text: "South");

            var names = slide.GetShapeNames().Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase)).ToArray();

            var ex = Assert.Throws<PptxSmartArtConversionException>(() =>
                slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
                {
                    SourceShapeNames = names,
                    AutoDetectLayout = true,
                }));

            Assert.Equal(PptxSmartArtConvertCode.UnsupportedTopology, ex.Code);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ConvertShapesToSmartArtDetectsHierarchyTopology()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-convert-hierarchy-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddShape(PptxRect.FromPixels(380, 70, 220, 80), PptxShapeType.Rectangle, text: "CEO")
                    .AddShape(PptxRect.FromPixels(180, 240, 220, 80), PptxShapeType.Rectangle, text: "Engineering")
                    .AddShape(PptxRect.FromPixels(580, 240, 220, 80), PptxShapeType.Rectangle, text: "Operations");

                var names = slide.GetShapeNames().Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase)).ToArray();

                slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
                {
                    SourceShapeNames = names,
                    AutoDetectLayout = true,
                });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var roundedNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(3, roundedNodes.Count);
            Assert.Equal(2, connectors.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ConvertShapesToSmartArtDetectsCycleTopology()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-convert-cycle-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddShape(PptxRect.FromPixels(430, 70, 160, 70), PptxShapeType.Rectangle, text: "Plan")
                    .AddShape(PptxRect.FromPixels(700, 230, 160, 70), PptxShapeType.Rectangle, text: "Build")
                    .AddShape(PptxRect.FromPixels(430, 390, 160, 70), PptxShapeType.Rectangle, text: "Measure")
                    .AddShape(PptxRect.FromPixels(160, 230, 160, 70), PptxShapeType.Rectangle, text: "Learn");

                var names = slide.GetShapeNames().Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase)).ToArray();

                slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
                {
                    SourceShapeNames = names,
                    AutoDetectLayout = true,
                });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var roundedNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(4, roundedNodes.Count);
            Assert.Equal(4, connectors.Count);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ConvertShapesToSmartArtDetectsMatrixTopology()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-convert-matrix-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddShape(PptxRect.FromPixels(180, 130, 210, 90), PptxShapeType.Rectangle, text: "Q1")
                    .AddShape(PptxRect.FromPixels(520, 130, 210, 90), PptxShapeType.Rectangle, text: "Q2")
                    .AddShape(PptxRect.FromPixels(180, 290, 210, 90), PptxShapeType.Rectangle, text: "Q3")
                    .AddShape(PptxRect.FromPixels(520, 290, 210, 90), PptxShapeType.Rectangle, text: "Q4");

                var names = slide.GetShapeNames().Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase)).ToArray();

                slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
                {
                    SourceShapeNames = names,
                    AutoDetectLayout = true,
                });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var roundedNodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(4, roundedNodes.Count);
            Assert.Empty(connectors);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void ConvertShapesToSmartArtDetectsPyramidTopology()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"smartart-convert-pyramid-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddShape(PptxRect.FromPixels(430, 90, 180, 70), PptxShapeType.Rectangle, text: "Vision")
                    .AddShape(PptxRect.FromPixels(300, 210, 180, 70), PptxShapeType.Rectangle, text: "Product")
                    .AddShape(PptxRect.FromPixels(560, 210, 180, 70), PptxShapeType.Rectangle, text: "Operations")
                    .AddShape(PptxRect.FromPixels(170, 330, 180, 70), PptxShapeType.Rectangle, text: "Eng")
                    .AddShape(PptxRect.FromPixels(430, 330, 180, 70), PptxShapeType.Rectangle, text: "QA")
                    .AddShape(PptxRect.FromPixels(690, 330, 180, 70), PptxShapeType.Rectangle, text: "Support");

                var names = slide.GetShapeNames().Where(x => x.StartsWith("Rectangle ", StringComparison.OrdinalIgnoreCase)).ToArray();

                slide.ConvertShapesToSmartArt(new PptxShapeToSmartArtOptions
                {
                    SourceShapeNames = names,
                    AutoDetectLayout = true,
                });

                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<P.Shape>().ToList();
            var nodes = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.RoundRectangle)
                .ToList();
            var connectors = shapes
                .Where(x => x.ShapeProperties?.GetFirstChild<DocumentFormat.OpenXml.Drawing.PresetGeometry>()?.Preset?.Value == DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Line)
                .ToList();

            Assert.Equal(6, nodes.Count);
            Assert.True(connectors.Count >= 5);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    private sealed record PipelineStep(string? Name);

    private sealed record OrgEmployee(string Id, string? ParentId, string Name);

    private sealed record OrgTreeNode(string Id, string Label, IReadOnlyList<OrgTreeNode>? Children = null);
}
