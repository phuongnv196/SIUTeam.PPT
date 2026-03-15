using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;
using System.Xml.Linq;

namespace SIUTeam.PPT.Tests;

/// <summary>
/// API and package-validity tests for the Phase 4 native SmartArt path
/// (Open XML diagram parts).
/// </summary>
public class NativeSmartArtApiTests
{
    // ────────────────────────────────────────────────────────────────────────
    // WS1 — Infrastructure: graphicFrame + 5 diagram parts
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_CreatesGraphicFrameNotShape()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-frame");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Alpha", "Beta", "Gamma" },
                    PptxSmartArtLayoutType.Process);
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var slidePart = doc.PresentationPart!.SlideParts.Single();
            var frames = slidePart.Slide!.Descendants<P.GraphicFrame>().ToList();
            var shapes = slidePart.Slide.Descendants<P.Shape>().ToList();

            Assert.Single(frames);
            Assert.Empty(shapes);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_HasFiveDiagramPartRelationshipsOnSlidePart()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-parts");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "A", "B" },
                    PptxSmartArtLayoutType.List);
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var slidePart = doc.PresentationPart!.SlideParts.Single();

            Assert.Single(slidePart.DiagramDataParts);
            Assert.Single(slidePart.DiagramLayoutDefinitionParts);
            Assert.Single(slidePart.DiagramColorsParts);
            Assert.Single(slidePart.DiagramStyleParts);
            Assert.Single(slidePart.DiagramPersistLayoutParts);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_HasPersistLayoutPartInsideDataPart()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-persist");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Step 1", "Step 2" });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var slidePart = doc.PresentationPart!.SlideParts.Single();
            var persistParts = slidePart.DiagramPersistLayoutParts.ToList();

            Assert.Single(persistParts);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS1 — Package validity for all 6 layout types
    // ────────────────────────────────────────────────────────────────────────

    [Theory]
    [InlineData(PptxSmartArtLayoutType.List)]
    [InlineData(PptxSmartArtLayoutType.Process)]
    [InlineData(PptxSmartArtLayoutType.Hierarchy)]
    [InlineData(PptxSmartArtLayoutType.Cycle)]
    [InlineData(PptxSmartArtLayoutType.Matrix)]
    [InlineData(PptxSmartArtLayoutType.Relationship)]
    [InlineData(PptxSmartArtLayoutType.Pyramid)]
    public void AddNativeSmartArt_AllLayoutTypes_PassPackageValidator(PptxSmartArtLayoutType layout)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"native-smartart-{layout.ToString().ToLowerInvariant()}");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Node 1", "Node 2", "Node 3" },
                    layout);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Theory]
    [InlineData(PptxSmartArtStylePreset.None)]
    [InlineData(PptxSmartArtStylePreset.Professional)]
    [InlineData(PptxSmartArtStylePreset.Natural)]
    [InlineData(PptxSmartArtStylePreset.Contrast)]
    public void AddNativeSmartArt_AllStylePresets_PassPackageValidator(PptxSmartArtStylePreset preset)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"native-smartart-style-{preset.ToString().ToLowerInvariant()}");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "X", "Y", "Z" },
                    PptxSmartArtLayoutType.Process,
                    new PptxNativeSmartArtOptions { StylePreset = preset });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS2 — List and Process layouts
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_ListWithFiveItems_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-list5");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "A", "B", "C", "D", "E" },
                    PptxSmartArtLayoutType.List);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_ProcessWithSingleItem_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-process1");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Only Step" },
                    PptxSmartArtLayoutType.Process);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS3 — Hierarchy layout
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_HierarchyLayout_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-hierarchy");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "CEO", "CTO", "CFO" },
                    PptxSmartArtLayoutType.Hierarchy);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS3 — Full definition with parent-child edges
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_Definition_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-definition");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var definition = new PptxSmartArtDefinition
                {
                    LayoutType = PptxSmartArtLayoutType.Hierarchy,
                    Nodes = new List<PptxSmartArtNode>
                    {
                        new PptxSmartArtNode { Id = "root", Text = "CEO" },
                        new PptxSmartArtNode { Id = "eng",  Text = "Engineering", ParentId = "root" },
                        new PptxSmartArtNode { Id = "ops",  Text = "Operations",  ParentId = "root" },
                    },
                };

                ppt.AddSlide().AddNativeSmartArt(definition);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_HierarchyDefinition_EncodesParentChildConnections()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-hierarchy-cxn");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var definition = new PptxSmartArtDefinition
                {
                    LayoutType = PptxSmartArtLayoutType.Hierarchy,
                    Nodes = new List<PptxSmartArtNode>
                    {
                        new PptxSmartArtNode { Id = "root", Text = "CEO" },
                        new PptxSmartArtNode { Id = "eng", Text = "Engineering", ParentId = "root" },
                        new PptxSmartArtNode { Id = "ops", Text = "Operations", ParentId = "root" },
                    },
                };

                ppt.AddSlide().AddNativeSmartArt(definition);
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var dataPart = doc.PresentationPart!.SlideParts.Single().DiagramDataParts.Single();
            using var stream = dataPart.GetStream();
            var xml = XDocument.Load(stream);

            XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";

            var nodeIdsByText = xml
                .Descendants(dgm + "pt")
                .Where(x => (string?)x.Attribute("type") == "node")
                .Select(x => new
                {
                    ModelId = (string?)x.Attribute("modelId"),
                    Text = (string?)x.Descendants(a + "t").FirstOrDefault(),
                })
                .ToDictionary(x => x.Text!, x => x.ModelId!, StringComparer.Ordinal);

            var connections = xml
                .Descendants(dgm + "cxn")
                .Where(x => (string?)x.Attribute("type") == "parOf")
                .Select(x => new
                {
                    SrcId = (string?)x.Attribute("srcId"),
                    DestId = (string?)x.Attribute("destId"),
                })
                .ToList();

            var rootId = nodeIdsByText["CEO"];
            var engineeringId = nodeIdsByText["Engineering"];
            var operationsId = nodeIdsByText["Operations"];

            Assert.Contains(connections, x => x.SrcId != rootId && x.DestId == rootId);
            Assert.Contains(connections, x => x.SrcId == rootId && x.DestId == engineeringId);
            Assert.Contains(connections, x => x.SrcId == rootId && x.DestId == operationsId);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS4 — Other layout types (Cycle, Matrix, Pyramid, Relationship)
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_CycleLayout_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-cycle");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Plan", "Do", "Check", "Act" },
                    PptxSmartArtLayoutType.Cycle);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_MatrixLayout_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-matrix");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    PptxSmartArtLayoutType.Matrix);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_PyramidLayout_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-pyramid");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Foundation", "Core", "Peak" },
                    PptxSmartArtLayoutType.Pyramid);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS5 — Data binding helpers
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArtFromCollection_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-collection");
        try
        {
            var items = new[]
            {
                new NativeTestStep("Ingest"),
                new NativeTestStep("Transform"),
                new NativeTestStep("Publish"),
            };

            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArtFromCollection(
                    items,
                    x => x.Name,
                    PptxSmartArtLayoutType.Process);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArtFromCollection_SupportsMissingAndLongText()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-collection-labels");
        try
        {
            var items = new[]
            {
                new NativeTestStep(string.Empty),
                new NativeTestStep(new string('X', 180)),
                new NativeTestStep("Done"),
            };

            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArtFromCollection(
                    items,
                    x => x.Name,
                    PptxSmartArtLayoutType.Process);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeOrgChartSmartArtFromParentChild_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-parentchild");
        try
        {
            var employees = new[]
            {
                new NativeTestEmployee("ceo",  null,  "CEO"),
                new NativeTestEmployee("eng",  "ceo", "Engineering"),
                new NativeTestEmployee("ops",  "ceo", "Operations"),
            };

            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeOrgChartSmartArtFromParentChild(
                    employees,
                    x => x.Id,
                    x => x.ParentId,
                    x => x.Name);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeOrgChartSmartArtFromTree_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-tree");
        try
        {
            var roots = new[]
            {
                new NativeTestTreeNode("CEO", new[]
                {
                    new NativeTestTreeNode("Engineering"),
                    new NativeTestTreeNode("Product"),
                }),
            };

            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeOrgChartSmartArtFromTree(
                    roots,
                    x => x.Children,
                    x => x.Name);
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS6 — Multiple native SmartArt on same slide
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_TwoOnSameSlide_BothFramesPresentAndPackageValid()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-double");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddNativeSmartArt(
                    new[] { "A", "B", "C" },
                    PptxSmartArtLayoutType.List,
                    new PptxNativeSmartArtOptions { Bounds = PptxRect.FromPixels(60, 130, 400, 160) });
                slide.AddNativeSmartArt(
                    new[] { "X", "Y", "Z" },
                    PptxSmartArtLayoutType.Process,
                    new PptxNativeSmartArtOptions { Bounds = PptxRect.FromPixels(530, 130, 400, 160) });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);

            using var doc = PresentationDocument.Open(filePath, false);
            var slidePart = doc.PresentationPart!.SlideParts.Single();
            var frames = slidePart.Slide!.Descendants<P.GraphicFrame>().ToList();

            Assert.Equal(2, frames.Count);
            Assert.Equal(2, slidePart.DiagramDataParts.Count());
            Assert.Equal(2, slidePart.DiagramLayoutDefinitionParts.Count());
            Assert.Equal(2, slidePart.DiagramColorsParts.Count());
            Assert.Equal(2, slidePart.DiagramStyleParts.Count());
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_Process100Nodes_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-process100");
        try
        {
            var items = Enumerable.Range(1, 100).Select(i => $"Step {i}").ToArray();

            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    items,
                    PptxSmartArtLayoutType.Process,
                    new PptxNativeSmartArtOptions
                    {
                        Bounds = PptxRect.FromPixels(40, 90, 1180, 240),
                        StylePreset = PptxSmartArtStylePreset.Professional,
                    });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS6 — Argument validation
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_NullItems_ThrowsArgumentNullException()
    {
        using var ppt = PptxDocument.Create(IOPath.GetTempFileName().Replace(".tmp", ".pptx"));
        var slide = ppt.AddSlide();
        Assert.Throws<ArgumentNullException>(() => slide.AddNativeSmartArt((IEnumerable<string>)null!));
    }

    [Fact]
    public void AddNativeSmartArt_EmptyItems_ThrowsArgumentException()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-empty");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();
            Assert.Throws<ArgumentException>(() => slide.AddNativeSmartArt(Array.Empty<string>()));
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArtFromCollection_NonListOrProcessLayout_ThrowsArgumentException()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-collection-layout");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();
            Assert.Throws<ArgumentException>(() =>
                slide.AddNativeSmartArtFromCollection(
                    new[] { "A" },
                    x => x,
                    PptxSmartArtLayoutType.Hierarchy));
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeOrgChartSmartArtFromParentChild_DuplicateId_ThrowsArgumentException()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-dupid");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();
            var employees = new[]
            {
                new NativeTestEmployee("dup", null, "One"),
                new NativeTestEmployee("dup", null, "Two"),
            };
            Assert.Throws<ArgumentException>(() =>
                slide.AddNativeOrgChartSmartArtFromParentChild(employees, x => x.Id, x => x.ParentId, x => x.Name));
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_DefinitionWithDuplicateNodeIds_ThrowsArgumentException()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-definition-dupid");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();

            var definition = new PptxSmartArtDefinition
            {
                LayoutType = PptxSmartArtLayoutType.Process,
                Nodes = new[]
                {
                    new PptxSmartArtNode { Id = "n1", Text = "A" },
                    new PptxSmartArtNode { Id = "n1", Text = "B" },
                },
            };

            Assert.Throws<ArgumentException>(() => slide.AddNativeSmartArt(definition));
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_HierarchyDefinitionWithMissingParent_ThrowsArgumentException()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-missing-parent");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();

            var definition = new PptxSmartArtDefinition
            {
                LayoutType = PptxSmartArtLayoutType.Hierarchy,
                Nodes = new[]
                {
                    new PptxSmartArtNode { Id = "root", Text = "CEO" },
                    new PptxSmartArtNode { Id = "eng", Text = "Engineering", ParentId = "missing" },
                },
            };

            Assert.Throws<ArgumentException>(() => slide.AddNativeSmartArt(definition));
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // WS6 — URN override option
    // ────────────────────────────────────────────────────────────────────────

    [Fact]
    public void AddNativeSmartArt_WithUrnOverrides_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-urn-override");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Item A", "Item B" },
                    PptxSmartArtLayoutType.List,
                    new PptxNativeSmartArtOptions
                    {
                        LayoutUrnOverride = "urn:microsoft.com/office/officeart/2005/8/layout/list1",
                        ColorsUrnOverride = "urn:microsoft.com/office/officeart/2005/8/colors/colorful1",
                        QuickStyleUrnOverride = "urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1",
                    });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_WithVList5LayoutUrnOverride_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-vlist5");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddNativeSmartArt(
                    new[] { "Item A", "Item B", "Item C" },
                    PptxSmartArtLayoutType.List,
                    new PptxNativeSmartArtOptions
                    {
                        LayoutUrnOverride = "urn:microsoft.com/office/officeart/2005/8/layout/vList5",
                        StylePreset = PptxSmartArtStylePreset.Natural,
                    });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    [Fact]
    public void AddNativeSmartArt_WithHierarchy1LayoutUrnOverride_PassPackageValidator()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("native-smartart-hierarchy1");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var definition = new PptxSmartArtDefinition
                {
                    LayoutType = PptxSmartArtLayoutType.Hierarchy,
                    Nodes = new[]
                    {
                        new PptxSmartArtNode { Id = "root", Text = "CEO" },
                        new PptxSmartArtNode { Id = "eng", Text = "Engineering", ParentId = "root" },
                        new PptxSmartArtNode { Id = "ops", Text = "Operations", ParentId = "root" },
                    },
                };

                ppt.AddSlide().AddNativeSmartArt(
                    definition,
                    new PptxNativeSmartArtOptions
                    {
                        LayoutUrnOverride = "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1",
                        StylePreset = PptxSmartArtStylePreset.Professional,
                    });
                ppt.Save();
            }

            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally { if (File.Exists(filePath)) File.Delete(filePath); }
    }

    // ────────────────────────────────────────────────────────────────────────
    // Test helper records
    // ────────────────────────────────────────────────────────────────────────

    private sealed record NativeTestStep(string Name);
    private sealed record NativeTestEmployee(string Id, string? ParentId, string Name);
    private sealed record NativeTestTreeNode(string Name, NativeTestTreeNode[]? Children = null);
}
