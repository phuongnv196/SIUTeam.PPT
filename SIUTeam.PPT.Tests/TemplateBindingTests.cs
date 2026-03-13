using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using DrawText = DocumentFormat.OpenXml.Drawing.Text;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class TemplateBindingTests
{
    // ── Basic resolution ──────────────────────────────────────────────────────

    [Fact]
    public void BindTemplate_ResolvesPlaceholders_WithAnonymousObject()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-anon");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide()
                   .AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Hello, {{name}}!")
                   .AddTextBox(PptxRect.FromPixels(50, 150, 400, 80), "Role: {{role}}");

                ppt.BindTemplate(new { name = "Alice", role = "Engineer" });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Alice", allText);
            Assert.Contains("Engineer", allText);
            Assert.DoesNotContain("{{", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_ResolvesPlaceholders_WithStringDictionary()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-dict");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide()
                   .AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "{{greeting}} world");

                ppt.BindTemplate(
                    new Dictionary<string, string> { ["greeting"] = "hello" },
                    new PptxTemplateBindOptions { StrictMode = false });
                ppt.Save();
            }

            Assert.Contains("hello world", ReadAllText(filePath));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_MultipleSlides_AllResolved()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-multislide");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Slide 1: {{title}}");
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Slide 2: {{title}}");

                ppt.BindTemplate(new { title = "OpenXML" });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Equal(2, CountOccurrences(allText, "OpenXML"));
            Assert.DoesNotContain("{{title}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_ResolvesDottedPath_WithNestedAnonymousObject()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-dotted-anon");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide()
                   .AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Customer: {{customer.name}}")
                   .AddTextBox(PptxRect.FromPixels(50, 150, 400, 80), "City: {{customer.address.city}}");

                ppt.BindTemplate(new
                {
                    customer = new
                    {
                        name = "Contoso",
                        address = new { city = "Hanoi" }
                    }
                });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Contoso", allText);
            Assert.Contains("Hanoi", allText);
            Assert.DoesNotContain("{{customer.name}}", allText);
            Assert.DoesNotContain("{{customer.address.city}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_ResolvesDottedPath_WithNestedObjectDictionary()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-dotted-dict");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide()
                   .AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Owner: {{account.owner.name}}");

                ppt.BindTemplate(
                    new Dictionary<string, object?>
                    {
                        ["account"] = new Dictionary<string, object?>
                        {
                            ["owner"] = new Dictionary<string, object?>
                            {
                                ["name"] = "SIU Team"
                            }
                        }
                    },
                    new PptxTemplateBindOptions { StrictMode = false });
                ppt.Save();
            }

            Assert.Contains("Owner: SIU Team", ReadAllText(filePath));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_IfBlock_True_RendersInnerContent()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-if-true");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 600, 80),
                    "Before {{#if flags.showPromo}}PROMO {{code}}{{/if}} After");

                ppt.BindTemplate(new
                {
                    flags = new { showPromo = true },
                    code = "SPRING"
                });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Before PROMO SPRING After", allText);
            Assert.DoesNotContain("{{#if", allText);
            Assert.DoesNotContain("{{/if}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_IfBlock_False_RemovesInnerContent()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-if-false");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 600, 80),
                    "Before {{#if flags.showPromo}}PROMO{{/if}} After");

                ppt.BindTemplate(new { flags = new { showPromo = false } });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Before  After", allText);
            Assert.DoesNotContain("PROMO", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_EachBlock_ExpandsForObjectItems()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-each-object");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    "Users: {{#each users}}[{{name}}:{{score}}]{{/each}}");

                ppt.BindTemplate(new
                {
                    users = new[]
                    {
                        new { name = "Alice", score = 10 },
                        new { name = "Bob", score = 20 },
                    }
                });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Users: [Alice:10][Bob:20]", allText);
            Assert.DoesNotContain("{{#each", allText);
            Assert.DoesNotContain("{{/each}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_EachBlock_ExpandsPrimitiveItems_WithThis()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-each-primitive");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    "Tags: {{#each tags}}<{{this}}> {{/each}}");

                ppt.BindTemplate(new
                {
                    tags = new[] { "pptx", "openxml", "phase2" }
                });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Tags: <pptx> <openxml> <phase2>", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_ResolvesPlaceholderSplitAcrossMultipleRuns()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-split-runs-placeholder");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    new[]
                    {
                        new PptxParagraph
                        {
                            Runs = new[]
                            {
                                new PptxTextRun("Hello ") { FontFamily = "Calibri", FontSize = 1800, Color = PptxColor.Black },
                                new PptxTextRun("{{na") { Bold = true, FontFamily = "Calibri", FontSize = 1800, Color = PptxColor.Black },
                                new PptxTextRun("me}}!") { Italic = true, FontFamily = "Calibri", FontSize = 1800, Color = PptxColor.Black },
                            }
                        }
                    });

                ppt.BindTemplate(new { name = "Alice" });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("Hello Alice!", allText);
            Assert.DoesNotContain("{{na", allText);
            Assert.DoesNotContain("me}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_ResolvesIfBlockSplitAcrossMultipleRuns()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-split-runs-if");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    new[]
                    {
                        new PptxParagraph
                        {
                            Runs = new[]
                            {
                                new PptxTextRun("A "),
                                new PptxTextRun("{{#if fl"),
                                new PptxTextRun("ags.show}}YES"),
                                new PptxTextRun("{{/if}} B"),
                            }
                        }
                    });

                ppt.BindTemplate(new { flags = new { show = true } });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("A YES B", allText);
            Assert.DoesNotContain("{{#if", allText);
            Assert.DoesNotContain("{{/if}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_NestedEachAndIf_RendersWithParserTokenGraph()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-nested-parser");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    "Users: {{#each users}}[{{name}}{{#if active}}*{{/if}}]{{/each}}");

                ppt.BindTemplate(new
                {
                    users = new[]
                    {
                        new { name = "Alice", active = true },
                        new { name = "Bob", active = false },
                    }
                });
                ppt.Save();
            }

            Assert.Contains("Users: [Alice*][Bob]", ReadAllText(filePath));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_RepeatSlide_DuplicatesSlidePerItem()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-repeat-slide");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(10, 10, 10, 10),
                    new[] { PptxParagraph.FromText("{{#each users}}{{/each}}") },
                    name: "Slide Repeat Marker");

                ppt.GetSlide(0).AddTextBox(
                    PptxRect.FromPixels(50, 50, 400, 80),
                    "User: {{name}}");

                ppt.BindTemplate(new
                {
                    users = new[]
                    {
                        new { name = "Alice" },
                        new { name = "Bob" },
                    }
                });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            Assert.Equal(2, doc.PresentationPart!.Presentation!.SlideIdList!.Count());

            var slideTexts = ReadSlideTexts(filePath);
            Assert.Contains("User: Alice", slideTexts[0]);
            Assert.Contains("User: Bob", slideTexts[1]);
            Assert.DoesNotContain("{{#each users}}{{/each}}", string.Concat(slideTexts));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_EachRootShape_DuplicatesShapePerItem()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-repeat-shape");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 400, 80),
                    new[] { PptxParagraph.FromText("{{#each items}}Item {{name}}{{/each}}") },
                    name: "Repeated Item");

                ppt.BindTemplate(new
                {
                    items = new[]
                    {
                        new { name = "A" },
                        new { name = "B" },
                        new { name = "C" },
                    }
                });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var slide = doc.PresentationPart!.SlideParts.Single().Slide!;
            var shapes = slide.CommonSlideData!.ShapeTree!.Elements<P.Shape>()
                .Where(x => x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value?.StartsWith("Repeated Item", StringComparison.Ordinal) == true)
                .ToList();

            Assert.Equal(3, shapes.Count);
            Assert.Contains("Item A", string.Concat(shapes[0].Descendants<DrawText>().Select(x => x.Text)));
            Assert.Contains("Item B", string.Concat(shapes[1].Descendants<DrawText>().Select(x => x.Text)));
            Assert.Contains("Item C", string.Concat(shapes[2].Descendants<DrawText>().Select(x => x.Text)));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_EachTableRow_DuplicatesRowsPerItem()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-repeat-row");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddTable(PptxRect.FromPixels(50, 50, 500, 180), 2, 2, name: "Users Table");
                slide.SetTableCellText("Users Table", 0, 0, "Name");
                slide.SetTableCellText("Users Table", 0, 1, "Score");
                slide.SetTableCellText("Users Table", 1, 0, "{{#each users}}{{name}}{{/each}}");
                slide.SetTableCellText("Users Table", 1, 1, "{{#each users}}{{score}}{{/each}}");

                ppt.BindTemplate(new
                {
                    users = new[]
                    {
                        new { name = "Alice", score = 10 },
                        new { name = "Bob", score = 20 },
                    }
                });
                ppt.Save();
            }

            using var doc = PresentationDocument.Open(filePath, false);
            var table = doc.PresentationPart!.SlideParts.Single().Slide!
                .Descendants<A.Table>()
                .Single();
            var rows = table.Elements<A.TableRow>().ToList();

            Assert.Equal(3, rows.Count);
            Assert.Equal("Alice", GetCellText(rows[1], 0));
            Assert.Equal("10", GetCellText(rows[1], 1));
            Assert.Equal("Bob", GetCellText(rows[2], 0));
            Assert.Equal("20", GetCellText(rows[2], 1));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── StrictMode ────────────────────────────────────────────────────────────

    [Fact]
    public void BindTemplate_StrictMode_ThrowsOnUnresolvedKey()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-strict");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "{{missing_key}}");

            var ex = Assert.Throws<PptxOperationException>(() =>
                ppt.BindTemplate(
                    new { name = "Alice" },
                    new PptxTemplateBindOptions { StrictMode = true }));

            Assert.Equal("BindTemplate", ex.Operation);
            Assert.Equal("TEMPLATE_UNRESOLVED_PLACEHOLDER", ex.DetailCode);
            Assert.Equal("missing_key", ex.TargetName);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_StrictMode_ThrowsOnUnresolvedNestedKey()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-strict-dotted");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "{{customer.address.zip}} ");

            var ex = Assert.Throws<PptxOperationException>(() =>
                ppt.BindTemplate(
                    new { customer = new { address = new { city = "Danang" } } },
                    new PptxTemplateBindOptions { StrictMode = true }));

            Assert.Equal("BindTemplate", ex.Operation);
            Assert.Equal("TEMPLATE_UNRESOLVED_PLACEHOLDER", ex.DetailCode);
            Assert.Equal("customer.address.zip", ex.TargetName);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_StrictMode_ThrowsOnUnresolvedIfCondition()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-strict-if");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            ppt.AddSlide().AddTextBox(
                PptxRect.FromPixels(50, 50, 600, 80),
                "{{#if missing.flag}}Visible{{/if}}");

            var ex = Assert.Throws<PptxOperationException>(() =>
                ppt.BindTemplate(new { name = "Alice" }, new PptxTemplateBindOptions { StrictMode = true }));

            Assert.Equal("BindTemplate", ex.Operation);
            Assert.Equal("TEMPLATE_UNRESOLVED_PLACEHOLDER", ex.DetailCode);
            Assert.Equal("missing.flag", ex.TargetName);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_StrictMode_ThrowsOnUnresolvedEachSource()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-strict-each-unresolved");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            ppt.AddSlide().AddTextBox(
                PptxRect.FromPixels(50, 50, 600, 80),
                "{{#each missing.items}}X{{/each}}");

            var ex = Assert.Throws<PptxOperationException>(() =>
                ppt.BindTemplate(new { users = new[] { "A" } }, new PptxTemplateBindOptions { StrictMode = true }));

            Assert.Equal("BindTemplate", ex.Operation);
            Assert.Equal("TEMPLATE_UNRESOLVED_PLACEHOLDER", ex.DetailCode);
            Assert.Equal("missing.items", ex.TargetName);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_StrictMode_ThrowsWhenEachSourceNotEnumerable()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-strict-each-not-enum");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            ppt.AddSlide().AddTextBox(
                PptxRect.FromPixels(50, 50, 600, 80),
                "{{#each user.name}}X{{/each}}");

            var ex = Assert.Throws<PptxOperationException>(() =>
                ppt.BindTemplate(new { user = new { name = "Alice" } }, new PptxTemplateBindOptions { StrictMode = true }));

            Assert.Equal("BindTemplate", ex.Operation);
            Assert.Equal("TEMPLATE_EACH_NOT_ENUMERABLE", ex.DetailCode);
            Assert.Equal("user.name", ex.TargetName);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── Non-strict: keep or remove unresolved ─────────────────────────────────

    [Fact]
    public void BindTemplate_NonStrict_RemoveUnresolved_ClearsPlaceholder()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-remove");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Value: {{missing}}");

                ppt.BindTemplate(
                    new { name = "Alice" },
                    new PptxTemplateBindOptions { StrictMode = false, RemoveUnresolvedPlaceholders = true });
                ppt.Save();
            }

            Assert.DoesNotContain("{{missing}}", ReadAllText(filePath));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_NonStrict_KeepUnresolved_PreservesPlaceholder()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-keep");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 400, 80), "Value: {{missing}}");

                ppt.BindTemplate(
                    new { name = "Alice" },
                    new PptxTemplateBindOptions { StrictMode = false, RemoveUnresolvedPlaceholders = false });
                ppt.Save();
            }

            Assert.Contains("{{missing}}", ReadAllText(filePath));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_NonStrict_KeepUnresolved_PreservesIfBlockMarkup()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-if-keep");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 600, 80),
                    "{{#if missing.flag}}Visible{{/if}}");

                ppt.BindTemplate(
                    new { name = "Alice" },
                    new PptxTemplateBindOptions { StrictMode = false, RemoveUnresolvedPlaceholders = false });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("{{#if missing.flag}}Visible{{/if}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_NonStrict_RemoveUnresolved_RemovesIfBlockMarkup()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-if-remove");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 600, 80),
                    "A{{#if missing.flag}}Visible{{/if}}B");

                ppt.BindTemplate(
                    new { name = "Alice" },
                    new PptxTemplateBindOptions { StrictMode = false, RemoveUnresolvedPlaceholders = true });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("AB", allText);
            Assert.DoesNotContain("{{#if", allText);
            Assert.DoesNotContain("Visible", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_NonStrict_KeepUnresolved_PreservesEachMarkup()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-each-keep");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    "{{#each missing.items}}X{{/each}}");

                ppt.BindTemplate(
                    new { users = new[] { "A" } },
                    new PptxTemplateBindOptions { StrictMode = false, RemoveUnresolvedPlaceholders = false });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("{{#each missing.items}}X{{/each}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void BindTemplate_NonStrict_RemoveUnresolved_RemovesEachMarkup()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-each-remove");
        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(50, 50, 700, 80),
                    "A{{#each missing.items}}X{{/each}}B");

                ppt.BindTemplate(
                    new { users = new[] { "A" } },
                    new PptxTemplateBindOptions { StrictMode = false, RemoveUnresolvedPlaceholders = true });
                ppt.Save();
            }

            var allText = ReadAllText(filePath);
            Assert.Contains("AB", allText);
            Assert.DoesNotContain("{{#each", allText);
            Assert.DoesNotContain("{{/each}}", allText);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── Return value ──────────────────────────────────────────────────────────

    [Fact]
    public void BindTemplate_ReturnsSameDocumentInstance_ForFluentChaining()
    {
        var filePath = OpenXmlTestHelper.CreateTempPath("bind-fluent");
        try
        {
            using var ppt = PptxDocument.Create(filePath);
            var returned = ppt.BindTemplate(new { x = "1" }, new PptxTemplateBindOptions { StrictMode = false });
            Assert.Same(ppt, returned);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    // ── Helpers ───────────────────────────────────────────────────────────────

    private static string ReadAllText(string filePath)
    {
        using var doc = PresentationDocument.Open(filePath, false);
        return string.Concat(
            doc.PresentationPart!.SlideParts
                   .SelectMany(sp => (sp.Slide ?? throw new InvalidOperationException("Slide is not initialized.")).Descendants<DrawText>())
               .Select(t => t.Text ?? string.Empty));
    }

    private static IReadOnlyList<string> ReadSlideTexts(string filePath)
    {
        using var doc = PresentationDocument.Open(filePath, false);
        return doc.PresentationPart!.SlideParts
            .Select(sp => string.Concat((sp.Slide ?? throw new InvalidOperationException("Slide is not initialized.")).Descendants<DrawText>().Select(t => t.Text ?? string.Empty)))
            .ToList();
    }

    private static string GetCellText(A.TableRow row, int columnIndex)
    {
        return string.Concat(row.Elements<A.TableCell>().ElementAt(columnIndex).Descendants<DrawText>().Select(x => x.Text ?? string.Empty));
    }

    private static int CountOccurrences(string text, string value) =>
        (text.Length - text.Replace(value, string.Empty).Length) / value.Length;
}
