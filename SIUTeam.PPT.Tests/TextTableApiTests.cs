using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class TextTableApiTests
{
    [Fact]
    public void AddTextBoxSupportsRichRunsParagraphFormattingAndBodyOptions()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"text-rich-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                ppt.AddSlide().AddTextBox(
                    PptxRect.FromPixels(30, 30, 320, 160),
                    new[]
                    {
                        new PptxParagraph
                        {
                            Runs = new[]
                            {
                                new PptxTextRun("Heading")
                                {
                                    Bold = true,
                                    Italic = true,
                                    Underline = true,
                                    FontFamily = "Georgia",
                                    FontSize = 2200,
                                    Color = new PptxColor(200, 10, 20)
                                },
                                new PptxTextRun(" line")
                                {
                                    FontFamily = "Georgia",
                                    FontSize = 2200,
                                    Color = PptxColor.Blue
                                }
                            },
                            Alignment = PptxTextAlignment.Center,
                            Bullet = new PptxBulletOptions
                            {
                                Type = PptxBulletType.Symbol,
                                Character = '■',
                                FontFamily = "Wingdings"
                            },
                            LeftMargin = 228600,
                            Indent = -228600,
                            SpaceBeforePoints = 6,
                            SpaceAfterPoints = 12,
                            LineSpacingPercent = 120000
                        },
                        new PptxParagraph
                        {
                            Runs = new[]
                            {
                                new PptxTextRun("Step one")
                                {
                                    FontFamily = "Calibri",
                                    FontSize = 1800,
                                    Color = PptxColor.Black
                                }
                            },
                            Alignment = PptxTextAlignment.Justify,
                            Bullet = new PptxBulletOptions
                            {
                                Type = PptxBulletType.Numbered,
                                StartAt = 3,
                                FontFamily = "Calibri"
                            }
                        }
                    },
                    new PptxTextBodyOptions
                    {
                        AutoFit = PptxTextAutoFitMode.Normal,
                        VerticalText = PptxVerticalTextMode.Vertical270,
                        Anchor = PptxTextAnchor.Middle,
                        MarginLeft = 91440,
                        MarginTop = 45720,
                        MarginRight = 91440,
                        MarginBottom = 45720
                    },
                    "Rich Notes");

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slide = document.PresentationPart!.SlideParts.Single().Slide!;
            var shape = slide.Descendants<P.Shape>()
                .Single(x => x.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value == "Rich Notes");

            var textBody = shape.TextBody!;
            Assert.Equal(91440, textBody.BodyProperties!.LeftInset!.Value);
            Assert.Equal(45720, textBody.BodyProperties.TopInset!.Value);
            Assert.Equal(91440, textBody.BodyProperties.RightInset!.Value);
            Assert.Equal(45720, textBody.BodyProperties.BottomInset!.Value);
            Assert.Equal(TextAnchoringTypeValues.Center, textBody.BodyProperties.Anchor!.Value);
            Assert.Equal(TextVerticalValues.Vertical270, textBody.BodyProperties.Vertical!.Value);
            Assert.NotNull(textBody.BodyProperties.GetFirstChild<NormalAutoFit>());

            var paragraphs = textBody.Elements<Paragraph>().ToList();
            Assert.Equal(2, paragraphs.Count);

            var firstParagraphProperties = paragraphs[0].GetFirstChild<ParagraphProperties>();
            Assert.NotNull(firstParagraphProperties);
            var bulletFont = firstParagraphProperties!.GetFirstChild<BulletFont>();
            var characterBullet = firstParagraphProperties.GetFirstChild<CharacterBullet>();
            var spaceBefore = firstParagraphProperties.GetFirstChild<SpaceBefore>();
            var spaceAfter = firstParagraphProperties.GetFirstChild<SpaceAfter>();
            var lineSpacing = firstParagraphProperties.GetFirstChild<LineSpacing>();

            Assert.Equal(TextAlignmentTypeValues.Center, firstParagraphProperties.Alignment!.Value);
            Assert.Equal(228600, firstParagraphProperties.LeftMargin!.Value);
            Assert.Equal(-228600, firstParagraphProperties.Indent!.Value);
            Assert.NotNull(bulletFont);
            Assert.NotNull(characterBullet);
            Assert.NotNull(spaceBefore);
            Assert.NotNull(spaceAfter);
            Assert.NotNull(lineSpacing);
            Assert.Equal("Wingdings", bulletFont!.Typeface!.Value);
            Assert.Equal("■", characterBullet!.Char!.Value);
            Assert.Equal(600, spaceBefore!.GetFirstChild<SpacingPoints>()!.Val!.Value);
            Assert.Equal(1200, spaceAfter!.GetFirstChild<SpacingPoints>()!.Val!.Value);
            Assert.Equal(120000, lineSpacing!.GetFirstChild<SpacingPercent>()!.Val!.Value);

            var headingRun = paragraphs[0].Elements<Run>().First();
            Assert.True(headingRun.RunProperties!.Bold!.Value);
            Assert.True(headingRun.RunProperties.Italic!.Value);
            Assert.Equal(TextUnderlineValues.Single, headingRun.RunProperties.Underline!.Value);
            Assert.Equal("Georgia", headingRun.RunProperties.GetFirstChild<LatinFont>()!.Typeface!.Value);
            Assert.Equal("C80A14", headingRun.RunProperties.GetFirstChild<SolidFill>()!.RgbColorModelHex!.Val!.Value);

            var numberedBullet = paragraphs[1].ParagraphProperties!.GetFirstChild<AutoNumberedBullet>()!;
            Assert.Equal(TextAlignmentTypeValues.Justified, paragraphs[1].ParagraphProperties!.Alignment!.Value);
            Assert.Equal(TextAutoNumberSchemeValues.ArabicPeriod, numberedBullet.Type!.Value);
            Assert.Equal(3, numberedBullet.StartAt!.Value);

            var validator = new OpenXmlValidator();
            AssertNoValidationErrors(validator.Validate(document));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void TableApiSupportsRichCellsStylesAndMergeSplit()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"table-rich-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();

                slide.AddTable(
                    PptxRect.FromPixels(30, 30, 360, 180),
                    3,
                    3,
                    new PptxTableOptions
                    {
                        FirstRow = true,
                        BandRow = false,
                        StyleId = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
                        ColumnWidths = new long[] { 1200000, 1200000, 1200000 }
                    },
                    "Sales Table");

                Assert.Contains("Sales Table", slide.GetTableNames());

                Assert.True(slide.SetTableCell(
                    "Sales Table",
                    0,
                    0,
                    new PptxTableCellOptions
                    {
                        Paragraphs = new[]
                        {
                            new PptxParagraph
                            {
                                Runs = new[]
                                {
                                    new PptxTextRun("North")
                                    {
                                        Bold = true,
                                        FontFamily = "Aptos",
                                        FontSize = 2000,
                                        Color = PptxColor.White
                                    }
                                },
                                Alignment = PptxTextAlignment.Center
                            }
                        },
                        TextOptions = new PptxTextBodyOptions
                        {
                            AutoFit = PptxTextAutoFitMode.Shape,
                            MarginLeft = 45720,
                            MarginRight = 45720
                        },
                        FillColor = new PptxColor(30, 90, 160),
                        BorderColor = PptxColor.White,
                        BorderWidthEmu = 25400
                    }));

                Assert.True(slide.SetTableCellText("Sales Table", 1, 2, "42", 2000, "Consolas", PptxColor.Red));
                Assert.True(slide.MergeTableCells("Sales Table", 0, 0, 2, 2));

                slide.AddTable(PptxRect.FromPixels(30, 240, 360, 120), 2, 3, name: "Split Table");
                Assert.True(slide.MergeTableCells("Split Table", 0, 1, 2, 2));
                Assert.True(slide.SplitTableCell("Split Table", 1, 2));

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slideXml = document.PresentationPart!.SlideParts.Single().Slide!;
            var tables = slideXml.Descendants<P.GraphicFrame>()
                .ToDictionary(
                    x => x.NonVisualGraphicFrameProperties!.NonVisualDrawingProperties!.Name!.Value!,
                    x => x.Graphic!.GraphicData!.GetFirstChild<Table>()!);

            var salesTable = tables["Sales Table"];
            var tableProperties = salesTable.GetFirstChild<TableProperties>()!;
            Assert.True(tableProperties.FirstRow!.Value);
            Assert.False(tableProperties.BandRow!.Value);
            Assert.Equal("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", tableProperties.GetFirstChild<TableStyleId>()!.Text);

            var salesRows = salesTable.Elements<TableRow>().ToList();
            var mergedAnchor = salesRows[0].Elements<TableCell>().ElementAt(0);
            var mergedAnchorProperties = mergedAnchor.GetFirstChild<TableCellProperties>()!;
            Assert.Equal(2, mergedAnchor.RowSpan!.Value);
            Assert.Equal(2, mergedAnchor.GridSpan!.Value);
            Assert.True(salesRows[0].Elements<TableCell>().ElementAt(1).HorizontalMerge!.Value);
            Assert.True(salesRows[1].Elements<TableCell>().ElementAt(0).VerticalMerge!.Value);

            Assert.Equal("1E5AA0", mergedAnchorProperties.GetFirstChild<SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal(25400, mergedAnchorProperties.LeftBorderLineProperties!.Width!.Value);
            var anchorBody = mergedAnchor.GetFirstChild<TextBody>()!;
            Assert.NotNull(anchorBody.BodyProperties!.GetFirstChild<ShapeAutoFit>());
            Assert.Equal(45720, anchorBody.BodyProperties.LeftInset!.Value);
            Assert.Equal("North", anchorBody.Descendants<Text>().First().Text);

            var valueCell = salesRows[1].Elements<TableCell>().ElementAt(2).GetFirstChild<TextBody>()!;
            Assert.Equal("42", valueCell.Descendants<Text>().Single().Text);
            Assert.Equal("Consolas", valueCell.Descendants<RunProperties>().Single().GetFirstChild<LatinFont>()!.Typeface!.Value);

            var splitTable = tables["Split Table"];
            var splitRows = splitTable.Elements<TableRow>().ToList();
            foreach (var row in new[] { 0, 1 })
            {
                foreach (var column in new[] { 1, 2 })
                {
                    var cell = splitRows[row].Elements<TableCell>().ElementAt(column);
                    Assert.Null(cell.RowSpan);
                    Assert.Null(cell.GridSpan);
                    Assert.Null(cell.HorizontalMerge);
                    Assert.Null(cell.VerticalMerge);
                }
            }

            var validator = new OpenXmlValidator();
            AssertNoValidationErrors(validator.Validate(document));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    private static void AssertNoValidationErrors(IEnumerable<ValidationErrorInfo> errors)
    {
        var list = errors.ToList();
        if (list.Count == 0)
        {
            return;
        }

        var details = string.Join(
            Environment.NewLine,
            list.Select(x => $"{x.Description} | Part: {x.Part?.Uri} | Path: {x.Path?.XPath}"));

        Assert.Fail(details);
    }
}