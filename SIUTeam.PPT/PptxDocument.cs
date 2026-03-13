using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

public sealed class PptxDocument : IDisposable
{
    private readonly PresentationDocument _document;
    private readonly PresentationPart _presentationPart;
    private readonly SlideMasterPart _slideMasterPart;
    private readonly SlideLayoutPart _slideLayoutPart;
    private P.Presentation Presentation => _presentationPart.Presentation ?? throw new InvalidOperationException("Presentation is not initialized.");
    private uint _nextSlideId = 256;
    private bool _disposed;

    private PptxDocument(PresentationDocument document, PresentationPart presentationPart, SlideMasterPart slideMasterPart, SlideLayoutPart slideLayoutPart)
    {
        _document = document;
        _presentationPart = presentationPart;
        _slideMasterPart = slideMasterPart;
        _slideLayoutPart = slideLayoutPart;
    }

    public static PptxDocument Create(string filePath)
    {
        var document = PresentationDocument.Create(filePath, PresentationDocumentType.Presentation);
        var presentationPart = document.AddPresentationPart();
        presentationPart.Presentation = new P.Presentation(
            new P.SlideMasterIdList(new P.SlideMasterId { Id = 2147483648U, RelationshipId = "rId1" }),
            new P.SlideIdList(),
            new P.SlideSize { Cx = 12192000, Cy = 6858000, Type = P.SlideSizeValues.Screen16x9 },
            new P.NotesSize { Cx = 6858000, Cy = 9144000 },
            new P.DefaultTextStyle());

        var slideMasterPart = presentationPart.AddNewPart<SlideMasterPart>("rId1");
        var slideLayoutPart = slideMasterPart.AddNewPart<SlideLayoutPart>("rId1");
        var themePart = slideMasterPart.AddNewPart<ThemePart>("rId5");

        slideLayoutPart.SlideLayout = CreateDefaultSlideLayout(new PptxSlideLayoutOptions { Name = "Blank", Kind = PptxSlideLayoutKind.Blank });
        slideLayoutPart.AddPart(slideMasterPart, "rId1");
        themePart.Theme = CreateTheme(new PptxThemeOptions());
        slideMasterPart.SlideMaster = CreateDefaultSlideMaster();
        presentationPart.Presentation.Save();
        slideMasterPart.SlideMaster.Save();
        slideLayoutPart.SlideLayout.Save();
        themePart.Theme.Save();

        return new PptxDocument(document, presentationPart, slideMasterPart, slideLayoutPart);
    }

    public static PptxDocument Open(string filePath, bool isEditable = true)
    {
        PresentationDocument document;
        try
        {
            document = PresentationDocument.Open(filePath, isEditable);
        }
        catch (Exception ex) when (ex is OpenXmlPackageException or IOException or UnauthorizedAccessException)
        {
            throw new PptxOperationException(
                "Open",
                "Failed to open the presentation package.",
                detailCode: "PACKAGE_OPEN_FAILED",
                targetName: filePath,
                innerException: ex);
        }

        try
        {
            var validated = PptxPackageGuard.ValidateForOpen(document, filePath);
            var ppt = new PptxDocument(document, validated.PresentationPart, validated.SlideMasterPart, validated.SlideLayoutPart);
            ppt._nextSlideId = (validated.PresentationPart.Presentation?.SlideIdList?.Elements<P.SlideId>().Select(x => x.Id?.Value ?? 255U).DefaultIfEmpty(255U).Max() ?? 255U) + 1U;
            return ppt;
        }
        catch
        {
            document.Dispose();
            throw;
        }
    }

    public static PptxDocument CreateFromTemplate(string templatePath, string outputPath, bool overwrite = true)
    {
        if (string.IsNullOrWhiteSpace(templatePath))
        {
            throw new ArgumentException("Template path cannot be null or empty.", nameof(templatePath));
        }

        if (string.IsNullOrWhiteSpace(outputPath))
        {
            throw new ArgumentException("Output path cannot be null or empty.", nameof(outputPath));
        }

        if (!File.Exists(templatePath))
        {
            throw new FileNotFoundException("Template file was not found.", templatePath);
        }

        var templateLength = new FileInfo(templatePath).Length;
        var maxTemplateBytes = PptxRuntimeOptions.InputPolicy.MaxTemplateBytes;
        if (templateLength <= 0)
        {
            throw new PptxOperationException(
                "CreateFromTemplate",
                "Template file cannot be empty.",
                detailCode: "TEMPLATE_EMPTY",
                targetName: templatePath);
        }

        if (templateLength > maxTemplateBytes)
        {
            throw new PptxOperationException(
                "CreateFromTemplate",
                $"Template size exceeds maximum allowed size ({maxTemplateBytes} bytes).",
                detailCode: "TEMPLATE_TOO_LARGE",
                targetName: templatePath);
        }

        File.Copy(templatePath, outputPath, overwrite);
        return Open(outputPath, true);
    }

    public IReadOnlyList<PptxSlide> GetSlides()
    {
        ThrowIfDisposed();
        return GetOrderedSlideParts().Select(x => new PptxSlide(x)).ToList();
    }

    public PptxSlide GetSlide(int index)
    {
        ThrowIfDisposed();
        var slideParts = GetOrderedSlideParts();
        if (index < 0 || index >= slideParts.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        return new PptxSlide(slideParts[index]);
    }

    public int GetSlideCount()
    {
        ThrowIfDisposed();
        return Presentation.SlideIdList?.Count() ?? 0;
    }

    public IReadOnlyList<string> GetLayoutNames()
    {
        ThrowIfDisposed();
        return _slideMasterPart.SlideLayoutParts
            .Select(GetLayoutName)
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    public string GetThemeName()
    {
        ThrowIfDisposed();
        return _slideMasterPart.ThemePart?.Theme?.Name?.Value ?? string.Empty;
    }

    public PptxSlide AddSlide()
    {
        return AddSlide(_slideLayoutPart);
    }

    public PptxSlide AddSlide(string layoutName)
    {
        ThrowIfDisposed();

        var layoutPart = FindSlideLayoutPart(layoutName) ?? throw new InvalidOperationException($"Slide layout '{layoutName}' was not found.");
        return AddSlide(layoutPart);
    }

    public PptxDocument AddSlideLayout(PptxSlideLayoutOptions options)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(options);

        if (string.IsNullOrWhiteSpace(options.Name))
        {
            throw new ArgumentException("Layout name cannot be null or empty.", nameof(options));
        }

        if (FindSlideLayoutPart(options.Name) is not null)
        {
            throw new InvalidOperationException($"Slide layout '{options.Name}' already exists.");
        }

        var slideLayoutPart = _slideMasterPart.AddNewPart<SlideLayoutPart>();
        slideLayoutPart.SlideLayout = CreateDefaultSlideLayout(options);
        slideLayoutPart.AddPart(_slideMasterPart);

        _slideMasterPart.SlideMaster!.SlideLayoutIdList ??= new P.SlideLayoutIdList();
        var layoutId = _slideMasterPart.SlideMaster.SlideLayoutIdList.Elements<P.SlideLayoutId>()
            .Select(x => x.Id?.Value ?? 2147483648U)
            .DefaultIfEmpty(2147483648U)
            .Max() + 1U;

        _slideMasterPart.SlideMaster.SlideLayoutIdList.Append(new P.SlideLayoutId
        {
            Id = layoutId,
            RelationshipId = _slideMasterPart.GetIdOfPart(slideLayoutPart)
        });

        slideLayoutPart.SlideLayout.Save();
        _slideMasterPart.SlideMaster.Save();
        Presentation.Save();
        return this;
    }

    public PptxDocument ApplyTheme(PptxThemeOptions options)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(options);

        var themePart = _slideMasterPart.ThemePart ?? _slideMasterPart.AddNewPart<ThemePart>();
        themePart.Theme = CreateTheme(options);
        themePart.Theme.Save();
        return this;
    }

    private PptxSlide AddSlide(SlideLayoutPart slideLayoutPart)
    {
        ThrowIfDisposed();

        var slidePart = _presentationPart.AddNewPart<SlidePart>();
        slidePart.Slide = CreateBlankSlide();
        slidePart.AddPart(slideLayoutPart, "rId1");

        var relationshipId = _presentationPart.GetIdOfPart(slidePart);
        Presentation.SlideIdList!.AppendChild(new P.SlideId
        {
            Id = _nextSlideId++,
            RelationshipId = relationshipId
        });

        Presentation.Save();
        slidePart.Slide.Save();

        return new PptxSlide(slidePart);
    }

    public void DeleteSlide(int index)
    {
        ThrowIfDisposed();
        var slideIds = GetSlideIdElements();
        if (index < 0 || index >= slideIds.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        var slideId = slideIds[index];
        var slidePart = ResolveSlidePart(slideId.RelationshipId?.Value, "DeleteSlide");
        Presentation.SlideIdList!.RemoveChild(slideId);
        _presentationPart.DeletePart(slidePart);
        Presentation.Save();
    }

    public void MoveSlide(int fromIndex, int toIndex)
    {
        ThrowIfDisposed();
        var slideIds = GetSlideIdElements();
        if (fromIndex < 0 || fromIndex >= slideIds.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(fromIndex));
        }

        if (toIndex < 0 || toIndex >= slideIds.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(toIndex));
        }

        if (fromIndex == toIndex)
        {
            return;
        }

        var target = slideIds[fromIndex];
        var anchor = slideIds[toIndex];
        Presentation.SlideIdList!.RemoveChild(target);

        if (fromIndex < toIndex)
        {
            Presentation.SlideIdList.InsertAfter(target, anchor);
        }
        else
        {
            Presentation.SlideIdList.InsertBefore(target, anchor);
        }

        Presentation.Save();
    }

    public PptxSlide DuplicateSlide(int index)
    {
        ThrowIfDisposed();
        var slideIds = GetSlideIdElements();
        if (index < 0 || index >= slideIds.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        var sourceSlideId = slideIds[index];
        var sourceSlidePart = ResolveSlidePart(sourceSlideId.RelationshipId?.Value, "DuplicateSlide");
        var newSlidePart = _presentationPart.AddNewPart<SlidePart>();
        newSlidePart.Slide = (P.Slide)sourceSlidePart.Slide!.CloneNode(true);

        if (sourceSlidePart.SlideLayoutPart is not null)
        {
            var layoutRelId = sourceSlidePart.GetIdOfPart(sourceSlidePart.SlideLayoutPart);
            newSlidePart.AddPart(sourceSlidePart.SlideLayoutPart, layoutRelId);
        }

        foreach (var imagePart in sourceSlidePart.ImageParts)
        {
            var relId = sourceSlidePart.GetIdOfPart(imagePart);
            var clonedImagePart = newSlidePart.AddImagePart(imagePart.ContentType, relId);
            using var sourceStream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
            clonedImagePart.FeedData(sourceStream);
        }

        foreach (var chartPart in sourceSlidePart.ChartParts)
        {
            var relId = sourceSlidePart.GetIdOfPart(chartPart);
            var clonedChartPart = newSlidePart.AddNewPart<ChartPart>(relId);
            using var sourceStream = chartPart.GetStream(FileMode.Open, FileAccess.Read);
            clonedChartPart.FeedData(sourceStream);
        }

        newSlidePart.Slide.Save();

        var relationshipId = _presentationPart.GetIdOfPart(newSlidePart);
        var newSlideId = new P.SlideId
        {
            Id = _nextSlideId++,
            RelationshipId = relationshipId
        };

        var currentSlideIds = GetSlideIdElements();
        if (index == currentSlideIds.Count - 1)
        {
            Presentation.SlideIdList!.Append(newSlideId);
        }
        else
        {
            Presentation.SlideIdList!.InsertAfter(newSlideId, currentSlideIds[index]);
        }

        Presentation.Save();
        return new PptxSlide(newSlidePart);
    }
    public PptxDocument BindTemplate(object data, PptxTemplateBindOptions? options = null)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(data);
        TemplateBinderEngine.Bind(this, _presentationPart, data, options ?? new PptxTemplateBindOptions());
        return this;
    }


    public void Save()
    {
        ThrowIfDisposed();
        Presentation.Save();
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        Presentation.Save();
        _document.Dispose();
        _disposed = true;
    }

    private void ThrowIfDisposed()
    {
        if (_disposed)
        {
            throw new ObjectDisposedException(nameof(PptxDocument));
        }
    }

    private List<SlidePart> GetOrderedSlideParts()
    {
        return GetSlideIdElements()
            .Select(x => ResolveSlidePart(x.RelationshipId?.Value, "GetSlides"))
            .ToList();
    }

    private SlidePart ResolveSlidePart(string? relationshipId, string operation)
    {
        return PptxPackageGuard.ResolveRequiredPartById<SlidePart>(
            _presentationPart,
            relationshipId,
            operation,
            "PRESENTATION_SLIDE_RELATIONSHIP_ID_MISSING",
            "PRESENTATION_SLIDE_PART_ID_INVALID");
    }

    private List<P.SlideId> GetSlideIdElements()
    {
        return Presentation.SlideIdList?.Elements<P.SlideId>().ToList() ?? new List<P.SlideId>();
    }

    private SlideLayoutPart? FindSlideLayoutPart(string layoutName)
    {
        return _slideMasterPart.SlideLayoutParts.FirstOrDefault(x => string.Equals(GetLayoutName(x), layoutName, StringComparison.OrdinalIgnoreCase));
    }

    private static string GetLayoutName(SlideLayoutPart slideLayoutPart)
    {
        return slideLayoutPart.SlideLayout?.CommonSlideData?.Name?.Value
            ?? slideLayoutPart.SlideLayout?.Type?.Value.ToString()
            ?? string.Empty;
    }

    private static P.Slide CreateBlankSlide()
    {
        return new P.Slide(
            new P.CommonSlideData(
                new P.ShapeTree(
                    new P.NonVisualGroupShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                        new P.NonVisualGroupShapeDrawingProperties(),
                        new P.ApplicationNonVisualDrawingProperties()),
                    new P.GroupShapeProperties(new A.TransformGroup()))),
            new P.ColorMapOverride(new A.MasterColorMapping()));
    }

    private static P.SlideMaster CreateDefaultSlideMaster()
    {
        return new P.SlideMaster(
            new P.CommonSlideData(
                new P.ShapeTree(
                    new P.NonVisualGroupShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                        new P.NonVisualGroupShapeDrawingProperties(),
                        new P.ApplicationNonVisualDrawingProperties()),
                    new P.GroupShapeProperties(new A.TransformGroup()))),
            new P.ColorMap
            {
                Background1 = A.ColorSchemeIndexValues.Light1,
                Text1 = A.ColorSchemeIndexValues.Dark1,
                Background2 = A.ColorSchemeIndexValues.Light2,
                Text2 = A.ColorSchemeIndexValues.Dark2,
                Accent1 = A.ColorSchemeIndexValues.Accent1,
                Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3,
                Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5,
                Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink
            },
            new P.SlideLayoutIdList(
                new P.SlideLayoutId
                {
                    Id = 2147483649U,
                    RelationshipId = "rId1"
                }),
            new P.TextStyles(new P.TitleStyle(), new P.BodyStyle(), new P.OtherStyle()));
    }

    private static P.SlideLayout CreateDefaultSlideLayout(PptxSlideLayoutOptions options)
    {
        var shapeTree = new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()));

        var placeholderId = 2U;
        foreach (var placeholder in options.Placeholders)
        {
            shapeTree.Append(CreatePlaceholderShape(placeholderId++, placeholder));
        }

        return new P.SlideLayout(
            new P.CommonSlideData(shapeTree) { Name = options.Name },
            new P.ColorMapOverride(new A.MasterColorMapping()))
        {
            Type = MapLayoutKind(options.Kind),
            Preserve = true
        };
    }

    private static P.Shape CreatePlaceholderShape(uint id, PptxPlaceholderDefinition placeholder)
    {
        var nvProps = new P.NonVisualShapeProperties(
            new P.NonVisualDrawingProperties { Id = id, Name = placeholder.Name },
            new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
            new P.ApplicationNonVisualDrawingProperties(
                new P.PlaceholderShape
                {
                    Type = MapPlaceholderKind(placeholder.Kind),
                    Index = placeholder.Index
                }));

        return new P.Shape(
            nvProps,
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = placeholder.Rect.X, Y = placeholder.Rect.Y },
                    new A.Extents { Cx = placeholder.Rect.Width, Cy = placeholder.Rect.Height }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                new A.NoFill()),
            new P.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph()));
    }

    private static P.SlideLayoutValues MapLayoutKind(PptxSlideLayoutKind kind)
    {
        return kind switch
        {
            PptxSlideLayoutKind.Title => P.SlideLayoutValues.Title,
            PptxSlideLayoutKind.TitleAndContent => P.SlideLayoutValues.Text,
            PptxSlideLayoutKind.SectionHeader => P.SlideLayoutValues.SectionHeader,
            _ => P.SlideLayoutValues.Blank
        };
    }

    private static P.PlaceholderValues MapPlaceholderKind(PptxPlaceholderKind kind)
    {
        return kind switch
        {
            PptxPlaceholderKind.Title => P.PlaceholderValues.Title,
            PptxPlaceholderKind.Subtitle => P.PlaceholderValues.SubTitle,
            PptxPlaceholderKind.Body => P.PlaceholderValues.Body,
            PptxPlaceholderKind.Content => P.PlaceholderValues.Object,
            PptxPlaceholderKind.Picture => P.PlaceholderValues.Picture,
            PptxPlaceholderKind.Chart => P.PlaceholderValues.Chart,
            PptxPlaceholderKind.Table => P.PlaceholderValues.Table,
            PptxPlaceholderKind.Footer => P.PlaceholderValues.Footer,
            PptxPlaceholderKind.SlideNumber => P.PlaceholderValues.SlideNumber,
            PptxPlaceholderKind.DateAndTime => P.PlaceholderValues.DateAndTime,
            _ => P.PlaceholderValues.Object
        };
    }

    private static A.Theme CreateTheme(PptxThemeOptions options)
    {
        return new A.Theme(
            new A.ThemeElements(
                new A.ColorScheme(
                    new A.Dark1Color(new A.SystemColor { Val = A.SystemColorValues.WindowText, LastColor = "000000" }),
                    new A.Light1Color(new A.SystemColor { Val = A.SystemColorValues.Window, LastColor = options.Light1.ToHex() }),
                    new A.Dark2Color(new A.RgbColorModelHex { Val = options.Dark2.ToHex() }),
                    new A.Light2Color(new A.RgbColorModelHex { Val = options.Light2.ToHex() }),
                    new A.Accent1Color(new A.RgbColorModelHex { Val = options.Accent1.ToHex() }),
                    new A.Accent2Color(new A.RgbColorModelHex { Val = options.Accent2.ToHex() }),
                    new A.Accent3Color(new A.RgbColorModelHex { Val = options.Accent3.ToHex() }),
                    new A.Accent4Color(new A.RgbColorModelHex { Val = options.Accent4.ToHex() }),
                    new A.Accent5Color(new A.RgbColorModelHex { Val = options.Accent5.ToHex() }),
                    new A.Accent6Color(new A.RgbColorModelHex { Val = options.Accent6.ToHex() }),
                    new A.Hyperlink(new A.RgbColorModelHex { Val = options.Hyperlink.ToHex() }),
                    new A.FollowedHyperlinkColor(new A.RgbColorModelHex { Val = options.FollowedHyperlink.ToHex() }))
                { Name = options.ColorSchemeName },
                new A.FontScheme(
                    new A.MajorFont(
                        new A.LatinFont { Typeface = options.MajorLatinFont },
                        new A.EastAsianFont { Typeface = string.Empty },
                        new A.ComplexScriptFont { Typeface = string.Empty }),
                    new A.MinorFont(
                        new A.LatinFont { Typeface = options.MinorLatinFont },
                        new A.EastAsianFont { Typeface = string.Empty },
                        new A.ComplexScriptFont { Typeface = string.Empty }))
                { Name = options.FontSchemeName },
                new A.FormatScheme(
                    new A.FillStyleList(
                        new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                        new A.GradientFill(
                            new A.GradientStopList(
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 37000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 35000 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 15000 },
                                        new A.SaturationModulation { Val = 350000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 100000 }),
                            new A.LinearGradientFill { Angle = 16200000, Scaled = true }),
                        new A.NoFill(),
                        new A.PatternFill(),
                        new A.GroupFill()),
                    new A.LineStyleList(
                        new A.Outline(
                            new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                            new A.PresetDash { Val = A.PresetLineDashValues.Solid })
                        {
                            Width = 9525,
                            CapType = A.LineCapValues.Flat,
                            CompoundLineType = A.CompoundLineValues.Single,
                            Alignment = A.PenAlignmentValues.Center
                        },
                        new A.Outline(
                            new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                            new A.PresetDash { Val = A.PresetLineDashValues.Solid })
                        {
                            Width = 9525,
                            CapType = A.LineCapValues.Flat,
                            CompoundLineType = A.CompoundLineValues.Single,
                            Alignment = A.PenAlignmentValues.Center
                        },
                        new A.Outline(
                            new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                            new A.PresetDash { Val = A.PresetLineDashValues.Solid })
                        {
                            Width = 9525,
                            CapType = A.LineCapValues.Flat,
                            CompoundLineType = A.CompoundLineValues.Single,
                            Alignment = A.PenAlignmentValues.Center
                        }),
                    new A.EffectStyleList(
                        new A.EffectStyle(
                            new A.EffectList(
                                new A.OuterShadow(
                                    new A.RgbColorModelHex(new A.Alpha { Val = 38000 }) { Val = "000000" })
                                {
                                    BlurRadius = 40000L,
                                    Distance = 20000L,
                                    Direction = 5400000,
                                    RotateWithShape = false
                                })),
                        new A.EffectStyle(
                            new A.EffectList(
                                new A.OuterShadow(
                                    new A.RgbColorModelHex(new A.Alpha { Val = 38000 }) { Val = "000000" })
                                {
                                    BlurRadius = 40000L,
                                    Distance = 20000L,
                                    Direction = 5400000,
                                    RotateWithShape = false
                                })),
                        new A.EffectStyle(
                            new A.EffectList(
                                new A.OuterShadow(
                                    new A.RgbColorModelHex(new A.Alpha { Val = 38000 }) { Val = "000000" })
                                {
                                    BlurRadius = 40000L,
                                    Distance = 20000L,
                                    Direction = 5400000,
                                    RotateWithShape = false
                                }))),
                    new A.BackgroundFillStyleList(
                        new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                        new A.GradientFill(
                            new A.GradientStopList(
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 }),
                            new A.LinearGradientFill { Angle = 16200000, Scaled = true }),
                        new A.GradientFill(
                            new A.GradientStopList(
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 }),
                            new A.LinearGradientFill { Angle = 16200000, Scaled = true })))
                { Name = options.FormatSchemeName }))
        {
            Name = options.Name
        };
    }
}