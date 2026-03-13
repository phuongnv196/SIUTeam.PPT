using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

public sealed partial class PptxSlide
{
    private readonly SlidePart _slidePart;
    private uint? _nextShapeId;

    private const string ChartGraphicDataUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string TableGraphicDataUri = "http://schemas.openxmlformats.org/drawingml/2006/table";

    private P.Slide Slide => _slidePart.Slide ?? throw new InvalidOperationException("Slide content is not initialized.");

    internal PptxSlide(SlidePart slidePart)
    {
        _slidePart = slidePart;
    }

    public IReadOnlyList<string> GetShapeNames()
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.Shape>()
            .Select(x => x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value)
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Cast<string>()
            .ToList()
            ?? new List<string>();
    }

    public IReadOnlyList<string> GetPictureNames()
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.Picture>()
            .Select(x => x.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value)
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Cast<string>()
            .ToList()
            ?? new List<string>();
    }

    public IReadOnlyList<string> GetChartNames()
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.GraphicFrame>()
            .Where(IsChartFrame)
            .Select(x => x.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value)
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Cast<string>()
            .ToList()
            ?? new List<string>();
    }

    public IReadOnlyList<string> GetTableNames()
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.GraphicFrame>()
            .Where(IsTableFrame)
            .Select(x => x.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value)
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Cast<string>()
            .ToList()
            ?? new List<string>();
    }

    public bool SetText(string targetShapeName, string text)
    {
        var shape = FindShape(targetShapeName);
        if (shape?.TextBody is null)
        {
            return false;
        }

        var firstRunProperties = shape.TextBody.Descendants<A.RunProperties>().FirstOrDefault();
        var endProperties = shape.TextBody.Descendants<A.EndParagraphRunProperties>().FirstOrDefault();

        shape.TextBody.RemoveAllChildren<A.Paragraph>();
        var paragraph = new A.Paragraph();
        if (firstRunProperties is not null)
        {
            paragraph.Append(new A.Run((A.RunProperties)firstRunProperties.CloneNode(true), new A.Text(text)));
        }
        else
        {
            paragraph.Append(new A.Run(new A.Text(text)));
        }

        paragraph.Append(endProperties is not null
            ? (A.EndParagraphRunProperties)endProperties.CloneNode(true)
            : new A.EndParagraphRunProperties());

        shape.TextBody.Append(paragraph);
        Slide.Save();
        return true;
    }

    public bool SetShapeFillColor(string targetShapeName, PptxColor fillColor)
    {
        var shape = FindShape(targetShapeName);
        if (shape?.ShapeProperties is null)
        {
            return false;
        }

        shape.ShapeProperties.RemoveAllChildren<A.SolidFill>();
        shape.ShapeProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = fillColor.ToHex() }));
        Slide.Save();
        return true;
    }

    public bool SetShapeOutlineColor(string targetShapeName, PptxColor lineColor)
    {
        var shape = FindShape(targetShapeName);
        if (shape?.ShapeProperties is null)
        {
            return false;
        }

        shape.ShapeProperties.RemoveAllChildren<A.Outline>();
        shape.ShapeProperties.Append(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = lineColor.ToHex() })));
        Slide.Save();
        return true;
    }

    public bool ReplaceImage(string pictureName, string imagePath, PptxPictureOptions? options = null)
    {
        using var stream = File.OpenRead(imagePath);
        return ReplaceImage(pictureName, stream, Path.GetExtension(imagePath), options);
    }

    public bool ReplaceImage(string pictureName, byte[] imageBytes, string fileExtension, PptxPictureOptions? options = null)
    {
        if (imageBytes is null || imageBytes.Length == 0)
        {
            throw new ArgumentException("Image bytes cannot be null or empty.", nameof(imageBytes));
        }

        ValidateImagePayloadLength(imageBytes.LongLength, "ReplaceImage");

        using var stream = new MemoryStream(imageBytes, writable: false);
        return ReplaceImage(pictureName, stream, fileExtension, options);
    }

    public bool ReplaceImage(string pictureName, Stream imageStream, string fileExtension, PptxPictureOptions? options = null)
    {
        if (imageStream is null)
        {
            throw new ArgumentNullException(nameof(imageStream));
        }

        EnsureReadableImageStream(imageStream, "ReplaceImage");

        var picture = FindPicture(pictureName);
        if (picture?.BlipFill?.Blip is null)
        {
            return false;
        }

        options ??= new PptxPictureOptions();
        var extension = NormalizeExtension(fileExtension);
        EnsureExtensionAllowed(extension, "ReplaceImage");
        var imagePart = CreateImagePartByExtension(extension);

        if (imageStream.CanSeek)
        {
            ValidateImagePayloadLength(imageStream.Length, "ReplaceImage");
            imageStream.Position = 0;
        }

        var previousRelationshipId = picture.BlipFill.Blip.Embed?.Value;
        imagePart.FeedData(imageStream);
        var relationshipId = _slidePart.GetIdOfPart(imagePart);
        picture.BlipFill.Blip.Embed = relationshipId;
        picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Title = options.AltText ?? picture.NonVisualPictureProperties.NonVisualDrawingProperties.Title;
        picture.NonVisualPictureProperties.NonVisualDrawingProperties.Description = options.Description ?? picture.NonVisualPictureProperties.NonVisualDrawingProperties.Description;

        if (!string.IsNullOrWhiteSpace(previousRelationshipId) && previousRelationshipId != relationshipId)
        {
            _slidePart.DeletePart(previousRelationshipId!);
        }

        Slide.Save();
        return true;
    }

    public bool SetChartTitle(string chartName, string title)
    {
        var chartFrame = FindChartFrame(chartName);
        if (chartFrame is null)
        {
            return false;
        }

        var chartReference = chartFrame.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().FirstOrDefault();
        if (chartReference?.Id is null)
        {
            return false;
        }

        var chartPart = PptxPackageGuard.ResolveRequiredPartById<ChartPart>(
            _slidePart,
            chartReference.Id?.Value,
            "SetChartTitle",
            "SLIDE_CHART_RELATIONSHIP_ID_MISSING",
            "SLIDE_CHART_PART_ID_INVALID",
            targetName: chartName,
            slideName: chartName);
        var chart = chartPart.ChartSpace?.GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.Chart>();
        if (chart is null)
        {
            return false;
        }

        chart.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Charts.Title>();
        chart.PrependChild(CreateChartTitleForEdit(title));
        chartPart.ChartSpace!.Save();

        chartFrame.NonVisualGraphicFrameProperties!.NonVisualDrawingProperties!.Name = title;
        Slide.Save();
        return true;
    }

    private P.Shape? FindShape(string targetShapeName)
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.Shape>()
            .FirstOrDefault(x => string.Equals(x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value, targetShapeName, StringComparison.OrdinalIgnoreCase));
    }

    private P.Picture? FindPicture(string pictureName)
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.Picture>()
            .FirstOrDefault(x => string.Equals(x.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value, pictureName, StringComparison.OrdinalIgnoreCase));
    }

    private P.GraphicFrame? FindChartFrame(string chartName)
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.GraphicFrame>()
            .Where(IsChartFrame)
            .FirstOrDefault(x => string.Equals(x.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value, chartName, StringComparison.OrdinalIgnoreCase));
    }

    private static bool IsChartFrame(P.GraphicFrame frame)
    {
        return string.Equals(frame.Graphic?.GraphicData?.Uri?.Value, ChartGraphicDataUri, StringComparison.Ordinal);
    }

    private static DocumentFormat.OpenXml.Drawing.Charts.Title CreateChartTitleForEdit(string title)
    {
        return new DocumentFormat.OpenXml.Drawing.Charts.Title(
            new DocumentFormat.OpenXml.Drawing.Charts.ChartText(
                new DocumentFormat.OpenXml.Drawing.Charts.RichText(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(new A.Text(title)),
                        new A.EndParagraphRunProperties()))),
            new DocumentFormat.OpenXml.Drawing.Charts.Overlay { Val = false });
    }

    public PptxSlide SetSolidBackground(PptxColor color)
    {
        Slide.CommonSlideData ??= new P.CommonSlideData(new P.ShapeTree());
        Slide.CommonSlideData.Background = new P.Background(
            new P.BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = color.ToHex() })));
        Slide.Save();
        return this;
    }

    public PptxSlide SetGradientBackground(PptxGradientBackgroundOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (options.Stops.Count == 0)
        {
            throw new ArgumentException("Gradient background requires at least one stop.", nameof(options));
        }

        var stopList = new A.GradientStopList();
        foreach (var stop in options.Stops)
        {
            stopList.Append(new A.GradientStop(
                new A.RgbColorModelHex { Val = stop.Color.ToHex() })
            {
                Position = Math.Max(0, Math.Min(100000, stop.PositionPercent * 1000))
            });
        }

        var gradientFill = new A.GradientFill(
            stopList,
            new A.LinearGradientFill
            {
                Angle = NormalizeRotation(options.AngleDegrees),
                Scaled = true
            });

        Slide.CommonSlideData ??= new P.CommonSlideData(new P.ShapeTree());
        Slide.CommonSlideData.Background = new P.Background(new P.BackgroundProperties(gradientFill));
        Slide.Save();
        return this;
    }

    public PptxSlide SetImageBackground(string imagePath)
    {
        using var stream = File.OpenRead(imagePath);
        return SetImageBackground(stream, Path.GetExtension(imagePath));
    }

    public PptxSlide SetImageBackground(byte[] imageBytes, string fileExtension)
    {
        if (imageBytes is null || imageBytes.Length == 0)
        {
            throw new ArgumentException("Image bytes cannot be null or empty.", nameof(imageBytes));
        }

        ValidateImagePayloadLength(imageBytes.LongLength, "SetImageBackground");

        using var stream = new MemoryStream(imageBytes, writable: false);
        return SetImageBackground(stream, fileExtension);
    }

    public PptxSlide SetImageBackground(Stream imageStream, string fileExtension)
    {
        if (imageStream is null)
        {
            throw new ArgumentNullException(nameof(imageStream));
        }

        EnsureReadableImageStream(imageStream, "SetImageBackground");

        var extension = NormalizeExtension(fileExtension);
        EnsureExtensionAllowed(extension, "SetImageBackground");
        var imagePart = CreateImagePartByExtension(extension);

        if (imageStream.CanSeek)
        {
            ValidateImagePayloadLength(imageStream.Length, "SetImageBackground");
            imageStream.Position = 0;
        }

        imagePart.FeedData(imageStream);
        var relationshipId = _slidePart.GetIdOfPart(imagePart);

        Slide.CommonSlideData ??= new P.CommonSlideData(new P.ShapeTree());
        Slide.CommonSlideData.Background = new P.Background(
            new P.BackgroundProperties(
                new A.BlipFill(
                    new A.Blip { Embed = relationshipId },
                    new A.Stretch(new A.FillRectangle()))));

        Slide.Save();
        return this;
    }

    public PptxSlide AddTextBox(PptxRect rect, string text, int fontSize = 1800, string fontName = "Calibri", PptxColor? fontColor = null)
    {
        return AddTextBox(
            rect,
            new[] { PptxParagraph.FromText(text, fontSize, fontName, fontColor ?? PptxColor.Black) },
            new PptxTextBodyOptions());
    }

    public PptxSlide AddTextBox(PptxRect rect, IReadOnlyList<PptxParagraph> paragraphs, PptxTextBodyOptions? options = null, string? name = null, PptxVisualEffectsOptions? effects = null)
    {
        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);

        var shapeProperties = new P.ShapeProperties(
            new A.Transform2D(
                new A.Offset { X = rect.X, Y = rect.Y },
                new A.Extents { Cx = rect.Width, Cy = rect.Height }),
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
            new A.NoFill());

        ApplyVisualEffects(shapeProperties, effects);

        var shape = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name ?? $"TextBox {id}" },
                new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            shapeProperties,
            BuildPresentationTextBody(paragraphs, options));

        shapeTree.Append(shape);
        Slide.Save();
        return this;
    }

    public PptxSlide AddRectangle(PptxRect rect, PptxColor fillColor, PptxColor? lineColor = null, PptxVisualEffectsOptions? effects = null)
    {
        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);
        var stroke = lineColor ?? PptxColor.Black;

        var shapeProperties = new P.ShapeProperties(
            new A.Transform2D(
                new A.Offset { X = rect.X, Y = rect.Y },
                new A.Extents { Cx = rect.Width, Cy = rect.Height }),
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
            new A.SolidFill(new A.RgbColorModelHex { Val = fillColor.ToHex() }),
            new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = stroke.ToHex() })));

        ApplyVisualEffects(shapeProperties, effects);

        var shape = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = $"Rectangle {id}" },
                new P.NonVisualShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            shapeProperties,
            new P.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph()));

        shapeTree.Append(shape);
        Slide.Save();
        return this;
    }

    public PptxSlide AddShape(PptxRect rect, PptxShapeType shapeType, PptxColor? fillColor = null, PptxColor? lineColor = null, string? text = null, int fontSize = 1800, PptxVisualEffectsOptions? effects = null)
    {
        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);
        var fill = fillColor ?? new PptxColor(200, 200, 200);
        var stroke = lineColor ?? PptxColor.Black;
        var openXmlShapeType = PptxShapeTypeMapper.ToOpenXmlValue(shapeType);

        var shapeProperties = new P.ShapeProperties(
            new A.Transform2D(
                new A.Offset { X = rect.X, Y = rect.Y },
                new A.Extents { Cx = rect.Width, Cy = rect.Height }),
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = openXmlShapeType },
            new A.SolidFill(new A.RgbColorModelHex { Val = fill.ToHex() }),
            BuildOutline(new PptxLineOptions { Color = stroke }));

        ApplyVisualEffects(shapeProperties, effects);

        P.TextBody textBody;
        if (!string.IsNullOrEmpty(text))
        {
            textBody = BuildPresentationTextBody(
                new[] { PptxParagraph.FromText(text, fontSize, color: PptxColor.Black) },
                null);
        }
        else
        {
            textBody = BuildPresentationTextBody(Array.Empty<PptxParagraph>(), null);
        }

        var shape = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = $"{shapeType} {id}" },
                new P.NonVisualShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            shapeProperties,
            textBody);

        shapeTree.Append(shape);
        Slide.Save();
        return this;
    }

    public PptxSlide AddLine(PptxPoint from, PptxPoint to, PptxLineOptions? options = null, string? name = null)
    {
        options ??= new PptxLineOptions();

        var left = Math.Min(from.X, to.X);
        var top = Math.Min(from.Y, to.Y);
        var width = Math.Max(1, Math.Abs(to.X - from.X));
        var height = Math.Max(1, Math.Abs(to.Y - from.Y));

        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);

        var xfrm = new A.Transform2D(
            new A.Offset { X = left, Y = top },
            new A.Extents { Cx = width, Cy = height });

        xfrm.HorizontalFlip = from.X > to.X;
        xfrm.VerticalFlip = from.Y > to.Y;

        var shape = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name ?? $"Line {id}" },
                new P.NonVisualShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.ShapeProperties(
                xfrm,
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Line },
                new A.NoFill(),
                BuildOutline(options)),
            new P.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph()));

        shapeTree.Append(shape);
        Slide.Save();
        return this;
    }

    public PptxSlide AddConnector(PptxRect rect, PptxConnectorType connectorType, PptxLineOptions? options = null, string? text = null, int fontSize = 1800)
    {
        options ??= new PptxLineOptions();

        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);
        var connectorShapeType = PptxLineMapper.ToConnectorShapeType(connectorType);

        P.TextBody textBody;
        if (!string.IsNullOrWhiteSpace(text))
        {
            textBody = BuildPresentationTextBody(
                new[] { PptxParagraph.FromText(text, fontSize, color: PptxColor.Black) },
                null);
        }
        else
        {
            textBody = BuildPresentationTextBody(Array.Empty<PptxParagraph>(), null);
        }

        var shape = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = $"Connector {id}" },
                new P.NonVisualShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = rect.X, Y = rect.Y },
                    new A.Extents { Cx = rect.Width, Cy = rect.Height }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = connectorShapeType },
                new A.NoFill(),
                BuildOutline(options)),
            textBody);

        shapeTree.Append(shape);
        Slide.Save();
        return this;
    }


    /// <summary>
    /// Add picture from local device (convenience overload for simple case).
    /// </summary>
    public PptxSlide AddPictureFromDevice(PptxRect rect, string filePath, string? altText = null)
    {
        var options = new PptxPictureOptions { SourceType = PptxPictureSourceType.Device, AltText = altText };
        return AddImage(rect, filePath, options);
    }

    public PptxSlide AddImage(PptxRect rect, string imagePath, PptxPictureOptions? options = null)
    {
        using var stream = File.OpenRead(imagePath);
        return AddImageCore(rect, Path.GetExtension(imagePath), stream, options);
    }

    public PptxSlide AddImage(PptxRect rect, byte[] imageBytes, string fileExtension, PptxPictureOptions? options = null)
    {
        if (imageBytes is null || imageBytes.Length == 0)
        {
            throw new ArgumentException("Image bytes cannot be null or empty.", nameof(imageBytes));
        }

        ValidateImagePayloadLength(imageBytes.LongLength, "AddImage");

        using var stream = new MemoryStream(imageBytes, writable: false);
        return AddImageCore(rect, fileExtension, stream, options);
    }

    public PptxSlide AddImage(PptxRect rect, Stream imageStream, string fileExtension, PptxPictureOptions? options = null)
    {
        if (imageStream is null)
        {
            throw new ArgumentNullException(nameof(imageStream));
        }

        EnsureReadableImageStream(imageStream, "AddImage");
        return AddImageCore(rect, fileExtension, imageStream, options);
    }

    public PptxSlide AddImageFromBase64(PptxRect rect, string base64Image, string? fileExtension = null, PptxPictureOptions? options = null)
    {
        if (string.IsNullOrWhiteSpace(base64Image))
        {
            throw new ArgumentException("Base64 image cannot be null or empty.", nameof(base64Image));
        }

        var payload = base64Image.Trim();
        var resolvedExtension = fileExtension;

        if (payload.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            var commaIndex = payload.IndexOf(',');
            if (commaIndex <= 0)
            {
                throw new FormatException("Invalid data URI format for base64 image.");
            }

            var header = payload.Substring(5, commaIndex - 5);
            var mimeType = header.Split(';', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault();
            if (string.IsNullOrWhiteSpace(resolvedExtension) && !string.IsNullOrWhiteSpace(mimeType))
            {
                resolvedExtension = GetExtensionFromMimeType(mimeType);
            }

            payload = payload[(commaIndex + 1)..];
        }

        if (string.IsNullOrWhiteSpace(resolvedExtension))
        {
            throw new ArgumentException("fileExtension is required when base64 input does not include a data URI mime type.", nameof(fileExtension));
        }

        var imageBytes = Convert.FromBase64String(payload);
        return AddImage(rect, imageBytes, resolvedExtension, options);
    }

    private PptxSlide AddImageCore(PptxRect rect, string fileExtension, Stream imageStream, PptxPictureOptions? options)
    {
        options ??= new PptxPictureOptions();

        var extension = NormalizeExtension(fileExtension);
        EnsureExtensionAllowed(extension, "AddImage");
        EnsureReadableImageStream(imageStream, "AddImage");

        var imagePart = CreateImagePartByExtension(extension);

        if (imageStream.CanSeek)
        {
            ValidateImagePayloadLength(imageStream.Length, "AddImage");
            imageStream.Position = 0;
        }

        imagePart.FeedData(imageStream);

        var relationshipId = _slidePart.GetIdOfPart(imagePart);
        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);

        // Build blip
        var blip = BuildPictureBlip(relationshipId, options);

        // Build transform2D
        var xfrm = new A.Transform2D(
            new A.Offset { X = rect.X, Y = rect.Y },
            new A.Extents { Cx = rect.Width, Cy = rect.Height });
        xfrm.Rotation = NormalizeRotation(options.RotationDegrees);
        xfrm.HorizontalFlip = options.HorizontalFlip;
        xfrm.VerticalFlip = options.VerticalFlip;

        // Build picture properties
        var shapeProps = new P.ShapeProperties(
            xfrm,
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle });

        // Add border if specified
        if (options.BorderColor.HasValue)
        {
            var outline = new A.Outline { Width = options.BorderWidthEmu };
            outline.AppendChild(new A.SolidFill(
                new A.RgbColorModelHex { Val = options.BorderColor.Value.ToHex() }));
            shapeProps.AppendChild(outline);
        }

        var effectList = BuildPictureEffectList(options);
        if (effectList is not null)
        {
            shapeProps.Append(effectList);
        }

        ApplyVisualEffects3D(shapeProps, ResolvePictureVisualEffects(options));

        var blipFill = new P.BlipFill(
            blip,
            new A.Stretch(new A.FillRectangle()));

        if (HasCrop(options))
        {
            blipFill.SourceRectangle = new A.SourceRectangle
            {
                Left = ClampPercent(options.CropLeft),
                Top = ClampPercent(options.CropTop),
                Right = ClampPercent(options.CropRight),
                Bottom = ClampPercent(options.CropBottom)
            };
        }

        var picture = new P.Picture(
            new P.NonVisualPictureProperties(
                new P.NonVisualDrawingProperties 
                { 
                    Id = id, 
                    Name = $"Picture {id}",
                    Title = options.AltText ?? string.Empty,
                    Description = options.Description ?? options.AltText ?? string.Empty
                },
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            blipFill,
            shapeProps);

        shapeTree.Append(picture);
        Slide.Save();
        return this;
    }

    private static A.Blip BuildPictureBlip(string relationshipId, PptxPictureOptions options)
    {
        var blip = new A.Blip { Embed = relationshipId };

        if (options.TransparencyPercent > 0)
        {
            blip.Append(new A.AlphaModulationFixed { Amount = 100000 - ClampPercent(options.TransparencyPercent) });
        }

        if (options.BrightnessOffset != 0 || options.ContrastOffset != 0)
        {
            blip.Append(new A.LuminanceEffect
            {
                Brightness = ClampSignedPercent(options.BrightnessOffset * 1000),
                Contrast = ClampSignedPercent(options.ContrastOffset * 1000)
            });
        }

        if (options.GrayscalePercent > 0)
        {
            blip.Append(new A.Grayscale());
        }

        return blip;
    }

    private static A.EffectList? BuildPictureEffectList(PptxPictureOptions options)
    {
        return BuildEffectList(ResolvePictureVisualEffects(options));
    }

    private static PptxVisualEffectsOptions ResolvePictureVisualEffects(PptxPictureOptions options)
    {
        if (options.Effects is not null)
        {
            return options.Effects;
        }

        return new PptxVisualEffectsOptions
        {
            EnableShadow = options.EnableShadow,
            ShadowBlurRadiusPoints = Math.Max(0, options.ShadowBlurRadius),
            EnableReflection = options.EnableReflection,
        };
    }

    private static void ApplyVisualEffects(P.ShapeProperties shapeProperties, PptxVisualEffectsOptions? effects)
    {
        if (effects is null)
        {
            return;
        }

        var effectList = BuildEffectList(effects);
        if (effectList is not null)
        {
            shapeProperties.Append(effectList);
        }

        ApplyVisualEffects3D(shapeProperties, effects);
    }

    private static A.EffectList? BuildEffectList(PptxVisualEffectsOptions? effects)
    {
        if (effects is null)
        {
            return null;
        }

        var elements = new List<OpenXmlElement>();

        if (effects.EnableShadow)
        {
            elements.Add(new A.OuterShadow
            {
                BlurRadius = Math.Max(0, effects.ShadowBlurRadiusPoints) * 12700L,
                Distance = Math.Max(0, effects.ShadowDistancePoints) * 12700L,
                Direction = NormalizeAngle(effects.ShadowDirectionDegrees),
                RotateWithShape = false,
                RgbColorModelHex = new A.RgbColorModelHex { Val = effects.ShadowColor.ToHex() }
            });
        }

        // Note: a:glow emitted in this path currently fails OpenXmlValidator for generated slide content.
        // Keep the API surface but skip writing glow until a schema-safe representation is introduced.

        if (effects.EnableReflection)
        {
            var startOpacity = Math.Max(0, Math.Min(100, effects.ReflectionStartOpacityPercent)) * 1000;
            elements.Add(new A.Reflection
            {
                BlurRadius = Math.Max(0, effects.ReflectionBlurRadiusPoints) * 12700L,
                StartOpacity = startOpacity,
                StartPosition = 0,
                EndAlpha = 0,
                EndPosition = 100000,
                Distance = Math.Max(0, effects.ReflectionDistancePoints) * 12700L,
                Direction = 5400000,
                FadeDirection = 5400000,
                RotateWithShape = false
            });
        }

        if (effects.SoftEdgesRadiusPoints > 0)
        {
            elements.Add(new A.SoftEdge
            {
                Radius = effects.SoftEdgesRadiusPoints * 12700L
            });
        }

        if (elements.Count == 0)
        {
            return null;
        }

        var effectList = new A.EffectList();
        effectList.Append(elements);
        return effectList;
    }

    private static void ApplyVisualEffects3D(P.ShapeProperties shapeProperties, PptxVisualEffectsOptions? effects)
    {
        if (effects is null)
        {
            return;
        }

        var bevelPreset = PptxBevelPresetMapper.ToOpenXmlValue(effects.TopBevelPreset);
        var bevelWidthEmu = Math.Max(0, effects.TopBevelWidthPoints) * 12700;
        var bevelHeightEmu = Math.Max(0, effects.TopBevelHeightPoints) * 12700;
        var hasBevel = bevelPreset.HasValue && bevelWidthEmu > 0 && bevelHeightEmu > 0;

        var hasRotation = effects.Enable3D &&
            (effects.RotationXDegrees != 0 || effects.RotationYDegrees != 0 || effects.RotationZDegrees != 0);

        if (!hasBevel && !hasRotation)
        {
            return;
        }

        if (hasRotation)
        {
            var scene3D = new A.Scene3DType(
                new A.Camera
                {
                    Preset = A.PresetCameraValues.PerspectiveFront,
                    Rotation = new A.Rotation
                    {
                        Latitude = NormalizeAngle(effects.RotationXDegrees),
                        Longitude = NormalizeAngle(effects.RotationYDegrees),
                        Revolution = NormalizeAngle(effects.RotationZDegrees)
                    }
                },
                new A.LightRig
                {
                    Rig = A.LightRigValues.ThreePoints,
                    Direction = A.LightRigDirectionValues.Top
                });

            shapeProperties.Append(scene3D);
        }

        if (hasBevel)
        {
            var shape3D = new A.Shape3DType
            {
                BevelTop = new A.BevelTop
                {
                    Width = bevelWidthEmu,
                    Height = bevelHeightEmu,
                    Preset = bevelPreset!.Value
                }
            };

            shapeProperties.Append(shape3D);
        }
    }

    /// <summary>
    /// Add picture from online stock images (references a stock image by ID/URL).
    /// </summary>
    public PptxSlide AddStockImage(PptxRect rect, string stockImageUrl, string? altText = null, PptxPictureOptions? options = null)
    {
        options ??= new PptxPictureOptions();
        options.SourceType = PptxPictureSourceType.StockImages;
        options.AltText = altText;
        
        // For stock images, we store reference metadata but still need the binary data in real scenario
        // This is a placeholder that would need integration with actual stock service
        // In practice, user would download the image and use AddImage
        
        // For now, return self to indicate placeholder support
        return this;
    }

    /// <summary>
    /// Add picture from online search (references an online image by URL).
    /// </summary>
    public PptxSlide AddOnlineImage(PptxRect rect, string imageUrl, string? altText = null, PptxPictureOptions? options = null)
    {
        options ??= new PptxPictureOptions();
        options.SourceType = PptxPictureSourceType.OnlineSearch;
        options.AltText = altText;
        
        // Similar to stock images - would require downloading online image in production
        // For this implementation, user can download and use AddImage instead
        
        return this;
    }

    public PptxSlide AddTable(PptxRect rect, int rows, int columns)
    {
        return AddTable(rect, rows, columns, null, null);
    }

    public PptxSlide AddTable(PptxRect rect, int rows, int columns, PptxTableOptions? options = null, string? name = null)
    {
        if (rows <= 0 || columns <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(rows), "Rows and columns must be > 0.");
        }

        options ??= new PptxTableOptions();

        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);
        var table = BuildTable(rect, rows, columns, options);

        var graphicFrame = new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name ?? $"Table {id}" },
                new P.NonVisualGraphicFrameDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.Transform(
                new A.Offset { X = rect.X, Y = rect.Y },
                new A.Extents { Cx = rect.Width, Cy = rect.Height }),
            new A.Graphic(
                new A.GraphicData(table)
                {
                    Uri = "http://schemas.openxmlformats.org/drawingml/2006/table"
                }));

        shapeTree.Append(graphicFrame);
        Slide.Save();
        return this;
    }

    public bool SetTableCell(string tableName, int rowIndex, int columnIndex, PptxTableCellOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);

        if (!TryGetTableCell(tableName, rowIndex, columnIndex, out var cell))
        {
            return false;
        }

        cell.RemoveAllChildren<A.TextBody>();
        cell.PrependChild(BuildDrawingTextBody(options.Paragraphs, options.TextOptions));

        var existingProperties = cell.GetFirstChild<A.TableCellProperties>();
        var mergeProperties = CloneMergeProperties(cell);

        if (existingProperties is not null)
        {
            cell.RemoveChild(existingProperties);
        }

        var cellProperties = BuildTableCellProperties(options);
        ApplyMergeProperties(cell, mergeProperties);
        cell.Append(cellProperties);

        Slide.Save();
        return true;
    }

    public bool SetTableCellText(string tableName, int rowIndex, int columnIndex, string text, int fontSize = 1800, string fontFamily = "Calibri", PptxColor? color = null)
    {
        return SetTableCell(tableName, rowIndex, columnIndex, PptxTableCellOptions.FromText(text, fontSize, fontFamily, color ?? PptxColor.Black));
    }

    public bool MergeTableCells(string tableName, int startRow, int startColumn, int rowSpan, int columnSpan)
    {
        if (rowSpan <= 0 || columnSpan <= 0)
        {
            throw new ArgumentOutOfRangeException(rowSpan <= 0 ? nameof(rowSpan) : nameof(columnSpan), "Table spans must be > 0.");
        }

        if (!TryGetTable(tableName, out var table))
        {
            return false;
        }

        var rows = table.Elements<A.TableRow>().ToList();
        if (!IsTableRangeValid(rows, startRow, startColumn, rowSpan, columnSpan))
        {
            return false;
        }

        for (var row = startRow; row < startRow + rowSpan; row++)
        {
            var cells = rows[row].Elements<A.TableCell>().ToList();
            for (var column = startColumn; column < startColumn + columnSpan; column++)
            {
                var properties = EnsureTableCellProperties(cells[column]);
                ClearMergeProperties(cells[column]);

                if (row == startRow && column == startColumn)
                {
                    if (rowSpan > 1)
                    {
                        cells[column].RowSpan = rowSpan;
                    }

                    if (columnSpan > 1)
                    {
                        cells[column].GridSpan = columnSpan;
                    }

                    continue;
                }

                if (row > startRow)
                {
                    cells[column].VerticalMerge = true;
                }

                if (column > startColumn)
                {
                    cells[column].HorizontalMerge = true;
                }
            }
        }

        Slide.Save();
        return true;
    }

    public bool SplitTableCell(string tableName, int rowIndex, int columnIndex)
    {
        if (!TryGetTable(tableName, out var table))
        {
            return false;
        }

        var rows = table.Elements<A.TableRow>().ToList();
        if (!TryResolveMergedRegion(rows, rowIndex, columnIndex, out var startRow, out var startColumn, out var rowSpan, out var columnSpan))
        {
            return false;
        }

        for (var row = startRow; row < startRow + rowSpan; row++)
        {
            var cells = rows[row].Elements<A.TableCell>().ToList();
            for (var column = startColumn; column < startColumn + columnSpan; column++)
            {
                ClearMergeProperties(cells[column]);
            }
        }

        Slide.Save();
        return true;
    }

    public PptxSlide SetTransition(PptxTransitionType transitionType, int durationMs = 400)
    {
        _ = durationMs;

        var transition = transitionType switch
        {
            PptxTransitionType.None => null,
            PptxTransitionType.Fade => new P.Transition(new P.FadeTransition()),
            PptxTransitionType.Push => new P.Transition(new P.PushTransition()),
            PptxTransitionType.Wipe => new P.Transition(new P.WipeTransition()),
            _ => null
        };

        Slide.Transition = transition;
        Slide.Save();
        return this;
    }

    private P.ShapeTree GetShapeTree()
    {
        Slide.CommonSlideData ??= new P.CommonSlideData();
        Slide.CommonSlideData.ShapeTree ??= new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()));

        return Slide.CommonSlideData.ShapeTree;
    }

    private P.GraphicFrame? FindTableFrame(string tableName)
    {
        return Slide.CommonSlideData?.ShapeTree?
            .Elements<P.GraphicFrame>()
            .Where(IsTableFrame)
            .FirstOrDefault(x => string.Equals(x.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value, tableName, StringComparison.OrdinalIgnoreCase));
    }

    private bool TryGetTable(string tableName, out A.Table table)
    {
        table = null!;

        var frame = FindTableFrame(tableName);
        if (frame?.Graphic?.GraphicData?.GetFirstChild<A.Table>() is not A.Table foundTable)
        {
            return false;
        }

        table = foundTable;
        return true;
    }

    private bool TryGetTableCell(string tableName, int rowIndex, int columnIndex, out A.TableCell cell)
    {
        cell = null!;
        if (!TryGetTable(tableName, out var table))
        {
            return false;
        }

        if (!TryGetElementAt(table.Elements<A.TableRow>(), rowIndex, out var row))
        {
            return false;
        }

        if (!TryGetElementAt(row.Elements<A.TableCell>(), columnIndex, out var resolvedCell))
        {
            return false;
        }

        cell = resolvedCell;
        return true;
    }

    private static bool IsTableFrame(P.GraphicFrame frame)
    {
        return string.Equals(frame.Graphic?.GraphicData?.Uri?.Value, TableGraphicDataUri, StringComparison.Ordinal);
    }

    private static bool TryGetElementAt<T>(IEnumerable<T> source, int index, out T element)
    {
        if (index < 0)
        {
            element = default!;
            return false;
        }

        var currentIndex = 0;
        foreach (var candidate in source)
        {
            if (currentIndex == index)
            {
                element = candidate;
                return true;
            }

            currentIndex++;
        }

        element = default!;
        return false;
    }

    private static P.TextBody BuildPresentationTextBody(IReadOnlyList<PptxParagraph> paragraphs, PptxTextBodyOptions? options)
    {
        var body = new P.TextBody(BuildBodyProperties(options), new A.ListStyle());
        foreach (var paragraph in BuildParagraphs(paragraphs))
        {
            body.Append(paragraph);
        }

        return body;
    }

    private static A.TextBody BuildDrawingTextBody(IReadOnlyList<PptxParagraph> paragraphs, PptxTextBodyOptions? options)
    {
        var body = new A.TextBody(BuildBodyProperties(options), new A.ListStyle());
        foreach (var paragraph in BuildParagraphs(paragraphs))
        {
            body.Append(paragraph);
        }

        return body;
    }

    private static IEnumerable<A.Paragraph> BuildParagraphs(IReadOnlyList<PptxParagraph> paragraphs)
    {
        if (paragraphs.Count == 0)
        {
            yield return new A.Paragraph(new A.EndParagraphRunProperties { Language = "en-US", Dirty = false });
            yield break;
        }

        foreach (var paragraph in paragraphs)
        {
            yield return BuildParagraph(paragraph);
        }
    }

    private static A.Paragraph BuildParagraph(PptxParagraph paragraph)
    {
        var result = new A.Paragraph();
        result.ParagraphProperties = BuildParagraphProperties(paragraph);

        foreach (var run in paragraph.Runs)
        {
            result.Append(new A.Run(BuildRunProperties(run), new A.Text(run.Text)));
        }

        result.Append(new A.EndParagraphRunProperties { Language = "en-US", Dirty = false });
        return result;
    }

    private static A.ParagraphProperties BuildParagraphProperties(PptxParagraph paragraph)
    {
        var properties = new A.ParagraphProperties
        {
            Alignment = MapTextAlignment(paragraph.Alignment),
            Level = paragraph.Level
        };

        if (paragraph.LeftMargin.HasValue)
        {
            properties.LeftMargin = paragraph.LeftMargin.Value;
        }

        if (paragraph.Indent.HasValue)
        {
            properties.Indent = paragraph.Indent.Value;
        }

        if (paragraph.LineSpacingPercent.HasValue)
        {
            properties.Append(new A.LineSpacing(new A.SpacingPercent { Val = paragraph.LineSpacingPercent.Value }));
        }

        if (paragraph.SpaceBeforePoints.HasValue)
        {
            properties.Append(new A.SpaceBefore(new A.SpacingPoints { Val = paragraph.SpaceBeforePoints.Value * 100 }));
        }

        if (paragraph.SpaceAfterPoints.HasValue)
        {
            properties.Append(new A.SpaceAfter(new A.SpacingPoints { Val = paragraph.SpaceAfterPoints.Value * 100 }));
        }

        AppendBulletProperties(properties, paragraph.Bullet);

        return properties;
    }

    private static void AppendBulletProperties(A.ParagraphProperties properties, PptxBulletOptions? bullet)
    {
        if (bullet is null || bullet.Type == PptxBulletType.None)
        {
            properties.Append(new A.NoBullet());
            return;
        }

        properties.Append(new A.BulletFont { Typeface = bullet.FontFamily });

        if (bullet.Type == PptxBulletType.Symbol)
        {
            properties.Append(new A.CharacterBullet { Char = bullet.Character.ToString() });
            return;
        }

        properties.Append(new A.AutoNumberedBullet
        {
            Type = A.TextAutoNumberSchemeValues.ArabicPeriod,
            StartAt = bullet.StartAt
        });
    }

    private static A.RunProperties BuildRunProperties(PptxTextRun run)
    {
        var properties = new A.RunProperties
        {
            Language = "en-US",
            FontSize = run.FontSize,
            Bold = run.Bold,
            Italic = run.Italic,
            Underline = run.Underline ? A.TextUnderlineValues.Single : A.TextUnderlineValues.None,
            Dirty = false
        };

        properties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = run.Color.ToHex() }));
        properties.Append(new A.LatinFont { Typeface = run.FontFamily });
        return properties;
    }

    private static A.BodyProperties BuildBodyProperties(PptxTextBodyOptions? options)
    {
        options ??= new PptxTextBodyOptions();

        var properties = new A.BodyProperties
        {
            LeftInset = options.MarginLeft,
            TopInset = options.MarginTop,
            RightInset = options.MarginRight,
            BottomInset = options.MarginBottom,
            Anchor = MapTextAnchor(options.Anchor)
        };

        if (options.VerticalText != PptxVerticalTextMode.Horizontal)
        {
            properties.Vertical = MapVerticalText(options.VerticalText);
        }

        switch (options.AutoFit)
        {
            case PptxTextAutoFitMode.Normal:
                properties.Append(new A.NormalAutoFit());
                break;
            case PptxTextAutoFitMode.Shape:
                properties.Append(new A.ShapeAutoFit());
                break;
            default:
                properties.Append(new A.NoAutoFit());
                break;
        }

        return properties;
    }

    private static A.TextAlignmentTypeValues MapTextAlignment(PptxTextAlignment alignment)
    {
        return alignment switch
        {
            PptxTextAlignment.Center => A.TextAlignmentTypeValues.Center,
            PptxTextAlignment.Right => A.TextAlignmentTypeValues.Right,
            PptxTextAlignment.Justify => A.TextAlignmentTypeValues.Justified,
            PptxTextAlignment.Distributed => A.TextAlignmentTypeValues.Distributed,
            _ => A.TextAlignmentTypeValues.Left
        };
    }

    private static A.TextAnchoringTypeValues MapTextAnchor(PptxTextAnchor anchor)
    {
        return anchor switch
        {
            PptxTextAnchor.Middle => A.TextAnchoringTypeValues.Center,
            PptxTextAnchor.Bottom => A.TextAnchoringTypeValues.Bottom,
            _ => A.TextAnchoringTypeValues.Top
        };
    }

    private static A.TextVerticalValues MapVerticalText(PptxVerticalTextMode mode)
    {
        return mode switch
        {
            PptxVerticalTextMode.Vertical => A.TextVerticalValues.Vertical,
            PptxVerticalTextMode.Vertical270 => A.TextVerticalValues.Vertical270,
            PptxVerticalTextMode.WordArtVertical => A.TextVerticalValues.WordArtVertical,
            _ => A.TextVerticalValues.Horizontal
        };
    }

    private static A.Table BuildTable(PptxRect rect, int rows, int columns, PptxTableOptions options)
    {
        var table = new A.Table();
        table.Append(BuildTableProperties(options));
        table.Append(BuildTableGrid(rect.Width, columns, options));

        var rowHeight = rect.Height / rows;
        for (var rowIndex = 0; rowIndex < rows; rowIndex++)
        {
            var row = new A.TableRow { Height = rowHeight };
            for (var columnIndex = 0; columnIndex < columns; columnIndex++)
            {
                row.Append(CreateTableCell(PptxTableCellOptions.FromText($"R{rowIndex + 1}C{columnIndex + 1}")));
            }

            table.Append(row);
        }

        return table;
    }

    private static A.TableProperties BuildTableProperties(PptxTableOptions options)
    {
        var properties = new A.TableProperties
        {
            FirstRow = options.FirstRow,
            BandRow = options.BandRow
        };

        if (!string.IsNullOrWhiteSpace(options.StyleId))
        {
            properties.Append(new A.TableStyleId { Text = options.StyleId });
        }

        return properties;
    }

    private static A.TableGrid BuildTableGrid(long totalWidth, int columns, PptxTableOptions options)
    {
        var widths = options.ColumnWidths;
        if (widths is not null && widths.Count != columns)
        {
            throw new ArgumentException("Column width count must match the number of columns.", nameof(options));
        }

        var grid = new A.TableGrid();

        if (widths is not null)
        {
            foreach (var width in widths)
            {
                grid.Append(new A.GridColumn { Width = width });
            }

            return grid;
        }

        var defaultWidth = totalWidth / columns;
        for (var index = 0; index < columns; index++)
        {
            grid.Append(new A.GridColumn { Width = defaultWidth });
        }

        return grid;
    }

    private static A.TableCell CreateTableCell(PptxTableCellOptions options)
    {
        return new A.TableCell(
            BuildDrawingTextBody(options.Paragraphs, options.TextOptions),
            BuildTableCellProperties(options));
    }

    private static A.TableCellProperties BuildTableCellProperties(PptxTableCellOptions options)
    {
        var properties = new A.TableCellProperties();

        if (options.FillColor.HasValue)
        {
            properties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = options.FillColor.Value.ToHex() }));
        }

        if (options.BorderColor.HasValue)
        {
            properties.LeftBorderLineProperties = CreateBorderLine<A.LeftBorderLineProperties>(options.BorderColor.Value, options.BorderWidthEmu);
            properties.RightBorderLineProperties = CreateBorderLine<A.RightBorderLineProperties>(options.BorderColor.Value, options.BorderWidthEmu);
            properties.TopBorderLineProperties = CreateBorderLine<A.TopBorderLineProperties>(options.BorderColor.Value, options.BorderWidthEmu);
            properties.BottomBorderLineProperties = CreateBorderLine<A.BottomBorderLineProperties>(options.BorderColor.Value, options.BorderWidthEmu);
        }

        return properties;
    }

    private static TBorder CreateBorderLine<TBorder>(PptxColor color, int borderWidthEmu)
        where TBorder : A.LinePropertiesType, new()
    {
        var border = new TBorder { Width = Math.Max(1, borderWidthEmu) };
        border.Append(new A.SolidFill(new A.RgbColorModelHex { Val = color.ToHex() }));
        return border;
    }

    private static A.TableCellProperties EnsureTableCellProperties(A.TableCell cell)
    {
        if (cell.GetFirstChild<A.TableCellProperties>() is A.TableCellProperties existing)
        {
            return existing;
        }

        var created = new A.TableCellProperties();
        cell.Append(created);
        return created;
    }

    private static void ClearMergeProperties(A.TableCell cell)
    {
        cell.RowSpan = null;
        cell.GridSpan = null;
        cell.HorizontalMerge = null;
        cell.VerticalMerge = null;
    }

    private static TableCellMergeState? CloneMergeProperties(A.TableCell cell)
    {
        if (cell.RowSpan is null && cell.GridSpan is null && cell.HorizontalMerge is null && cell.VerticalMerge is null)
        {
            return null;
        }

        return new TableCellMergeState(
            cell.RowSpan?.Value,
            cell.GridSpan?.Value,
            cell.HorizontalMerge?.Value,
            cell.VerticalMerge?.Value);
    }

    private static void ApplyMergeProperties(A.TableCell target, TableCellMergeState? mergeSource)
    {
        if (mergeSource is null)
        {
            return;
        }

        if (mergeSource.Value.RowSpan.HasValue)
        {
            target.RowSpan = mergeSource.Value.RowSpan.Value;
        }

        if (mergeSource.Value.GridSpan.HasValue)
        {
            target.GridSpan = mergeSource.Value.GridSpan.Value;
        }

        if (mergeSource.Value.HorizontalMerge.HasValue)
        {
            target.HorizontalMerge = mergeSource.Value.HorizontalMerge.Value;
        }

        if (mergeSource.Value.VerticalMerge.HasValue)
        {
            target.VerticalMerge = mergeSource.Value.VerticalMerge.Value;
        }
    }

    private static bool IsTableRangeValid(IReadOnlyList<A.TableRow> rows, int startRow, int startColumn, int rowSpan, int columnSpan)
    {
        if (startRow < 0 || startColumn < 0 || startRow + rowSpan > rows.Count)
        {
            return false;
        }

        var requiredColumns = startColumn + columnSpan;
        for (var rowIndex = startRow; rowIndex < startRow + rowSpan; rowIndex++)
        {
            var count = 0;
            foreach (var _ in rows[rowIndex].Elements<A.TableCell>())
            {
                count++;
                if (count >= requiredColumns)
                {
                    break;
                }
            }

            if (count < requiredColumns)
            {
                return false;
            }
        }

        return true;
    }

    private static bool TryResolveMergedRegion(IReadOnlyList<A.TableRow> rows, int rowIndex, int columnIndex, out int startRow, out int startColumn, out int rowSpan, out int columnSpan)
    {
        startRow = rowIndex;
        startColumn = columnIndex;
        rowSpan = 1;
        columnSpan = 1;

        if (rowIndex < 0 || rowIndex >= rows.Count)
        {
            return false;
        }

        for (var row = 0; row < rows.Count; row++)
        {
            var column = 0;
            foreach (var cell in rows[row].Elements<A.TableCell>())
            {
                var resolvedRowSpan = cell.RowSpan?.Value ?? 1;
                var resolvedColumnSpan = cell.GridSpan?.Value ?? 1;

                if (resolvedRowSpan <= 1 && resolvedColumnSpan <= 1)
                {
                    column++;
                    continue;
                }

                if (rowIndex >= row && rowIndex < row + resolvedRowSpan && columnIndex >= column && columnIndex < column + resolvedColumnSpan)
                {
                    startRow = row;
                    startColumn = column;
                    rowSpan = resolvedRowSpan;
                    columnSpan = resolvedColumnSpan;
                    return true;
                }

                column++;
            }
        }

        return false;
    }

    private readonly record struct TableCellMergeState(int? RowSpan, int? GridSpan, bool? HorizontalMerge, bool? VerticalMerge);

    private ImagePart CreateImagePartByExtension(string extension)
    {
        return extension switch
        {
            // Device and common raster formats
            ".png" => _slidePart.AddImagePart("image/png"),
            ".jpg" or ".jpeg" or ".jfif" or ".jpe" => _slidePart.AddImagePart("image/jpeg"),
            ".gif" => _slidePart.AddImagePart("image/gif"),
            ".bmp" or ".dib" or ".rle" => _slidePart.AddImagePart("image/bmp"),
            ".tif" or ".tiff" => _slidePart.AddImagePart("image/tiff"),

            // Vector and metafile formats
            ".emf" => _slidePart.AddImagePart("image/x-emf"),
            ".wmf" => _slidePart.AddImagePart("image/x-wmf"),
            ".emz" => _slidePart.AddImagePart("image/x-emz"),
            ".wmz" => _slidePart.AddImagePart("image/x-wmz"),
            ".svg" => _slidePart.AddImagePart("image/svg+xml"),
            ".ico" => _slidePart.AddImagePart("image/x-icon"),

            // Modern formats shown in PowerPoint picker
            ".heif" => _slidePart.AddImagePart("image/heif"),
            ".heic" => _slidePart.AddImagePart("image/heic"),
            ".hif" => _slidePart.AddImagePart("image/heif"),
            ".avif" => _slidePart.AddImagePart("image/avif"),
            ".webp" => _slidePart.AddImagePart("image/webp"),

            _ => throw new NotSupportedException($"Unsupported image extension: {extension}")
        };
    }

    private static string NormalizeExtension(string extension)
    {
        if (string.IsNullOrWhiteSpace(extension))
        {
            throw new ArgumentException("File extension cannot be null or empty.", nameof(extension));
        }

        var normalized = extension.Trim();
        return normalized.StartsWith('.')
            ? normalized.ToLowerInvariant()
            : $".{normalized.ToLowerInvariant()}";
    }

    private static void EnsureReadableImageStream(Stream imageStream, string operation)
    {
        if (!imageStream.CanRead)
        {
            throw new PptxOperationException(
                operation,
                "Image stream must be readable.",
                detailCode: "IMAGE_STREAM_NOT_READABLE");
        }
    }

    private static void EnsureExtensionAllowed(string extension, string operation)
    {
        if (!PptxRuntimeOptions.InputPolicy.AllowedImageExtensions.Contains(extension))
        {
            throw new PptxOperationException(
                operation,
                $"Image extension '{extension}' is not allowed by current input policy.",
                detailCode: "IMAGE_EXTENSION_NOT_ALLOWED",
                targetName: extension);
        }
    }

    private static void ValidateImagePayloadLength(long payloadLength, string operation)
    {
        if (payloadLength <= 0)
        {
            throw new PptxOperationException(
                operation,
                "Image payload cannot be empty.",
                detailCode: "IMAGE_PAYLOAD_EMPTY");
        }

        var maxImageBytes = PptxRuntimeOptions.InputPolicy.MaxImageBytes;
        if (payloadLength > maxImageBytes)
        {
            throw new PptxOperationException(
                operation,
                $"Image payload exceeds maximum allowed size ({maxImageBytes} bytes).",
                detailCode: "IMAGE_PAYLOAD_TOO_LARGE");
        }
    }

    private static string GetExtensionFromMimeType(string mimeType)
    {
        return mimeType.ToLowerInvariant() switch
        {
            "image/png" => ".png",
            "image/jpeg" => ".jpg",
            "image/gif" => ".gif",
            "image/bmp" => ".bmp",
            "image/tiff" => ".tiff",
            "image/svg+xml" => ".svg",
            "image/x-icon" => ".ico",
            "image/heif" => ".heif",
            "image/heic" => ".heic",
            "image/avif" => ".avif",
            "image/webp" => ".webp",
            "image/x-emf" => ".emf",
            "image/x-wmf" => ".wmf",
            _ => throw new NotSupportedException($"Unsupported image MIME type: {mimeType}")
        };
    }

    private static bool HasCrop(PptxPictureOptions options)
    {
        return options.CropLeft > 0 || options.CropTop > 0 || options.CropRight > 0 || options.CropBottom > 0;
    }

    private static A.Outline BuildOutline(PptxLineOptions options)
    {
        var outline = new A.Outline
        {
            Width = Math.Max(1, options.WidthEmu)
        };

        outline.Append(new A.SolidFill(new A.RgbColorModelHex { Val = options.Color.ToHex() }));
        outline.Append(new A.PresetDash { Val = PptxLineMapper.ToDashValue(options.DashStyle) });

        switch (options.JoinStyle)
        {
            case PptxLineJoinStyle.Round:
                outline.Append(new A.Round());
                break;
            case PptxLineJoinStyle.Bevel:
                outline.Append(new A.Bevel());
                break;
            default:
                outline.Append(new A.Miter { Limit = 800000 });
                break;
        }

        outline.Append(new A.HeadEnd
        {
            Type = PptxLineMapper.ToLineEndValue(options.StartArrow.Style),
            Length = PptxLineMapper.ToLineEndLength(options.StartArrow.Length),
            Width = PptxLineMapper.ToLineEndWidth(options.StartArrow.Width)
        });

        outline.Append(new A.TailEnd
        {
            Type = PptxLineMapper.ToLineEndValue(options.EndArrow.Style),
            Length = PptxLineMapper.ToLineEndLength(options.EndArrow.Length),
            Width = PptxLineMapper.ToLineEndWidth(options.EndArrow.Width)
        });

        return outline;
    }

    private static Int32Value ClampPercent(int value)
    {
        return Math.Max(0, Math.Min(100000, value));
    }

    private static Int32Value ClampSignedPercent(int value)
    {
        return Math.Max(-100000, Math.Min(100000, value));
    }

    private static Int32Value NormalizeRotation(int degrees)
    {
        var normalized = degrees % 360;
        if (normalized < 0)
        {
            normalized += 360;
        }

        return normalized * 60000;
    }
        private static Int32Value NormalizeAngle(int degrees)
        {
            var normalized = ((degrees % 360) + 360) % 360;
            return normalized * 60000;
        }

    private uint NextShapeId(P.ShapeTree shapeTree)
    {
        if (_nextShapeId.HasValue)
        {
            var current = _nextShapeId.Value;
            _nextShapeId = current + 1U;
            return current;
        }

        var seed = shapeTree.Descendants<P.NonVisualDrawingProperties>()
            .Select(x => x.Id?.Value ?? 1U)
            .DefaultIfEmpty(1U)
            .Max() + 1U;

        _nextShapeId = seed + 1U;
        return seed;
    }
}