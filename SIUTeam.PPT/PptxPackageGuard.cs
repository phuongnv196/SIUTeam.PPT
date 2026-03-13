using DocumentFormat.OpenXml.Packaging;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

internal static class PptxPackageGuard
{
    private const string OpenOperation = "Open";
    private const string ChartGraphicDataUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    internal static (PresentationPart PresentationPart, SlideMasterPart SlideMasterPart, SlideLayoutPart SlideLayoutPart) ValidateForOpen(
        PresentationDocument document,
        string targetName)
    {
        var presentationPart = document.PresentationPart ?? throw new PptxOperationException(
            OpenOperation,
            "PresentationPart is missing.",
            detailCode: "PRESENTATION_PART_MISSING",
            targetName: targetName);

        var presentation = presentationPart.Presentation ?? throw new PptxOperationException(
            OpenOperation,
            "Presentation root is missing.",
            detailCode: "PRESENTATION_ROOT_MISSING",
            targetName: targetName);

        ValidateSlideRelationships(presentationPart, presentation, targetName);

        var slideMasterPart = presentationPart.SlideMasterParts.FirstOrDefault() ?? throw new PptxOperationException(
            OpenOperation,
            "SlideMasterPart is missing.",
            detailCode: "SLIDE_MASTER_PART_MISSING",
            targetName: targetName);

        EnsurePartInitialized(
            slideMasterPart,
            () => slideMasterPart.SlideMaster,
            "Slide master content is malformed or unreadable.",
            "OPENXML_PART_MALFORMED",
            targetName,
            partName: slideMasterPart.Uri.ToString());

        var slideLayoutPart = slideMasterPart.SlideLayoutParts.FirstOrDefault() ?? throw new PptxOperationException(
            OpenOperation,
            "SlideLayoutPart is missing.",
            detailCode: "SLIDE_LAYOUT_PART_MISSING",
            targetName: targetName);

        EnsurePartInitialized(
            slideLayoutPart,
            () => slideLayoutPart.SlideLayout,
            "Slide layout content is malformed or unreadable.",
            "OPENXML_PART_MALFORMED",
            targetName,
            partName: slideLayoutPart.Uri.ToString());

        return (presentationPart, slideMasterPart, slideLayoutPart);
    }

    internal static TPart ResolveRequiredPartById<TPart>(
        OpenXmlPartContainer container,
        string? relationshipId,
        string operation,
        string missingCode,
        string invalidCode,
        string? targetName = null,
        string? slideName = null)
        where TPart : OpenXmlPart
    {
        if (string.IsNullOrWhiteSpace(relationshipId))
        {
            throw new PptxOperationException(
                operation,
                "Relationship id is missing.",
                detailCode: missingCode,
                slideName: slideName,
                targetName: targetName);
        }

        try
        {
            var part = container.GetPartById(relationshipId);
            if (part is not TPart typedPart)
            {
                throw new PptxOperationException(
                    operation,
                    $"Relationship '{relationshipId}' does not point to the expected part type {typeof(TPart).Name}.",
                    detailCode: invalidCode,
                    slideName: slideName,
                    targetName: targetName);
            }

            return typedPart;
        }
        catch (PptxOperationException)
        {
            throw;
        }
        catch (Exception ex) when (ex is ArgumentOutOfRangeException or InvalidOperationException or OpenXmlPackageException)
        {
            throw new PptxOperationException(
                operation,
                $"Relationship '{relationshipId}' could not be resolved.",
                detailCode: invalidCode,
                slideName: slideName,
                targetName: targetName,
                innerException: ex);
        }
    }

    internal static TRoot EnsurePartInitialized<TRoot>(
        OpenXmlPart part,
        Func<TRoot?> accessor,
        string message,
        string detailCode,
        string? targetName = null,
        string? slideName = null,
        string? partName = null)
        where TRoot : class
    {
        try
        {
            var root = accessor();
            if (root is null)
            {
                throw new PptxOperationException(
                    OpenOperation,
                    message,
                    detailCode: detailCode,
                    slideName: slideName,
                    targetName: targetName ?? partName);
            }

            return root;
        }
        catch (PptxOperationException)
        {
            throw;
        }
        catch (Exception ex) when (ex is InvalidOperationException or OpenXmlPackageException or System.Xml.XmlException or FormatException)
        {
            throw new PptxOperationException(
                OpenOperation,
                message,
                detailCode: detailCode,
                slideName: slideName,
                targetName: targetName ?? partName,
                innerException: ex);
        }
    }

    private static void ValidateSlideRelationships(PresentationPart presentationPart, P.Presentation presentation, string targetName)
    {
        var slideIds = presentation.SlideIdList?.Elements<P.SlideId>().ToList() ?? [];
        var seenRelationshipIds = new HashSet<string>(StringComparer.Ordinal);

        foreach (var slideId in slideIds)
        {
            var relationshipId = slideId.RelationshipId?.Value;
            if (string.IsNullOrWhiteSpace(relationshipId))
            {
                throw new PptxOperationException(
                    OpenOperation,
                    "A slide entry is missing its relationship id.",
                    detailCode: "PRESENTATION_SLIDE_RELATIONSHIP_ID_MISSING",
                    targetName: targetName);
            }

            if (!seenRelationshipIds.Add(relationshipId))
            {
                throw new PptxOperationException(
                    OpenOperation,
                    $"Duplicate slide relationship id '{relationshipId}' was found in the presentation.",
                    detailCode: "PRESENTATION_DUPLICATE_SLIDE_RELATIONSHIP_ID",
                    targetName: targetName);
            }

            var slidePart = ResolveRequiredPartById<SlidePart>(
                presentationPart,
                relationshipId,
                OpenOperation,
                "PRESENTATION_SLIDE_RELATIONSHIP_ID_MISSING",
                "PRESENTATION_SLIDE_PART_ID_INVALID",
                targetName: targetName);

            var slide = EnsurePartInitialized(
                slidePart,
                () => slidePart.Slide,
                "Slide content is malformed or unreadable.",
                "OPENXML_PART_MALFORMED",
                targetName,
                partName: slidePart.Uri.ToString());

            ValidateChartRelationships(slidePart, slide, targetName);
        }
    }

    private static void ValidateChartRelationships(SlidePart slidePart, P.Slide slide, string targetName)
    {
        foreach (var chartFrame in slide.Descendants<P.GraphicFrame>())
        {
            var graphicData = chartFrame.Graphic?.GraphicData;
            if (!string.Equals(graphicData?.Uri?.Value, ChartGraphicDataUri, StringComparison.Ordinal))
            {
                continue;
            }

            var shapeName = chartFrame.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value;
            var chartReference = graphicData?.Descendants<C.ChartReference>().FirstOrDefault();
            var chartPart = ResolveRequiredPartById<ChartPart>(
                slidePart,
                chartReference?.Id?.Value,
                OpenOperation,
                "SLIDE_CHART_RELATIONSHIP_ID_MISSING",
                "SLIDE_CHART_PART_ID_INVALID",
                targetName: targetName,
                slideName: shapeName);

            var chartSpace = EnsurePartInitialized(
                chartPart,
                () => chartPart.ChartSpace,
                "Chart part is malformed or unreadable.",
                "OPENXML_PART_MALFORMED",
                targetName,
                slideName: shapeName,
                partName: chartPart.Uri.ToString());

            if (chartSpace.GetFirstChild<C.Chart>() is null)
            {
                throw new PptxOperationException(
                    OpenOperation,
                    "Chart part does not contain a chart root element.",
                    detailCode: "OPENXML_PART_MALFORMED",
                    slideName: shapeName,
                    targetName: targetName);
            }
        }
    }
}