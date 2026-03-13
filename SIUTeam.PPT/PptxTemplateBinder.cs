using System.Reflection;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using DrawText = DocumentFormat.OpenXml.Drawing.Text;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

/// <summary>
/// Options governing how the template binder resolves placeholders.
/// </summary>
public sealed class PptxTemplateBindOptions
{
    /// <summary>
    /// When <c>true</c> (default), any unresolved placeholder throws
    /// <see cref="PptxOperationException"/> with code TEMPLATE_UNRESOLVED_PLACEHOLDER.
    /// </summary>
    public bool StrictMode { get; init; } = true;

    /// <summary>
    /// When <c>false</c> and <see cref="StrictMode"/> is <c>false</c>, unresolved
    /// placeholders are left as-is in the output. When <c>true</c>, they are removed.
    /// </summary>
    public bool RemoveUnresolvedPlaceholders { get; init; }
}

/// <summary>
/// Scans all <c>A.Text</c> nodes across every slide and resolves <c>{{key}}</c>
/// placeholders against the provided data model.
/// <para>
/// Supports placeholder resolution both within a single run and across multiple
/// DrawingML runs inside the same paragraph.
/// </para>
/// </summary>
internal static class TemplateBinderEngine
{
    private const string BindOperation = "BindTemplate";

    internal static void Bind(PptxDocument document, PresentationPart presentationPart, object data, PptxTemplateBindOptions options)
    {
        var slideIndex = 0;
        while (slideIndex < document.GetSlideCount())
        {
            var orderedSlideParts = GetOrderedSlideParts(presentationPart);
            var slidePart = orderedSlideParts[slideIndex];

            if (TryExpandRepeatedSlide(document, presentationPart, slidePart, slideIndex, data, options, out var consumedSlides))
            {
                slideIndex += consumedSlides;
                continue;
            }

            BindSlidePart(slidePart, data, data, options);
            slideIndex++;
        }
    }

    // ── Per-slide binding ─────────────────────────────────────────────────────

    private static void BindSlidePart(SlidePart slidePart, object context, object rootData, PptxTemplateBindOptions options)
    {
        var slide = slidePart.Slide ?? throw new PptxOperationException(
            BindOperation,
            "Slide content is not initialized.",
            detailCode: "TEMPLATE_SLIDE_NOT_INITIALIZED");

        ExpandRepeatingShapes(slide, context, rootData, options);
        ExpandRepeatingTableRows(slide, context, rootData, options);

        bool modified = false;

        foreach (var paragraph in slide.Descendants<A.Paragraph>().ToList())
        {
            modified |= BindParagraph(paragraph, context, rootData, options);
        }

        if (modified)
            slidePart.Slide.Save();
    }

    private static bool BindParagraph(A.Paragraph paragraph, object context, object rootData, PptxTemplateBindOptions options)
    {
        var textNodes = paragraph.Descendants<DrawText>().ToList();
        if (textNodes.Count == 0)
        {
            return false;
        }

        var combinedOriginal = string.Concat(textNodes.Select(x => x.Text ?? string.Empty));
        if (!combinedOriginal.Contains("{{", StringComparison.Ordinal))
        {
            return false;
        }

        var modified = false;
        foreach (var node in textNodes)
        {
            var original = node.Text;
            if (original is null || !original.Contains("{{", StringComparison.Ordinal))
            {
                continue;
            }

            var replaced = ResolveTemplateText(original, context, rootData, options);
            if (replaced == original)
            {
                continue;
            }

            node.Text = replaced;
            modified = true;
        }

        var combinedAfterNodePass = string.Concat(textNodes.Select(x => x.Text ?? string.Empty));
        if (!combinedAfterNodePass.Contains("{{", StringComparison.Ordinal))
        {
            return modified;
        }

        var reconciled = ResolveTemplateText(combinedAfterNodePass, context, rootData, options);
        if (reconciled == combinedAfterNodePass)
        {
            return modified;
        }

        RewriteParagraphRuns(paragraph, reconciled);
        return true;
    }

    private static bool TryExpandRepeatedSlide(
        PptxDocument document,
        PresentationPart presentationPart,
        SlidePart slidePart,
        int slideIndex,
        object rootData,
        PptxTemplateBindOptions options,
        out int consumedSlides)
    {
        consumedSlides = 0;

        if (!TryFindSlideRepeatDirective(slidePart.Slide, out var sequencePath, out var markerShape))
        {
            return false;
        }

        if (!TryResolveEnumerable(rootData, rootData, sequencePath, options, out var items))
        {
            return false;
        }

        if (items.Count == 0)
        {
            document.DeleteSlide(slideIndex);
            return true;
        }

        for (var itemIndex = items.Count - 1; itemIndex >= 1; itemIndex--)
        {
            document.DuplicateSlide(slideIndex);
        }

        var orderedSlideParts = GetOrderedSlideParts(presentationPart);
        for (var itemIndex = 0; itemIndex < items.Count; itemIndex++)
        {
            var repeatedSlidePart = orderedSlideParts[slideIndex + itemIndex];
            RemoveSlideRepeatMarkers(repeatedSlidePart.Slide);
            BindSlidePart(repeatedSlidePart, items[itemIndex] ?? rootData, rootData, options);
        }

        consumedSlides = items.Count;
        return true;
    }

    private static void ExpandRepeatingShapes(P.Slide slide, object context, object rootData, PptxTemplateBindOptions options)
    {
        var shapeTree = slide.CommonSlideData?.ShapeTree;
        if (shapeTree is null)
        {
            return;
        }

        foreach (var shape in shapeTree.Elements<P.Shape>().ToList())
        {
            if (!TryGetShapeRepeatTemplate(shape, out var eachNode))
            {
                continue;
            }

            if (!TryResolveEnumerable(context, rootData, eachNode.Key, options, out var items))
            {
                continue;
            }

            if (items.Count == 0)
            {
                shape.Remove();
                continue;
            }

            var anchor = (DocumentFormat.OpenXml.OpenXmlElement)shape;
            for (var itemIndex = 1; itemIndex < items.Count; itemIndex++)
            {
                var clone = (P.Shape)shape.CloneNode(true);
                AssignNextShapeIdentity(shapeTree, clone, itemIndex);
                OffsetShapeVertically(clone, itemIndex);
                shapeTree.InsertAfter(clone, anchor);
                anchor = clone;
            }

            var expandedShapes = shapeTree.Elements<P.Shape>()
                .Where(x => string.Equals(x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value?.Split('#')[0],
                    shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value,
                    StringComparison.Ordinal))
                .Take(items.Count)
                .ToArray();

            for (var itemIndex = 0; itemIndex < items.Count; itemIndex++)
            {
                RewriteShapeTextBody(expandedShapes[itemIndex], RenderNodes(eachNode.Children, items[itemIndex], rootData, options));
            }
        }
    }

    private static void ExpandRepeatingTableRows(P.Slide slide, object context, object rootData, PptxTemplateBindOptions options)
    {
        foreach (var table in slide.Descendants<A.Table>().ToList())
        {
            foreach (var row in table.Elements<A.TableRow>().ToList())
            {
                if (!TryGetRowRepeatTemplate(row, out var sequencePath, out var templateCells))
                {
                    continue;
                }

                if (!TryResolveEnumerable(context, rootData, sequencePath, options, out var items))
                {
                    continue;
                }

                if (items.Count == 0)
                {
                    row.Remove();
                    continue;
                }

                var anchor = (DocumentFormat.OpenXml.OpenXmlElement)row;
                for (var itemIndex = 1; itemIndex < items.Count; itemIndex++)
                {
                    var clone = (A.TableRow)row.CloneNode(true);
                    table.InsertAfter(clone, anchor);
                    anchor = clone;
                }

                var rows = table.Elements<A.TableRow>().ToList();
                var startIndex = rows.IndexOf(row);
                for (var itemIndex = 0; itemIndex < items.Count; itemIndex++)
                {
                    BindExpandedTableRow(rows[startIndex + itemIndex], templateCells, items[itemIndex], rootData, options);
                }
            }
        }
    }

    private static void BindExpandedTableRow(
        A.TableRow row,
        IReadOnlyDictionary<int, EachBlockNode> templateCells,
        object? context,
        object rootData,
        PptxTemplateBindOptions options)
    {
        var cells = row.Elements<A.TableCell>().ToList();
        for (var cellIndex = 0; cellIndex < cells.Count; cellIndex++)
        {
            if (templateCells.TryGetValue(cellIndex, out var eachNode))
            {
                RewriteTableCellTextBody(cells[cellIndex], RenderNodes(eachNode.Children, context, rootData, options));
            }
        }
    }

    private static void RewriteParagraphRuns(A.Paragraph paragraph, string text)
    {
        var paragraphProperties = paragraph.ParagraphProperties is null
            ? null
            : (A.ParagraphProperties)paragraph.ParagraphProperties.CloneNode(true);
        var firstRunProperties = paragraph.Descendants<A.RunProperties>().FirstOrDefault();
        var endParagraphRunProperties = paragraph.GetFirstChild<A.EndParagraphRunProperties>();

        paragraph.RemoveAllChildren();

        if (paragraphProperties is not null)
        {
            paragraph.Append(paragraphProperties);
        }

        var textElement = new A.Text { Text = text };

        if (firstRunProperties is not null)
        {
            paragraph.Append(new A.Run((A.RunProperties)firstRunProperties.CloneNode(true), textElement));
        }
        else
        {
            paragraph.Append(new A.Run(textElement));
        }

        paragraph.Append(endParagraphRunProperties is null
            ? new A.EndParagraphRunProperties { Language = "en-US", Dirty = false }
            : (A.EndParagraphRunProperties)endParagraphRunProperties.CloneNode(true));
    }

    private static string ResolveTemplateText(string input, object? context, object rootData, PptxTemplateBindOptions options)
    {
        return RenderNodes(ParseTemplate(input), context, rootData, options);
    }

    private static string RenderNodes(IReadOnlyList<TemplateNode> nodes, object? context, object rootData, PptxTemplateBindOptions options)
    {
        var builder = new StringBuilder();
        foreach (var node in nodes)
        {
            builder.Append(node switch
            {
                TextNode text => text.Text,
                PlaceholderNode placeholder => RenderPlaceholder(placeholder, context, rootData, options),
                IfBlockNode conditional => RenderIfBlock(conditional, context, rootData, options),
                EachBlockNode each => RenderEachBlock(each, context, rootData, options),
                _ => string.Empty,
            });
        }

        return builder.ToString();
    }

    private static string RenderPlaceholder(PlaceholderNode placeholder, object? context, object rootData, PptxTemplateBindOptions options)
    {
        if (TryResolveWithFallback(context, rootData, placeholder.Key, out var value))
        {
            return value?.ToString() ?? string.Empty;
        }

        if (options.StrictMode)
        {
            throw new PptxOperationException(
                BindOperation,
                $"Template placeholder '{{{{{placeholder.Key}}}}}' could not be resolved. No matching key found in the data model.",
                detailCode: "TEMPLATE_UNRESOLVED_PLACEHOLDER",
                targetName: placeholder.Key);
        }

        return options.RemoveUnresolvedPlaceholders ? string.Empty : placeholder.Raw;
    }

    private static string RenderIfBlock(IfBlockNode conditional, object? context, object rootData, PptxTemplateBindOptions options)
    {
        if (!TryResolveWithFallback(context, rootData, conditional.Key, out var resolved))
        {
            if (options.StrictMode)
            {
                throw new PptxOperationException(
                    BindOperation,
                    $"Template condition '{{{{#if {conditional.Key}}}}}' could not be resolved. No matching key found in the data model.",
                    detailCode: "TEMPLATE_UNRESOLVED_PLACEHOLDER",
                    targetName: conditional.Key);
            }

            return options.RemoveUnresolvedPlaceholders ? string.Empty : conditional.Raw;
        }

        return IsTruthy(resolved)
            ? RenderNodes(conditional.Children, context, rootData, options)
            : string.Empty;
    }

    private static string RenderEachBlock(EachBlockNode each, object? context, object rootData, PptxTemplateBindOptions options)
    {
        if (!TryResolveEnumerable(context, rootData, each.Key, options, out var items))
        {
            return options.RemoveUnresolvedPlaceholders ? string.Empty : each.Raw;
        }

        var builder = new StringBuilder();
        foreach (var item in items)
        {
            builder.Append(RenderNodes(each.Children, item, rootData, options));
        }

        return builder.ToString();
    }

    private static bool TryResolveWithFallback(object? context, object rootData, string key, out object? value)
    {
        if (string.Equals(key, "this", StringComparison.OrdinalIgnoreCase))
        {
            value = context;
            return context is not null;
        }

        if (TryResolvePathObject(context, key, out value))
        {
            return true;
        }

        if (!ReferenceEquals(context, rootData) && TryResolvePathObject(rootData, key, out value))
        {
            return true;
        }

        value = null;
        return false;
    }

    private static bool TryResolveEnumerable(object? context, object rootData, string key, PptxTemplateBindOptions options, out List<object?> items)
    {
        items = [];
        if (!TryResolveWithFallback(context, rootData, key, out var resolved))
        {
            if (options.StrictMode)
            {
                throw new PptxOperationException(
                    BindOperation,
                    $"Template repeat '{{{{#each {key}}}}}' could not be resolved. No matching key found in the data model.",
                    detailCode: "TEMPLATE_UNRESOLVED_PLACEHOLDER",
                    targetName: key);
            }

            return false;
        }

        if (resolved is string || resolved is not System.Collections.IEnumerable sequence)
        {
            if (options.StrictMode)
            {
                throw new PptxOperationException(
                    BindOperation,
                    $"Template repeat '{{{{#each {key}}}}}' requires an enumerable value.",
                    detailCode: "TEMPLATE_EACH_NOT_ENUMERABLE",
                    targetName: key);
            }

            return false;
        }

        foreach (var item in sequence)
        {
            items.Add(item);
        }

        return true;
    }

    private static bool TryResolvePathObject(object? current, string path, out object? value)
    {
        value = null;
        if (current is null)
        {
            return false;
        }

        object? resolved = current;
        foreach (var segment in path.Split('.', StringSplitOptions.RemoveEmptyEntries))
        {
            if (!TryResolveSegmentValue(resolved, segment, out resolved))
            {
                return false;
            }
        }

        value = resolved;
        return true;
    }

    private static bool TryResolveSegmentValue(object? current, string segment, out object? value)
    {
        value = null;
        if (current is null)
        {
            return false;
        }

        if (current is IDictionary<string, object?> objectDictionary &&
            objectDictionary.TryGetValue(segment, out value))
        {
            return true;
        }

        if (current is IDictionary<string, string> stringDictionary &&
            stringDictionary.TryGetValue(segment, out var stringValue))
        {
            value = stringValue;
            return true;
        }

        if (current is System.Collections.IDictionary dictionary)
        {
            foreach (System.Collections.DictionaryEntry entry in dictionary)
            {
                if (entry.Key is string key && string.Equals(key, segment, StringComparison.OrdinalIgnoreCase))
                {
                    value = entry.Value;
                    return true;
                }
            }
        }

        var property = current.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .FirstOrDefault(p => p.CanRead && string.Equals(p.Name, segment, StringComparison.OrdinalIgnoreCase));

        if (property is null)
        {
            return false;
        }

        value = property.GetValue(current);
        return true;
    }

    private static bool IsTruthy(object? value)
    {
        return value switch
        {
            null => false,
            bool b => b,
            string s => !string.IsNullOrWhiteSpace(s),
            sbyte n => n != 0,
            byte n => n != 0,
            short n => n != 0,
            ushort n => n != 0,
            int n => n != 0,
            uint n => n != 0,
            long n => n != 0,
            ulong n => n != 0,
            float n => Math.Abs(n) > float.Epsilon,
            double n => Math.Abs(n) > double.Epsilon,
            decimal n => n != 0,
            System.Collections.IEnumerable e => e.GetEnumerator().MoveNext(),
            _ => true,
        };
    }

    private static bool TryFindSlideRepeatDirective(P.Slide slide, out string key, out P.Shape markerShape)
    {
        key = string.Empty;
        markerShape = null!;

        foreach (var shape in slide.Descendants<P.Shape>())
        {
            if (!TryParseSingleEachBlock(GetShapeText(shape), out var eachNode) || eachNode.Children.Count != 0)
            {
                continue;
            }

            key = eachNode.Key;
            markerShape = shape;
            return true;
        }

        return false;
    }

    private static void RemoveSlideRepeatMarkers(P.Slide? slide)
    {
        if (slide is null)
        {
            return;
        }

        foreach (var shape in slide.Descendants<P.Shape>().ToList())
        {
            if (TryParseSingleEachBlock(GetShapeText(shape), out var eachNode) && eachNode.Children.Count == 0)
            {
                shape.Remove();
            }
        }
    }

    private static bool TryGetShapeRepeatTemplate(P.Shape shape, out EachBlockNode eachNode)
    {
        return TryParseSingleEachBlock(GetShapeText(shape), out eachNode) && eachNode.Children.Count > 0;
    }

    private static bool TryGetRowRepeatTemplate(A.TableRow row, out string sequencePath, out IReadOnlyDictionary<int, EachBlockNode> templateCells)
    {
        sequencePath = string.Empty;
        var map = new Dictionary<int, EachBlockNode>();

        var cells = row.Elements<A.TableCell>().ToList();
        for (var i = 0; i < cells.Count; i++)
        {
            var text = GetTableCellText(cells[i]);
            if (!TryParseSingleEachBlock(text, out var eachNode) || eachNode.Children.Count == 0)
            {
                continue;
            }

            if (string.IsNullOrWhiteSpace(sequencePath))
            {
                sequencePath = eachNode.Key;
            }
            else if (!string.Equals(sequencePath, eachNode.Key, StringComparison.Ordinal))
            {
                templateCells = new Dictionary<int, EachBlockNode>();
                return false;
            }

            map[i] = eachNode;
        }

        templateCells = map;
        return map.Count > 0;
    }

    private static bool TryParseSingleEachBlock(string text, out EachBlockNode eachNode)
    {
        var nodes = ParseTemplate(text);
        if (nodes.Count == 1 && nodes[0] is EachBlockNode parsed)
        {
            eachNode = parsed;
            return true;
        }

        eachNode = null!;
        return false;
    }

    private static IReadOnlyList<SlidePart> GetOrderedSlideParts(PresentationPart presentationPart)
    {
        var slideIds = presentationPart.Presentation?.SlideIdList?.Elements<P.SlideId>().ToList() ?? [];
        return slideIds
            .Select(x => PptxPackageGuard.ResolveRequiredPartById<SlidePart>(
                presentationPart,
                x.RelationshipId?.Value,
                BindOperation,
                "PRESENTATION_SLIDE_RELATIONSHIP_ID_MISSING",
                "PRESENTATION_SLIDE_PART_ID_INVALID"))
            .ToList();
    }

    private static string GetShapeText(P.Shape shape)
    {
        return JoinParagraphText(shape.TextBody?.Elements<A.Paragraph>());
    }

    private static string GetTableCellText(A.TableCell cell)
    {
        return JoinParagraphText(cell.TextBody?.Elements<A.Paragraph>());
    }

    private static string JoinParagraphText(IEnumerable<A.Paragraph>? paragraphs)
    {
        if (paragraphs is null)
        {
            return string.Empty;
        }

        return string.Join("\n", paragraphs.Select(paragraph =>
            string.Concat(paragraph.Descendants<DrawText>().Select(x => x.Text ?? string.Empty))));
    }

    private static void AssignNextShapeIdentity(P.ShapeTree shapeTree, P.Shape shape, int itemIndex)
    {
        var maxId = shapeTree.Descendants<P.NonVisualDrawingProperties>()
            .Select(x => x.Id?.Value ?? 1U)
            .DefaultIfEmpty(1U)
            .Max();

        var drawingProperties = shape.NonVisualShapeProperties?.NonVisualDrawingProperties;
        if (drawingProperties is not null)
        {
            drawingProperties.Id = maxId + 1U;
            var currentName = drawingProperties.Name?.Value ?? $"Repeated Shape {maxId + 1U}";
            drawingProperties.Name = $"{currentName}#{itemIndex + 1}";
        }
    }

    private static void OffsetShapeVertically(P.Shape shape, int itemIndex)
    {
        var transform = shape.ShapeProperties?.GetFirstChild<A.Transform2D>();
        var offset = transform?.Offset;
        var extents = transform?.Extents;
        if (offset is null || extents is null)
        {
            return;
        }

        offset.Y = (offset.Y?.Value ?? 0L) + ((extents.Cy?.Value ?? 0L) * itemIndex);
    }

    private static void RewriteShapeTextBody(P.Shape shape, string text)
    {
        if (shape.TextBody is null)
        {
            return;
        }

        RewriteTextBodyParagraphs(shape.TextBody, text);
    }

    private static void RewriteTableCellTextBody(A.TableCell cell, string text)
    {
        if (cell.TextBody is null)
        {
            return;
        }

        RewriteTextBodyParagraphs(cell.TextBody, text);
    }

    private static void RewriteTextBodyParagraphs(DocumentFormat.OpenXml.OpenXmlCompositeElement textBody, string text)
    {
        var paragraphs = textBody.Elements<A.Paragraph>().ToList();
        var paragraphProperties = paragraphs.FirstOrDefault()?.ParagraphProperties is A.ParagraphProperties pp
            ? (A.ParagraphProperties)pp.CloneNode(true)
            : null;
        var runProperties = paragraphs.SelectMany(x => x.Elements<A.Run>())
            .Select(x => x.RunProperties)
            .FirstOrDefault() is A.RunProperties rp
            ? (A.RunProperties)rp.CloneNode(true)
            : null;
        var endParagraphProperties = paragraphs.FirstOrDefault()?.GetFirstChild<A.EndParagraphRunProperties>() is A.EndParagraphRunProperties end
            ? (A.EndParagraphRunProperties)end.CloneNode(true)
            : new A.EndParagraphRunProperties { Language = "en-US", Dirty = false };

        foreach (var paragraph in paragraphs)
        {
            textBody.RemoveChild(paragraph);
        }

        var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n');
        if (lines.Length == 0)
        {
            lines = [string.Empty];
        }

        foreach (var line in lines)
        {
            var paragraph = new A.Paragraph();
            if (paragraphProperties is not null)
            {
                paragraph.ParagraphProperties = (A.ParagraphProperties)paragraphProperties.CloneNode(true);
            }

            if (runProperties is not null)
            {
                paragraph.Append(new A.Run((A.RunProperties)runProperties.CloneNode(true), new A.Text(line)));
            }
            else
            {
                paragraph.Append(new A.Run(new A.Text(line)));
            }

            paragraph.Append((A.EndParagraphRunProperties)endParagraphProperties.CloneNode(true));
            textBody.Append(paragraph);
        }
    }

    private static IReadOnlyList<TemplateNode> ParseTemplate(string input)
    {
        var index = 0;
        return ParseNodes(input, ref index, null);
    }

    private static List<TemplateNode> ParseNodes(string input, ref int index, string? expectedClose)
    {
        var nodes = new List<TemplateNode>();

        while (index < input.Length)
        {
            var open = input.IndexOf("{{", index, StringComparison.Ordinal);
            if (open < 0)
            {
                if (index < input.Length)
                {
                    nodes.Add(new TextNode(input[index..]));
                }

                index = input.Length;
                break;
            }

            if (open > index)
            {
                nodes.Add(new TextNode(input[index..open]));
            }

            var close = input.IndexOf("}}", open + 2, StringComparison.Ordinal);
            if (close < 0)
            {
                nodes.Add(new TextNode(input[open..]));
                index = input.Length;
                break;
            }

            var token = input[(open + 2)..close].Trim();
            index = close + 2;

            if (expectedClose is not null && string.Equals(token, "/" + expectedClose, StringComparison.Ordinal))
            {
                return nodes;
            }

            if (token.StartsWith("#if ", StringComparison.Ordinal))
            {
                var key = token[4..].Trim();
                var children = ParseNodes(input, ref index, "if");
                nodes.Add(new IfBlockNode(key, children));
                continue;
            }

            if (token.StartsWith("#each ", StringComparison.Ordinal))
            {
                var key = token[6..].Trim();
                var children = ParseNodes(input, ref index, "each");
                nodes.Add(new EachBlockNode(key, children));
                continue;
            }

            if (token.StartsWith("/", StringComparison.Ordinal))
            {
                nodes.Add(new TextNode("{{" + token + "}}"));
                continue;
            }

            nodes.Add(new PlaceholderNode(token));
        }

        return nodes;
    }

    private abstract record TemplateNode
    {
        public abstract string Raw { get; }
    }

    private sealed record TextNode(string Text) : TemplateNode
    {
        public override string Raw => Text;
    }

    private sealed record PlaceholderNode(string Key) : TemplateNode
    {
        public override string Raw => $"{{{{{Key}}}}}";
    }

    private sealed record IfBlockNode(string Key, IReadOnlyList<TemplateNode> Children) : TemplateNode
    {
        public override string Raw => $"{{{{#if {Key}}}}}{string.Concat(Children.Select(x => x.Raw))}{{{{/if}}}}";
    }

    private sealed record EachBlockNode(string Key, IReadOnlyList<TemplateNode> Children) : TemplateNode
    {
        public override string Raw => $"{{{{#each {Key}}}}}{string.Concat(Children.Select(x => x.Raw))}{{{{/each}}}}";
    }
}
