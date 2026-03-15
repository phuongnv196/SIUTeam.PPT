using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;
using Dsp = DocumentFormat.OpenXml.Office.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

// ────────────────────────────────────────────────────────────────────────────
// Public options class for the native SmartArt rendering path
// ────────────────────────────────────────────────────────────────────────────

/// <summary>
/// Options for the native SmartArt path (Phase 4).
/// </summary>
public sealed class PptxNativeSmartArtOptions
{
    /// <summary>Position and size of the SmartArt graphic frame on the slide.</summary>
    public PptxRect Bounds { get; init; } = PptxRect.FromPixels(80, 160, 960, 220);

    /// <summary>Color/style preset used to select built-in URNs.</summary>
    public PptxSmartArtStylePreset StylePreset { get; init; } = PptxSmartArtStylePreset.None;

    /// <summary>Override the layout URN. When null, derived from LayoutType.</summary>
    public string? LayoutUrnOverride { get; init; }

    /// <summary>Override the colors URN. When null, derived from StylePreset.</summary>
    public string? ColorsUrnOverride { get; init; }

    /// <summary>Override the quick-style URN. When null, derived from StylePreset.</summary>
    public string? QuickStyleUrnOverride { get; init; }
}

// ────────────────────────────────────────────────────────────────────────────
// Public API surface — partial class PptxSlide (native path)
// ────────────────────────────────────────────────────────────────────────────

public partial class PptxSlide
{
    /// <summary>
    /// Adds a native SmartArt graphic frame using Open XML diagram parts.
    /// This is the Phase 4 implementation path.
    /// </summary>
    public PptxSlide AddNativeSmartArt(
        IEnumerable<string> items,
        PptxSmartArtLayoutType layout = PptxSmartArtLayoutType.Process,
        PptxNativeSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(items);

        var list = items.ToList();
        if (list.Count == 0)
        {
            throw new ArgumentException("Items must contain at least one entry.", nameof(items));
        }

        var nodes = list
            .Select((text, i) => new PptxSmartArtNode { Id = $"n{i + 1}", Text = text ?? string.Empty })
            .ToArray();

        return AddNativeSmartArt(new PptxSmartArtDefinition { LayoutType = layout, Nodes = nodes }, options);
    }

    /// <summary>
    /// Adds a native SmartArt graphic frame from a full definition.
    /// </summary>
    public PptxSlide AddNativeSmartArt(
        PptxSmartArtDefinition definition,
        PptxNativeSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(definition);

        if (definition.Nodes.Count == 0)
        {
            throw new ArgumentException("SmartArt definition must contain at least one node.", nameof(definition));
        }

        ValidateNativeDefinitionIntegrity(definition);

        options ??= new PptxNativeSmartArtOptions();
        return ExecuteNativeBuild(definition, options);
    }

    /// <summary>
    /// Adds a native SmartArt from a typed collection. Supports List and Process layouts.
    /// </summary>
    public PptxSlide AddNativeSmartArtFromCollection<T>(
        IEnumerable<T> items,
        Func<T, string> labelSelector,
        PptxSmartArtLayoutType layout = PptxSmartArtLayoutType.Process,
        PptxNativeSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(items);
        ArgumentNullException.ThrowIfNull(labelSelector);

        if (layout is not (PptxSmartArtLayoutType.List or PptxSmartArtLayoutType.Process))
        {
            throw new ArgumentException(
                "Collection helper supports List and Process layouts only.",
                nameof(layout));
        }

        var nodes = items
            .Select((item, i) => new PptxSmartArtNode
            {
                Id = $"n{i + 1}",
                Text = labelSelector(item) ?? string.Empty,
            })
            .ToArray();

        if (nodes.Length == 0)
        {
            throw new ArgumentException("Collection must contain at least one item.", nameof(items));
        }

        return AddNativeSmartArt(new PptxSmartArtDefinition { LayoutType = layout, Nodes = nodes }, options);
    }

    /// <summary>
    /// Adds a native Hierarchy SmartArt from parent-child records.
    /// </summary>
    public PptxSlide AddNativeOrgChartSmartArtFromParentChild<T>(
        IEnumerable<T> items,
        Func<T, string> idSelector,
        Func<T, string?> parentIdSelector,
        Func<T, string>? textSelector = null,
        PptxNativeSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(items);
        ArgumentNullException.ThrowIfNull(idSelector);
        ArgumentNullException.ThrowIfNull(parentIdSelector);

        var list = items.ToList();
        if (list.Count == 0)
        {
            throw new ArgumentException("Org chart source must contain at least one item.", nameof(items));
        }

        var usedIds = new HashSet<string>(StringComparer.Ordinal);
        var nodes = list
            .Select(item =>
            {
                var id = NormalizeNodeId(idSelector(item), nameof(idSelector));
                if (!usedIds.Add(id))
                {
                    throw new ArgumentException($"Duplicate org chart id '{id}' is not supported.", nameof(items));
                }

                return new PptxSmartArtNode
                {
                    Id = id,
                    ParentId = NormalizeNodeIdOrNull(parentIdSelector(item)),
                    Text = ResolveNodeText(item, textSelector),
                };
            })
            .ToArray();

        return AddNativeSmartArt(
            new PptxSmartArtDefinition { LayoutType = PptxSmartArtLayoutType.Hierarchy, Nodes = nodes },
            options);
    }

    /// <summary>
    /// Adds a native Hierarchy SmartArt from a tree structure.
    /// </summary>
    public PptxSlide AddNativeOrgChartSmartArtFromTree<T>(
        IEnumerable<T> roots,
        Func<T, IEnumerable<T>?> childrenSelector,
        Func<T, string>? textSelector = null,
        Func<T, string>? idSelector = null,
        PptxNativeSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(roots);
        ArgumentNullException.ThrowIfNull(childrenSelector);

        var rootList = roots.ToList();
        if (rootList.Count == 0)
        {
            throw new ArgumentException("Tree roots must contain at least one item.", nameof(roots));
        }

        var queue = new Queue<(T Item, string? ParentId)>();
        foreach (var root in rootList)
        {
            queue.Enqueue((root, null));
        }

        var nodes = new List<PptxSmartArtNode>();
        var usedIds = new HashSet<string>(StringComparer.Ordinal);
        var visitedObjects = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var autoId = 0;

        while (queue.Count > 0)
        {
            var (item, parentId) = queue.Dequeue();

            if (item is object itemObj && !typeof(T).IsValueType && !visitedObjects.Add(itemObj))
            {
                continue;
            }

            var id = idSelector is null
                ? $"n{++autoId}"
                : NormalizeNodeId(idSelector(item), nameof(idSelector));

            if (!usedIds.Add(id))
            {
                throw new ArgumentException($"Duplicate org chart id '{id}' is not supported.", nameof(roots));
            }

            nodes.Add(new PptxSmartArtNode
            {
                Id = id,
                ParentId = parentId,
                Text = ResolveNodeText(item, textSelector),
            });

            var children = childrenSelector(item);
            if (children is null) continue;

            foreach (var child in children)
            {
                queue.Enqueue((child, id));
            }
        }

        return AddNativeSmartArt(
            new PptxSmartArtDefinition { LayoutType = PptxSmartArtLayoutType.Hierarchy, Nodes = nodes },
            options);
    }

    // ── Core dispatch ──────────────────────────────────────────────────────

    private PptxSlide ExecuteNativeBuild(PptxSmartArtDefinition definition, PptxNativeSmartArtOptions options)
    {
        var bounds = options.Bounds;
        var shapeTree = _slidePart.Slide!.CommonSlideData!.ShapeTree!;
        var shapeId = NextShapeId(shapeTree);

        NativeSmartArtBuilder.Build(_slidePart, definition, options, shapeId, bounds.X, bounds.Y, bounds.Width, bounds.Height);

        Slide.Save();
        return this;
    }

    private static void ValidateNativeDefinitionIntegrity(PptxSmartArtDefinition definition)
    {
        var nodeIds = new HashSet<string>(StringComparer.Ordinal);
        var orderedNodeIds = new string[definition.Nodes.Count];

        for (var i = 0; i < definition.Nodes.Count; i++)
        {
            var node = definition.Nodes[i];
            if (node is null)
            {
                throw new ArgumentException($"Node at index {i} must not be null.", nameof(definition));
            }

            var id = node.Id?.Trim();
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException($"Node at index {i} must have a non-empty Id.", nameof(definition));
            }

            if (!nodeIds.Add(id))
            {
                throw new ArgumentException($"Duplicate SmartArt node id '{id}' is not supported.", nameof(definition));
            }

            orderedNodeIds[i] = id;
        }

        if (definition.LayoutType != PptxSmartArtLayoutType.Hierarchy)
        {
            return;
        }

        for (var i = 0; i < definition.Nodes.Count; i++)
        {
            var node = definition.Nodes[i]!;
            var nodeId = orderedNodeIds[i];
            var parentId = node.ParentId?.Trim();

            if (string.IsNullOrWhiteSpace(parentId))
            {
                continue;
            }

            if (StringComparer.Ordinal.Equals(parentId, nodeId))
            {
                throw new ArgumentException($"Hierarchy node '{nodeId}' cannot reference itself as parent.", nameof(definition));
            }

            if (!nodeIds.Contains(parentId))
            {
                throw new ArgumentException(
                    $"Hierarchy node '{nodeId}' references missing parent '{parentId}'.",
                    nameof(definition));
            }
        }
    }
}

// ────────────────────────────────────────────────────────────────────────────
// Internal builder — orchestrates all diagram parts
// ────────────────────────────────────────────────────────────────────────────

internal static partial class NativeSmartArtBuilder
{
    // URN constants — layout
    private const string UrnList1 = "urn:microsoft.com/office/officeart/2005/8/layout/list1";
    private const string UrnVList5 = "urn:microsoft.com/office/officeart/2005/8/layout/vList5";
    private const string UrnChevronList = "urn:microsoft.com/office/officeart/2005/8/layout/chevronList";
    private const string UrnOrgChart1 = "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1";
    private const string UrnCycle1 = "urn:microsoft.com/office/officeart/2005/8/layout/cycle1";
    private const string UrnMatrix1 = "urn:microsoft.com/office/officeart/2005/8/layout/matrix1";
    private const string UrnRadialList1 = "urn:microsoft.com/office/officeart/2005/8/layout/radialList1";
    private const string UrnPyramid1 = "urn:microsoft.com/office/officeart/2005/8/layout/pyramid1";

    // URN constants — colors
    private const string UrnColorful1 = "urn:microsoft.com/office/officeart/2005/8/colors/colorful1";
    private const string UrnColorful3 = "urn:microsoft.com/office/officeart/2005/8/colors/colorful3";
    private const string UrnDarkLine1 = "urn:microsoft.com/office/officeart/2005/8/colors/darkLine1";

    // URN constants — quick-style
    private const string UrnSimple1 = "urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1";
    private const string UrnSimple2 = "urn:microsoft.com/office/officeart/2005/8/quickstyle/simple2";
    private const string UrnIntense1 = "urn:microsoft.com/office/officeart/2005/8/quickstyle/intense1";

    // Extension URI for persist-layout reference inside DataPart extLst
    private const string PersistLayoutExtUri = "{DAB15C6E-C864-4FB8-8B3E-DEDDA89B3C19}";
    private const string DspNs = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    internal static void Build(
        SlidePart slidePart,
        PptxSmartArtDefinition definition,
        PptxNativeSmartArtOptions options,
        uint shapeId,
        long x, long y, long cx, long cy)
    {
        var layoutUrn = options.LayoutUrnOverride ?? ResolveLayoutUrn(definition.LayoutType);
        var colorsUrn = options.ColorsUrnOverride ?? ResolveColorsUrn(options.StylePreset);
        var styleUrn = options.QuickStyleUrnOverride ?? ResolveStyleUrn(options.StylePreset);

        var partGraph = DiagramRelationshipOrchestrator.Create(slidePart);

        // ── 3. Feed content into each part ──────────────────────────────────
        DiagramDataPartBuilder.Feed(partGraph.DataPart, definition, partGraph.PersistRelId);
        DiagramLayoutPartBuilder.Feed(partGraph.LayoutPart, layoutUrn, definition.LayoutType);
        DiagramColorsPartBuilder.Feed(partGraph.ColorsPart, colorsUrn);
        DiagramStylePartBuilder.Feed(partGraph.StylePart, styleUrn);
        DiagramPersistLayoutPartBuilder.Feed(partGraph.PersistLayoutPart);

        // ── 5. Append graphicFrame to slide shape tree ──────────────────────
        var shapeTree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        var frame = BuildGraphicFrame(shapeId, x, y, cx, cy, partGraph.DataRelId, partGraph.LayoutRelId, partGraph.StyleRelId, partGraph.ColorsRelId);
        shapeTree.Append(frame);
    }

    // ── URN resolution helpers ─────────────────────────────────────────────

    private static string ResolveLayoutUrn(PptxSmartArtLayoutType layout) =>
        layout switch
        {
            PptxSmartArtLayoutType.List => UrnList1,
            PptxSmartArtLayoutType.Process => UrnChevronList,
            PptxSmartArtLayoutType.Hierarchy => UrnOrgChart1,
            PptxSmartArtLayoutType.Cycle => UrnCycle1,
            PptxSmartArtLayoutType.Matrix => UrnMatrix1,
            PptxSmartArtLayoutType.Relationship => UrnRadialList1,
            PptxSmartArtLayoutType.Pyramid => UrnPyramid1,
            _ => UrnList1,
        };

    private static string ResolveColorsUrn(PptxSmartArtStylePreset preset) =>
        preset switch
        {
            PptxSmartArtStylePreset.Natural => UrnColorful3,
            PptxSmartArtStylePreset.Contrast => UrnDarkLine1,
            _ => UrnColorful1,
        };

    private static string ResolveStyleUrn(PptxSmartArtStylePreset preset) =>
        preset switch
        {
            PptxSmartArtStylePreset.Natural => UrnSimple2,
            PptxSmartArtStylePreset.Contrast => UrnIntense1,
            _ => UrnSimple1,
        };

    // ── GraphicFrame builder ───────────────────────────────────────────────

    private static P.GraphicFrame BuildGraphicFrame(
        uint shapeId,
        long x, long y, long cx, long cy,
        string dmRid, string loRid, string qsRid, string csRid)
    {
        var frame = new P.GraphicFrame();

        // Non-visual properties
        var nvGfp = new P.NonVisualGraphicFrameProperties(
            new P.NonVisualDrawingProperties { Id = shapeId, Name = $"SmartArt {shapeId}" },
            new P.NonVisualGraphicFrameDrawingProperties(),
            new P.ApplicationNonVisualDrawingProperties());
        frame.Append(nvGfp);

        // Transform
        var xfrm = new P.Transform(
            new A.Offset { X = x, Y = y },
            new A.Extents { Cx = cx, Cy = cy });
        frame.Append(xfrm);

        // Graphic with diagram data
        var relIds = new Dgm.RelationshipIds
        {
            DataPart = dmRid,
            LayoutPart = loRid,
            StylePart = qsRid,
            ColorPart = csRid,
        };
        relIds.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

        var graphicData = new A.GraphicData
        {
            Uri = "http://schemas.openxmlformats.org/drawingml/2006/diagram",
        };
        graphicData.Append(relIds);

        var graphic = new A.Graphic();
        graphic.Append(graphicData);
        frame.Append(graphic);

        return frame;
    }
}

internal static class DiagramRelationshipOrchestrator
{
    internal static NativeSmartArtPartGraph Create(SlidePart slidePart)
    {
        var dataPart = slidePart.AddNewPart<DiagramDataPart>();
        var layoutPart = slidePart.AddNewPart<DiagramLayoutDefinitionPart>();
        var colorsPart = slidePart.AddNewPart<DiagramColorsPart>();
        var stylePart = slidePart.AddNewPart<DiagramStylePart>();
        var persistLayoutPart = slidePart.AddNewPart<DiagramPersistLayoutPart>();

        return new NativeSmartArtPartGraph(
            dataPart,
            layoutPart,
            colorsPart,
            stylePart,
            persistLayoutPart,
            slidePart.GetIdOfPart(dataPart),
            slidePart.GetIdOfPart(layoutPart),
            slidePart.GetIdOfPart(colorsPart),
            slidePart.GetIdOfPart(stylePart),
            slidePart.GetIdOfPart(persistLayoutPart));
    }
}

internal sealed record NativeSmartArtPartGraph(
    DiagramDataPart DataPart,
    DiagramLayoutDefinitionPart LayoutPart,
    DiagramColorsPart ColorsPart,
    DiagramStylePart StylePart,
    DiagramPersistLayoutPart PersistLayoutPart,
    string DataRelId,
    string LayoutRelId,
    string ColorsRelId,
    string StyleRelId,
    string PersistRelId);

// ────────────────────────────────────────────────────────────────────────────
// DiagramDataPartBuilder — builds dgm:dataModel XML with nodes + edges
// ────────────────────────────────────────────────────────────────────────────

internal static class DiagramDataPartBuilder
{
    private const string DgmNs = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string DspNs = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    internal static void Feed(DiagramDataPart part, PptxSmartArtDefinition definition, string persistRelId)
    {
        var xml = BuildXml(definition, persistRelId);
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    private static string BuildXml(PptxSmartArtDefinition definition, string persistRelId)
    {
        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append($"<dgm:dataModel xmlns:dgm=\"{DgmNs}\" xmlns:a=\"{ANs}\">");

        // ── ptLst ──────────────────────────────────────────────────────────
        sb.Append("<dgm:ptLst>");

        // Root document point
        var rootGuid = NewGuid();
        sb.Append($"<dgm:pt modelId=\"{rootGuid}\" type=\"doc\"/>");

        // Node GUIDs indexed by caller Id
        var nodeGuids = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var node in definition.Nodes)
        {
            nodeGuids[node.Id] = NewGuid();
        }

        // Node points
        foreach (var node in definition.Nodes)
        {
            var guid = nodeGuids[node.Id];
            var safeText = EscapeXml(node.Text ?? string.Empty);
            sb.Append($"<dgm:pt modelId=\"{guid}\" type=\"node\">");
            sb.Append("<dgm:prSet/>");
            sb.Append("<dgm:spPr/>");
            sb.Append("<dgm:t>");
            sb.Append("<a:bodyPr/>");
            sb.Append("<a:lstStyle/>");
            sb.Append($"<a:p><a:r><a:t>{safeText}</a:t></a:r></a:p>");
            sb.Append("</dgm:t>");
            sb.Append("</dgm:pt>");
        }

        sb.Append("</dgm:ptLst>");

        // ── cxnLst ────────────────────────────────────────────────────────
        sb.Append("<dgm:cxnLst>");

        if (definition.LayoutType == PptxSmartArtLayoutType.Hierarchy)
        {
            // Hierarchy: parent-child edges using cxn type="parOf"
            for (var i = 0; i < definition.Nodes.Count; i++)
            {
                var node = definition.Nodes[i];
                var srcGuid = node.ParentId is not null && nodeGuids.TryGetValue(node.ParentId, out var pg)
                    ? pg
                    : rootGuid;
                var srcOrd = GetSrcOrd(definition, node.ParentId, i);
                var destGuid = nodeGuids[node.Id];
                var cxnGuid = NewGuid();
                sb.Append($"<dgm:cxn modelId=\"{cxnGuid}\" type=\"parOf\" srcId=\"{srcGuid}\" destId=\"{destGuid}\" srcOrd=\"{srcOrd}\" destOrd=\"0\"/>");
            }
        }
        else
        {
            // Linear layouts: connect root to each node in order
            for (var i = 0; i < definition.Nodes.Count; i++)
            {
                var node = definition.Nodes[i];
                var cxnGuid = NewGuid();
                sb.Append($"<dgm:cxn modelId=\"{cxnGuid}\" type=\"parOf\" srcId=\"{rootGuid}\" destId=\"{nodeGuids[node.Id]}\" srcOrd=\"{i}\" destOrd=\"0\"/>");
            }
        }

        sb.Append("</dgm:cxnLst>");

        sb.Append("<dgm:bg/>");
        sb.Append("<dgm:whole/>");

        // ── extLst — reference to DiagramPersistLayoutPart ─────────────────
        sb.Append("<dgm:extLst>");
        sb.Append($"<a:ext uri=\"{NativeSmartArtBuilder.GetPersistExtUri()}\">");
        sb.Append($"<dsp:dataModelExt xmlns:dsp=\"{DspNs}\" relId=\"{EscapeXml(persistRelId)}\" minVer=\"12.0\"/>");
        sb.Append("</a:ext>");
        sb.Append("</dgm:extLst>");

        sb.Append("</dgm:dataModel>");
        return sb.ToString();
    }

    private static int GetSrcOrd(PptxSmartArtDefinition definition, string? parentId, int currentIndex)
    {
        if (parentId is null)
        {
            // Count how many nodes have no parent before this node
            return definition.Nodes.Take(currentIndex).Count(n => n.ParentId is null);
        }

        // Count how many nodes share the same parent before this one
        return definition.Nodes.Take(currentIndex).Count(n => StringComparer.Ordinal.Equals(n.ParentId, parentId));
    }

    private static string NewGuid() => $"{{{Guid.NewGuid().ToString("D").ToUpperInvariant()}}}";

    private static string EscapeXml(string text) =>
        text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
}

// ────────────────────────────────────────────────────────────────────────────
// DiagramLayoutPartBuilder — feeds layout definition XML
// ────────────────────────────────────────────────────────────────────────────

internal static class DiagramLayoutPartBuilder
{
    private const string DgmNs = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    internal static void Feed(DiagramLayoutDefinitionPart part, string layoutUrn, PptxSmartArtLayoutType layoutType)
    {
        var catType = ResolveCatType(layoutType);
        var xml = BuildLayoutXml(layoutUrn, catType);
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    private static string ResolveCatType(PptxSmartArtLayoutType t) =>
        t switch
        {
            PptxSmartArtLayoutType.Hierarchy => "hierarchy",
            PptxSmartArtLayoutType.Cycle => "cycle",
            PptxSmartArtLayoutType.Matrix => "matrix",
            PptxSmartArtLayoutType.Relationship => "relationship",
            PptxSmartArtLayoutType.Pyramid => "pyramid",
            _ => "list",
        };

    private static string BuildLayoutXml(string uniqueId, string catType)
    {
        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append($"<dgm:layoutDef xmlns:dgm=\"{DgmNs}\" xmlns:a=\"{ANs}\" xmlns:r=\"{RNs}\" uniqueId=\"{uniqueId}\">");
        sb.Append("<dgm:title val=\"\"/>");
        sb.Append("<dgm:desc val=\"\"/>");
        sb.Append($"<dgm:catLst><dgm:cat type=\"{catType}\" pri=\"100\"/></dgm:catLst>");

        // sampData — minimal data model placeholder
        sb.Append("<dgm:sampData>");
        sb.Append("<dgm:dataModel>");
        sb.Append("<dgm:ptLst>");
        sb.Append("<dgm:pt modelId=\"0\" type=\"doc\"/>");
        sb.Append("<dgm:pt modelId=\"1\"><dgm:prSet phldr=\"1\"/></dgm:pt>");
        sb.Append("<dgm:pt modelId=\"2\"><dgm:prSet phldr=\"1\"/></dgm:pt>");
        sb.Append("<dgm:pt modelId=\"3\"><dgm:prSet phldr=\"1\"/></dgm:pt>");
        sb.Append("</dgm:ptLst>");
        sb.Append("<dgm:cxnLst>");
        sb.Append("<dgm:cxn modelId=\"4\" srcId=\"0\" destId=\"1\" srcOrd=\"0\" destOrd=\"0\"/>");
        sb.Append("<dgm:cxn modelId=\"5\" srcId=\"0\" destId=\"2\" srcOrd=\"1\" destOrd=\"0\"/>");
        sb.Append("<dgm:cxn modelId=\"6\" srcId=\"0\" destId=\"3\" srcOrd=\"2\" destOrd=\"0\"/>");
        sb.Append("</dgm:cxnLst>");
        sb.Append("<dgm:bg/>");
        sb.Append("<dgm:whole/>");
        sb.Append("</dgm:dataModel>");
        sb.Append("</dgm:sampData>");

        // styleData — minimal
        sb.Append("<dgm:styleData>");
        sb.Append("<dgm:dataModel>");
        sb.Append("<dgm:ptLst><dgm:pt modelId=\"0\" type=\"doc\"/><dgm:pt modelId=\"1\"/></dgm:ptLst>");
        sb.Append("<dgm:cxnLst><dgm:cxn modelId=\"2\" srcId=\"0\" destId=\"1\" srcOrd=\"0\" destOrd=\"0\"/></dgm:cxnLst>");
        sb.Append("<dgm:bg/><dgm:whole/>");
        sb.Append("</dgm:dataModel>");
        sb.Append("</dgm:styleData>");

        // clrData — minimal
        sb.Append("<dgm:clrData>");
        sb.Append("<dgm:dataModel>");
        sb.Append("<dgm:ptLst><dgm:pt modelId=\"0\" type=\"doc\"/><dgm:pt modelId=\"1\"/></dgm:ptLst>");
        sb.Append("<dgm:cxnLst><dgm:cxn modelId=\"2\" srcId=\"0\" destId=\"1\" srcOrd=\"0\" destOrd=\"0\"/></dgm:cxnLst>");
        sb.Append("<dgm:bg/><dgm:whole/>");
        sb.Append("</dgm:dataModel>");
        sb.Append("</dgm:clrData>");

        // layoutNode — the algorithm definition
        sb.Append(BuildLayoutNode(catType));

        sb.Append("</dgm:layoutDef>");
        return sb.ToString();
    }

    private static string BuildLayoutNode(string catType)
    {
        // Use a snake (linear) algorithm for list/process, linear for hierarchy,
        // and a generic composite for others.
        var algType = catType switch
        {
            "hierarchy" => "hierChild",
            "cycle" => "cycle",
            "matrix" => "lin",
            "pyramid" => "lin",
            "relationship" => "lin",
            _ => "snake",
        };

        var sb = new StringBuilder();
        sb.Append("<dgm:layoutNode name=\"diagram\">");
        sb.Append("<dgm:varLst><dgm:dir/><dgm:resizeHandles val=\"exact\"/></dgm:varLst>");
        sb.Append($"<dgm:alg type=\"{algType}\">");
        if (algType == "snake")
        {
            sb.Append("<dgm:param type=\"grDir\" val=\"tL\"/>");
            sb.Append("<dgm:param type=\"flowDir\" val=\"row\"/>");
            sb.Append("<dgm:param type=\"contDir\" val=\"sameDir\"/>");
            sb.Append("<dgm:param type=\"off\" val=\"ctr\"/>");
        }
        sb.Append("</dgm:alg>");
        sb.Append("<dgm:shape/>");
        sb.Append("<dgm:presOf/>");
        sb.Append("<dgm:constrLst>");
        sb.Append("<dgm:constr type=\"w\" for=\"ch\" forName=\"node\" refType=\"w\"/>");
        sb.Append("<dgm:constr type=\"h\" for=\"ch\" forName=\"node\" refType=\"w\" refFor=\"ch\" refForName=\"node\" fact=\"0.6\"/>");
        sb.Append("</dgm:constrLst>");
        sb.Append("<dgm:ruleLst/>");
        sb.Append("<dgm:forEach name=\"forNodes\" axis=\"ch\" ptType=\"node\">");
        sb.Append("<dgm:layoutNode name=\"node\">");
        sb.Append("<dgm:varLst><dgm:bulletEnabled val=\"1\"/></dgm:varLst>");
        sb.Append("<dgm:alg type=\"tx\"/>");
        sb.Append("<dgm:shape type=\"rect\"/>");
        sb.Append("<dgm:presOf axis=\"desOrSelf\" ptType=\"node\"/>");
        sb.Append("<dgm:constrLst/>");
        sb.Append("<dgm:ruleLst/>");
        sb.Append("</dgm:layoutNode>");
        sb.Append("</dgm:forEach>");
        sb.Append("</dgm:layoutNode>");
        return sb.ToString();
    }
}

// ────────────────────────────────────────────────────────────────────────────
// DiagramColorsPartBuilder — feeds colors definition XML
// ────────────────────────────────────────────────────────────────────────────

internal static class DiagramColorsPartBuilder
{
    private const string DgmNs = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

    internal static void Feed(DiagramColorsPart part, string colorsUrn)
    {
        var xml = BuildXml(colorsUrn);
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    private static string BuildXml(string uniqueId)
    {
        // Minimal valid colors definition using a single style label with
        // scheme-color lists. PowerPoint can remap these when it recognizes
        // the built-in SmartArt URN.
        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append($"<dgm:colorsDef xmlns:dgm=\"{DgmNs}\" xmlns:a=\"{ANs}\" uniqueId=\"{uniqueId}\">");
        sb.Append("<dgm:title val=\"\"/>");
        sb.Append("<dgm:desc val=\"\"/>");
        sb.Append("<dgm:catLst><dgm:cat type=\"colorful\" pri=\"500\"/></dgm:catLst>");
        sb.Append("<dgm:styleLbl name=\"node0\">");
        sb.Append("<dgm:fillClrLst>");
        sb.Append("<a:schemeClr val=\"accent1\"/>");
        sb.Append("<a:schemeClr val=\"accent2\"/>");
        sb.Append("<a:schemeClr val=\"accent3\"/>");
        sb.Append("<a:schemeClr val=\"accent4\"/>");
        sb.Append("<a:schemeClr val=\"accent5\"/>");
        sb.Append("<a:schemeClr val=\"accent6\"/>");
        sb.Append("</dgm:fillClrLst>");
        sb.Append("<dgm:linClrLst>");
        sb.Append("<a:schemeClr val=\"accent1\"><a:shade val=\"50000\"/></a:schemeClr>");
        sb.Append("<a:schemeClr val=\"accent2\"><a:shade val=\"50000\"/></a:schemeClr>");
        sb.Append("<a:schemeClr val=\"accent3\"><a:shade val=\"50000\"/></a:schemeClr>");
        sb.Append("<a:schemeClr val=\"accent4\"><a:shade val=\"50000\"/></a:schemeClr>");
        sb.Append("<a:schemeClr val=\"accent5\"><a:shade val=\"50000\"/></a:schemeClr>");
        sb.Append("<a:schemeClr val=\"accent6\"><a:shade val=\"50000\"/></a:schemeClr>");
        sb.Append("</dgm:linClrLst>");
        sb.Append("<dgm:effectClrLst/>");
        sb.Append("<dgm:txFillClrLst><a:schemeClr val=\"lt1\"/></dgm:txFillClrLst>");
        sb.Append("</dgm:styleLbl>");
        sb.Append("</dgm:colorsDef>");
        return sb.ToString();
    }
}

// ────────────────────────────────────────────────────────────────────────────
// DiagramStylePartBuilder — feeds style (quick-style) definition XML
// ────────────────────────────────────────────────────────────────────────────

internal static class DiagramStylePartBuilder
{
    private const string DgmNs = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

    internal static void Feed(DiagramStylePart part, string styleUrn)
    {
        var xml = BuildXml(styleUrn);
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    private static string BuildXml(string uniqueId)
    {
        // Minimal valid style definition with flat (no-3D) rendering cues.
        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append($"<dgm:styleDef xmlns:dgm=\"{DgmNs}\" xmlns:a=\"{ANs}\" uniqueId=\"{uniqueId}\">");
        sb.Append("<dgm:title val=\"\"/>");
        sb.Append("<dgm:desc val=\"\"/>");
        sb.Append("<dgm:catLst><dgm:cat type=\"simple\" pri=\"10100\"/></dgm:catLst>");
        sb.Append("<dgm:scene3d>");
        sb.Append("<a:camera prst=\"orthographicFront\"/>");
        sb.Append("<a:lightRig rig=\"threePt\" dir=\"t\"/>");
        sb.Append("</dgm:scene3d>");
        // One style label for the default node style
        sb.Append("<dgm:styleLbl name=\"node0\">");
        sb.Append("<dgm:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></dgm:scene3d>");
        sb.Append("<dgm:sp3d/>");
        sb.Append("<dgm:txPr/>");
        sb.Append("<dgm:style>");
        sb.Append("<a:lnRef idx=\"2\"><a:srgbClr val=\"000000\"/></a:lnRef>");
        sb.Append("<a:fillRef idx=\"1\"><a:srgbClr val=\"000000\"/></a:fillRef>");
        sb.Append("<a:effectRef idx=\"0\"><a:srgbClr val=\"000000\"/></a:effectRef>");
        sb.Append("<a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef>");
        sb.Append("</dgm:style>");
        sb.Append("</dgm:styleLbl>");
        sb.Append("</dgm:styleDef>");
        return sb.ToString();
    }
}

// ────────────────────────────────────────────────────────────────────────────
// DiagramPersistLayoutPartBuilder — feeds minimal empty geometry cache
// ────────────────────────────────────────────────────────────────────────────

internal static class DiagramPersistLayoutPartBuilder
{
    private const string DspNs = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string PNs = "http://schemas.openxmlformats.org/presentationml/2006/main";

    internal static void Feed(DiagramPersistLayoutPart part)
    {
        // Minimal empty drawing — PowerPoint will populate geometry on first open.
        var xml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<dsp:drawing xmlns:dsp=\"{DspNs}\">" +
            "<dsp:spTree>" +
            "<p:cNvGrpSpPr xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>" +
            "<p:grpSpPr xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">" +
            $"<a:xfrm xmlns:a=\"{ANs}\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>" +
            "</p:grpSpPr>" +
            "</dsp:spTree>" +
            "</dsp:drawing>";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }
}

// ────────────────────────────────────────────────────────────────────────────
// Internal extension — expose the persist ext URI constant to data builder
// ────────────────────────────────────────────────────────────────────────────

internal static partial class NativeSmartArtBuilder
{
    internal static string GetPersistExtUri() => PersistLayoutExtUri;
}
