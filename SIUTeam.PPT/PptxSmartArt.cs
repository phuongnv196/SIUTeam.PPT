using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

public enum PptxSmartArtLayoutType
{
    List,
    Process,
    Hierarchy,
    Cycle,
    Relationship,
    Matrix,
    Pyramid
}

public enum PptxSmartArtStylePreset
{
    None,
    Professional,
    Natural,
    Contrast
}

public sealed class PptxSmartArtNode
{
    public string Id { get; init; } = string.Empty;
    public string Text { get; init; } = string.Empty;
    public string? ParentId { get; init; }
    public PptxColor? FillColor { get; init; }
    public PptxColor? OutlineColor { get; init; }
}

public sealed class PptxSmartArtEdge
{
    public string SourceId { get; init; } = string.Empty;
    public string TargetId { get; init; } = string.Empty;
}

public sealed class PptxSmartArtDefinition
{
    public PptxSmartArtLayoutType LayoutType { get; init; } = PptxSmartArtLayoutType.Process;
    public IReadOnlyList<PptxSmartArtNode> Nodes { get; init; } = Array.Empty<PptxSmartArtNode>();
    public IReadOnlyList<PptxSmartArtEdge> Edges { get; init; } = Array.Empty<PptxSmartArtEdge>();
}

public sealed class PptxSmartArtOptions
{
    public PptxRect Bounds { get; init; } = PptxRect.FromPixels(80, 160, 960, 220);
    public int NodeFontSize { get; init; } = 1600;
    public PptxColor DefaultNodeFillColor { get; init; } = new(191, 215, 242);
    public PptxColor DefaultNodeOutlineColor { get; init; } = new(68, 114, 196);
    public PptxColor ConnectorColor { get; init; } = new(68, 114, 196);
    public long? NodeGapEmu { get; init; }
    public bool UseRoundedNodes { get; init; } = true;
    public bool ShowConnectors { get; init; } = true;
    public PptxSmartArtStylePreset StylePreset { get; init; } = PptxSmartArtStylePreset.None;
}

public enum PptxSmartArtConvertCode
{
    UnsupportedTopology,
    AmbiguousLayout,
    EmptySelection,
}

public sealed class PptxSmartArtConversionException : InvalidOperationException
{
    public PptxSmartArtConvertCode Code { get; }

    public PptxSmartArtConversionException(PptxSmartArtConvertCode code, string message)
        : base(message)
    {
        Code = code;
    }
}

public sealed class PptxShapeToSmartArtOptions
{
    public PptxSmartArtLayoutType? TargetLayout { get; init; }
    public bool AutoDetectLayout { get; init; } = true;
    public bool KeepOriginalShapesOnFailure { get; init; } = true;
    public bool RemoveOriginalShapesOnSuccess { get; init; } = true;
    public IReadOnlyList<string>? SourceShapeNames { get; init; }
    public PptxSmartArtOptions SmartArtOptions { get; init; } = new();
}

public sealed partial class PptxSlide
{
    public PptxSlide AddSmartArtFromCollection<T>(
        IEnumerable<T> items,
        Func<T, string>? textSelector = null,
        PptxSmartArtLayoutType layoutType = PptxSmartArtLayoutType.Process,
        PptxSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(items);

        if (layoutType is not (PptxSmartArtLayoutType.Process or PptxSmartArtLayoutType.List))
        {
            throw new ArgumentException(
                "Collection helper supports List and Process layouts only.",
                nameof(layoutType));
        }

        var nodes = items
            .Select((item, index) => new PptxSmartArtNode
            {
                Id = $"n{index + 1}",
                Text = ResolveNodeText(item, textSelector),
            })
            .ToArray();

        if (nodes.Length == 0)
        {
            throw new ArgumentException("Collection must contain at least one item.", nameof(items));
        }

        return AddSmartArt(new PptxSmartArtDefinition
        {
            LayoutType = layoutType,
            Nodes = nodes,
        }, options);
    }

    public PptxSlide AddOrgChartSmartArtFromParentChild<T>(
        IEnumerable<T> items,
        Func<T, string> idSelector,
        Func<T, string?> parentIdSelector,
        Func<T, string>? textSelector = null,
        PptxSmartArtOptions? options = null)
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

        return AddSmartArt(new PptxSmartArtDefinition
        {
            LayoutType = PptxSmartArtLayoutType.Hierarchy,
            Nodes = nodes,
        }, options);
    }

    public PptxSlide AddOrgChartSmartArtFromTree<T>(
        IEnumerable<T> roots,
        Func<T, IEnumerable<T>?> childrenSelector,
        Func<T, string>? textSelector = null,
        Func<T, string>? idSelector = null,
        PptxSmartArtOptions? options = null)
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

            if (item is object itemObject && !typeof(T).IsValueType && !visitedObjects.Add(itemObject))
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
            if (children is null)
            {
                continue;
            }

            foreach (var child in children)
            {
                queue.Enqueue((child, id));
            }
        }

        return AddSmartArt(new PptxSmartArtDefinition
        {
            LayoutType = PptxSmartArtLayoutType.Hierarchy,
            Nodes = nodes,
        }, options);
    }

    public PptxSlide AddSmartArt(IEnumerable<string> items, PptxSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(items);

        var nodes = items
            .Select((text, index) => new PptxSmartArtNode
            {
                Id = $"n{index + 1}",
                Text = text ?? string.Empty,
            })
            .ToArray();

        return AddSmartArt(new PptxSmartArtDefinition
        {
            LayoutType = PptxSmartArtLayoutType.Process,
            Nodes = nodes,
        }, options);
    }

    public PptxSlide AddSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(definition);

        if (definition.Nodes.Count == 0)
        {
            throw new ArgumentException("SmartArt definition must contain at least one node.", nameof(definition));
        }

        options ??= new PptxSmartArtOptions();

        return definition.LayoutType switch
        {
            PptxSmartArtLayoutType.List or PptxSmartArtLayoutType.Process => RenderLinearSmartArt(definition, options),
            PptxSmartArtLayoutType.Hierarchy => RenderHierarchySmartArt(definition, options),
            PptxSmartArtLayoutType.Cycle => RenderCycleSmartArt(definition, options),
            PptxSmartArtLayoutType.Matrix or PptxSmartArtLayoutType.Relationship => RenderMatrixSmartArt(definition, options),
            PptxSmartArtLayoutType.Pyramid => RenderPyramidSmartArt(definition, options),
            _ => throw new NotSupportedException($"SmartArt layout '{definition.LayoutType}' is not implemented yet in this Phase 3 baseline."),
        };
    }

    public PptxSlide ConvertShapesToSmartArt(PptxShapeToSmartArtOptions? options = null)
    {
        options ??= new PptxShapeToSmartArtOptions();
        var shapeTree = GetShapeTree();
        var sourceShapes = ResolveSourceShapes(shapeTree, options);

        if (sourceShapes.Count == 0)
        {
            throw new PptxSmartArtConversionException(
                PptxSmartArtConvertCode.EmptySelection,
                "No candidate shapes were found for SmartArt conversion.");
        }

        var originalNodes = sourceShapes
            .Select(CreateSourceNode)
            .Where(x => x is not null)
            .Cast<SourceNode>()
            .ToArray();

        if (originalNodes.Length < 2)
        {
            throw new PptxSmartArtConversionException(
                PptxSmartArtConvertCode.UnsupportedTopology,
                "SmartArt conversion requires at least two shapes with valid geometry.");
        }

        try
        {
            var conversionPlan = BuildConversionPlan(originalNodes, options);
            var definition = BuildDefinitionFromConversionPlan(conversionPlan);

            var bounds = ComputeBounds(conversionPlan.OrderedNodes);
            var smartArtOptions = options.SmartArtOptions;
            var mergedOptions = new PptxSmartArtOptions
            {
                Bounds = bounds,
                NodeFontSize = smartArtOptions.NodeFontSize,
                DefaultNodeFillColor = smartArtOptions.DefaultNodeFillColor,
                DefaultNodeOutlineColor = smartArtOptions.DefaultNodeOutlineColor,
                ConnectorColor = smartArtOptions.ConnectorColor,
                NodeGapEmu = smartArtOptions.NodeGapEmu,
                UseRoundedNodes = smartArtOptions.UseRoundedNodes,
                ShowConnectors = smartArtOptions.ShowConnectors,
                StylePreset = smartArtOptions.StylePreset,
            };

            if (options.RemoveOriginalShapesOnSuccess)
            {
                foreach (var shape in sourceShapes)
                {
                    shapeTree.RemoveChild(shape);
                }

                Slide.Save();
            }

            AddSmartArt(definition, mergedOptions);
            return this;
        }
        catch (PptxSmartArtConversionException)
        {
            if (!options.KeepOriginalShapesOnFailure)
            {
                foreach (var shape in sourceShapes)
                {
                    shapeTree.RemoveChild(shape);
                }

                Slide.Save();
            }

            throw;
        }
    }

    private PptxSlide RenderHierarchySmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions options)
    {
        var style = ResolveStyleProfile(options);
        var levels = BuildHierarchyLevels(definition);
        if (levels.Count <= 1)
        {
            var linearFallback = new PptxSmartArtDefinition
            {
                LayoutType = PptxSmartArtLayoutType.Process,
                Nodes = definition.Nodes,
                Edges = definition.Edges,
            };

            return RenderLinearSmartArt(linearFallback, options);
        }

        var bounds = options.Bounds;
        var rowGap = options.NodeGapEmu ?? Math.Max(18L * 9525L, bounds.Height / 20L);
        var totalRowGap = rowGap * Math.Max(0, levels.Count - 1);
        var rowHeight = (bounds.Height - totalRowGap) / levels.Count;
        if (rowHeight <= 0)
        {
            throw new InvalidOperationException("SmartArt bounds are too small for hierarchy layout.");
        }

        var nodeRects = new Dictionary<string, PptxRect>(StringComparer.Ordinal);
        var visualIndex = 0;
        for (var levelIndex = 0; levelIndex < levels.Count; levelIndex++)
        {
            var levelNodes = levels[levelIndex];
            var count = levelNodes.Count;
            if (count == 0)
            {
                continue;
            }

            var colGap = options.NodeGapEmu ?? Math.Max(16L * 9525L, bounds.Width / 30L);
            var totalColGap = colGap * (count + 1);
            var nodeWidth = (bounds.Width - totalColGap) / count;
            nodeWidth = Math.Max(48L * 9525L, Math.Min(nodeWidth, bounds.Width));

            var nodeHeight = Math.Max(32L * 9525L, (long)(rowHeight * 0.68));
            var y = bounds.Y + (levelIndex * (rowHeight + rowGap)) + Math.Max(0, (rowHeight - nodeHeight) / 2);

            for (var col = 0; col < count; col++)
            {
                var node = levelNodes[col];
                var x = bounds.X + colGap + (col * (nodeWidth + colGap));
                var rect = new PptxRect(x, y, nodeWidth, nodeHeight);
                nodeRects[node.Id] = rect;

                AddShape(
                    rect,
                    options.UseRoundedNodes ? PptxShapeType.RoundRectangle : PptxShapeType.Rectangle,
                    fillColor: ResolveNodeFillColor(node, visualIndex, options, style),
                    lineColor: ResolveNodeOutlineColor(node, style),
                    text: node.Text,
                    fontSize: options.NodeFontSize);

                visualIndex++;
            }
        }

        if (!options.ShowConnectors)
        {
            return this;
        }

        var edges = definition.Edges.Count > 0
            ? definition.Edges
            : BuildHierarchyEdgesFromParents(definition.Nodes);

        var lineOptions = BuildConnectorLineOptions(PptxSmartArtLayoutType.Hierarchy, style);

        foreach (var edge in edges)
        {
            if (!nodeRects.TryGetValue(edge.SourceId, out var sourceRect) ||
                !nodeRects.TryGetValue(edge.TargetId, out var targetRect))
            {
                continue;
            }

            var from = new PptxPoint(sourceRect.X + (sourceRect.Width / 2), sourceRect.Y + sourceRect.Height);
            var to = new PptxPoint(targetRect.X + (targetRect.Width / 2), targetRect.Y);
            AddLine(from, to, lineOptions);
        }

        return this;
    }

    private PptxSlide RenderCycleSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions options)
    {
        var style = ResolveStyleProfile(options);
        var count = definition.Nodes.Count;
        var bounds = options.Bounds;
        var centerX = bounds.X + (bounds.Width / 2);
        var centerY = bounds.Y + (bounds.Height / 2);
        var radiusX = Math.Max(1L, (long)(bounds.Width * 0.38));
        var radiusY = Math.Max(1L, (long)(bounds.Height * 0.38));

        var nodeMaxSize = Math.Max(40L * 9525L, Math.Min(radiusX, radiusY));
        var nodeWidth = Math.Max(36L * 9525L, Math.Min((long)(bounds.Width / Math.Max(2, count)), nodeMaxSize));
        var nodeHeight = Math.Max(30L * 9525L, Math.Min((long)(bounds.Height / Math.Max(2, count)), nodeMaxSize));

        var nodeRects = new Dictionary<string, PptxRect>(StringComparer.Ordinal);
        for (var index = 0; index < count; index++)
        {
            var node = definition.Nodes[index];
            var angle = (-Math.PI / 2.0) + (2.0 * Math.PI * index / Math.Max(1, count));
            var x = centerX + (long)(radiusX * Math.Cos(angle)) - (nodeWidth / 2);
            var y = centerY + (long)(radiusY * Math.Sin(angle)) - (nodeHeight / 2);
            var rect = new PptxRect(x, y, nodeWidth, nodeHeight);
            nodeRects[node.Id] = rect;

            AddShape(
                rect,
                options.UseRoundedNodes ? PptxShapeType.RoundRectangle : PptxShapeType.Ellipse,
                fillColor: ResolveNodeFillColor(node, index, options, style),
                lineColor: ResolveNodeOutlineColor(node, style),
                text: node.Text,
                fontSize: options.NodeFontSize);
        }

        if (!options.ShowConnectors)
        {
            return this;
        }

        var edges = definition.Edges.Count > 0
            ? definition.Edges
            : BuildCycleEdges(definition.Nodes);

        var lineOptions = BuildConnectorLineOptions(PptxSmartArtLayoutType.Cycle, style);

        foreach (var edge in edges)
        {
            if (!nodeRects.TryGetValue(edge.SourceId, out var sourceRect) ||
                !nodeRects.TryGetValue(edge.TargetId, out var targetRect))
            {
                continue;
            }

            var from = new PptxPoint(sourceRect.X + (sourceRect.Width / 2), sourceRect.Y + (sourceRect.Height / 2));
            var to = new PptxPoint(targetRect.X + (targetRect.Width / 2), targetRect.Y + (targetRect.Height / 2));
            AddLine(from, to, lineOptions);
        }

        return this;
    }

    private PptxSlide RenderMatrixSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions options)
    {
        var style = ResolveStyleProfile(options);
        var count = definition.Nodes.Count;
        var bounds = options.Bounds;
        var columns = Math.Max(2, (int)Math.Ceiling(Math.Sqrt(count)));
        var rows = Math.Max(1, (int)Math.Ceiling(count / (double)columns));

        var gapX = options.NodeGapEmu ?? Math.Max(14L * 9525L, bounds.Width / 45L);
        var gapY = options.NodeGapEmu ?? Math.Max(14L * 9525L, bounds.Height / 45L);

        var nodeWidth = (bounds.Width - ((columns + 1L) * gapX)) / columns;
        var nodeHeight = (bounds.Height - ((rows + 1L) * gapY)) / rows;
        if (nodeWidth <= 0 || nodeHeight <= 0)
        {
            throw new InvalidOperationException("SmartArt bounds are too small for matrix layout.");
        }

        var nodeRects = new Dictionary<string, PptxRect>(StringComparer.Ordinal);
        for (var index = 0; index < count; index++)
        {
            var row = index / columns;
            var col = index % columns;
            var node = definition.Nodes[index];
            var x = bounds.X + gapX + (col * (nodeWidth + gapX));
            var y = bounds.Y + gapY + (row * (nodeHeight + gapY));
            var rect = new PptxRect(x, y, nodeWidth, nodeHeight);
            nodeRects[node.Id] = rect;

            AddShape(
                rect,
                options.UseRoundedNodes ? PptxShapeType.RoundRectangle : PptxShapeType.Rectangle,
                fillColor: ResolveNodeFillColor(node, index, options, style),
                lineColor: ResolveNodeOutlineColor(node, style),
                text: node.Text,
                fontSize: options.NodeFontSize);
        }

        if (!options.ShowConnectors || definition.Edges.Count == 0)
        {
            return this;
        }

        var lineOptions = BuildConnectorLineOptions(PptxSmartArtLayoutType.Matrix, style);

        foreach (var edge in definition.Edges)
        {
            if (!nodeRects.TryGetValue(edge.SourceId, out var sourceRect) ||
                !nodeRects.TryGetValue(edge.TargetId, out var targetRect))
            {
                continue;
            }

            var from = new PptxPoint(sourceRect.X + (sourceRect.Width / 2), sourceRect.Y + (sourceRect.Height / 2));
            var to = new PptxPoint(targetRect.X + (targetRect.Width / 2), targetRect.Y + (targetRect.Height / 2));
            AddLine(from, to, lineOptions);
        }

        return this;
    }

    private PptxSlide RenderPyramidSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions options)
    {
        var style = ResolveStyleProfile(options);
        var levels = BuildPyramidLevels(definition);
        if (levels.Count == 0)
        {
            return this;
        }

        var bounds = options.Bounds;
        var rowGap = options.NodeGapEmu ?? Math.Max(14L * 9525L, bounds.Height / 35L);
        var totalRowGap = rowGap * Math.Max(0, levels.Count - 1);
        var rowHeight = (bounds.Height - totalRowGap) / levels.Count;
        if (rowHeight <= 0)
        {
            throw new InvalidOperationException("SmartArt bounds are too small for pyramid layout.");
        }

        var nodeRects = new Dictionary<string, PptxRect>(StringComparer.Ordinal);
        var visualIndex = 0;
        for (var levelIndex = 0; levelIndex < levels.Count; levelIndex++)
        {
            var levelNodes = levels[levelIndex];
            if (levelNodes.Count == 0)
            {
                continue;
            }

            var rowWidthFactor = 0.40 + (0.60 * ((levelIndex + 1.0) / levels.Count));
            var rowUsableWidth = Math.Max(48L * 9525L, (long)(bounds.Width * rowWidthFactor));
            var rowLeft = bounds.X + ((bounds.Width - rowUsableWidth) / 2);

            var colGap = options.NodeGapEmu ?? Math.Max(10L * 9525L, rowUsableWidth / 40L);
            var totalColGap = colGap * (levelNodes.Count + 1L);
            var nodeWidth = (rowUsableWidth - totalColGap) / levelNodes.Count;
            if (nodeWidth <= 0)
            {
                nodeWidth = Math.Max(36L * 9525L, rowUsableWidth / levelNodes.Count);
            }

            var nodeHeight = Math.Max(28L * 9525L, (long)(rowHeight * 0.72));
            var y = bounds.Y + (levelIndex * (rowHeight + rowGap)) + Math.Max(0, (rowHeight - nodeHeight) / 2);

            for (var col = 0; col < levelNodes.Count; col++)
            {
                var node = levelNodes[col];
                var x = rowLeft + colGap + (col * (nodeWidth + colGap));
                var rect = new PptxRect(x, y, nodeWidth, nodeHeight);
                nodeRects[node.Id] = rect;

                AddShape(
                    rect,
                    options.UseRoundedNodes ? PptxShapeType.RoundRectangle : PptxShapeType.Trapezoid,
                    fillColor: ResolveNodeFillColor(node, visualIndex, options, style),
                    lineColor: ResolveNodeOutlineColor(node, style),
                    text: node.Text,
                    fontSize: options.NodeFontSize);

                visualIndex++;
            }
        }

        if (!options.ShowConnectors)
        {
            return this;
        }

        var edges = definition.Edges.Count > 0
            ? definition.Edges
            : BuildHierarchyEdgesFromParents(definition.Nodes);

        var lineOptions = BuildConnectorLineOptions(PptxSmartArtLayoutType.Pyramid, style);

        foreach (var edge in edges)
        {
            if (!nodeRects.TryGetValue(edge.SourceId, out var sourceRect) ||
                !nodeRects.TryGetValue(edge.TargetId, out var targetRect))
            {
                continue;
            }

            var from = new PptxPoint(sourceRect.X + (sourceRect.Width / 2), sourceRect.Y + sourceRect.Height);
            var to = new PptxPoint(targetRect.X + (targetRect.Width / 2), targetRect.Y);
            AddLine(from, to, lineOptions);
        }

        return this;
    }

    private PptxSlide RenderLinearSmartArt(PptxSmartArtDefinition definition, PptxSmartArtOptions options)
    {
        var style = ResolveStyleProfile(options);
        var count = definition.Nodes.Count;
        var bounds = options.Bounds;
        var gap = options.NodeGapEmu ?? Math.Max(20L * 9525L, bounds.Width / 50L);
        var totalGap = gap * Math.Max(0, count - 1);
        var nodeWidth = (bounds.Width - totalGap) / count;

        if (nodeWidth <= 0)
        {
            throw new InvalidOperationException("SmartArt bounds are too small for the requested node count.");
        }

        var nodeHeight = Math.Max(9525L, (long)(bounds.Height * 0.72));
        var nodeY = bounds.Y + Math.Max(0, (bounds.Height - nodeHeight) / 2);

        var nodeRects = new Dictionary<string, PptxRect>(StringComparer.Ordinal);
        var shapeType = options.UseRoundedNodes || definition.LayoutType == PptxSmartArtLayoutType.Process
            ? PptxShapeType.RoundRectangle
            : PptxShapeType.Rectangle;

        for (var index = 0; index < count; index++)
        {
            var node = definition.Nodes[index];
            var nodeX = bounds.X + (index * (nodeWidth + gap));
            var nodeRect = new PptxRect(nodeX, nodeY, nodeWidth, nodeHeight);
            nodeRects[node.Id] = nodeRect;

            AddShape(
                nodeRect,
                shapeType,
                fillColor: ResolveNodeFillColor(node, index, options, style),
                lineColor: ResolveNodeOutlineColor(node, style),
                text: node.Text,
                fontSize: options.NodeFontSize);
        }

        if (!options.ShowConnectors)
        {
            return this;
        }

        var edges = definition.Edges.Count > 0
            ? definition.Edges
            : BuildDefaultLinearEdges(definition.Nodes);

        var lineOptions = BuildConnectorLineOptions(definition.LayoutType, style);

        foreach (var edge in edges)
        {
            if (!nodeRects.TryGetValue(edge.SourceId, out var sourceRect) ||
                !nodeRects.TryGetValue(edge.TargetId, out var targetRect))
            {
                continue;
            }

            var from = new PptxPoint(sourceRect.X + sourceRect.Width, sourceRect.Y + (sourceRect.Height / 2));
            var to = new PptxPoint(targetRect.X, targetRect.Y + (targetRect.Height / 2));
            AddLine(from, to, lineOptions);
        }

        return this;
    }

    private static PptxColor ResolveNodeFillColor(PptxSmartArtNode node, int nodeIndex, PptxSmartArtOptions options, SmartArtStyleProfile style)
    {
        if (node.FillColor is not null)
        {
            return node.FillColor.Value;
        }

        if (style.NodeFillPalette.Count == 0)
        {
            return options.DefaultNodeFillColor;
        }

        return style.NodeFillPalette[nodeIndex % style.NodeFillPalette.Count];
    }

    private static string ResolveNodeText<T>(T item, Func<T, string>? textSelector)
    {
        if (textSelector is not null)
        {
            return textSelector(item) ?? string.Empty;
        }

        return (item as object)?.ToString() ?? string.Empty;
    }

    private static string NormalizeNodeId(string? id, string argumentName)
    {
        if (string.IsNullOrWhiteSpace(id))
        {
            throw new ArgumentException("Node id must be non-empty.", argumentName);
        }

        return id.Trim();
    }

    private static string? NormalizeNodeIdOrNull(string? id)
    {
        return string.IsNullOrWhiteSpace(id) ? null : id.Trim();
    }

    private static PptxColor ResolveNodeOutlineColor(PptxSmartArtNode node, SmartArtStyleProfile style)
    {
        return node.OutlineColor ?? style.NodeOutlineColor;
    }

    private static PptxLineOptions BuildConnectorLineOptions(PptxSmartArtLayoutType layoutType, SmartArtStyleProfile style)
    {
        var usesFlowArrow = layoutType is PptxSmartArtLayoutType.Process or PptxSmartArtLayoutType.Cycle;
        return new PptxLineOptions
        {
            Color = style.ConnectorColor,
            WidthEmu = style.ConnectorWidthEmu,
            DashStyle = style.ConnectorDashStyle,
            EndArrow = usesFlowArrow ? style.FlowArrow : style.NonFlowArrow,
        };
    }

    private static SmartArtStyleProfile ResolveStyleProfile(PptxSmartArtOptions options)
    {
        return options.StylePreset switch
        {
            PptxSmartArtStylePreset.Professional => new SmartArtStyleProfile(
                NodeFillPalette: new[]
                {
                    new PptxColor(226, 238, 255),
                    new PptxColor(206, 225, 250),
                    new PptxColor(184, 210, 246),
                    new PptxColor(164, 195, 239),
                },
                NodeOutlineColor: new PptxColor(54, 91, 163),
                ConnectorColor: new PptxColor(54, 91, 163),
                ConnectorWidthEmu: 22860,
                ConnectorDashStyle: PptxLineDashStyle.Solid,
                FlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.Triangle, PptxArrowheadLength.Long, PptxArrowheadWidth.Medium),
                NonFlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.None, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium)),

            PptxSmartArtStylePreset.Natural => new SmartArtStyleProfile(
                NodeFillPalette: new[]
                {
                    new PptxColor(230, 245, 234),
                    new PptxColor(209, 234, 214),
                    new PptxColor(190, 221, 196),
                    new PptxColor(173, 208, 179),
                },
                NodeOutlineColor: new PptxColor(61, 124, 86),
                ConnectorColor: new PptxColor(61, 124, 86),
                ConnectorWidthEmu: 19050,
                ConnectorDashStyle: PptxLineDashStyle.LongDash,
                FlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.Stealth, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium),
                NonFlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.None, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium)),

            PptxSmartArtStylePreset.Contrast => new SmartArtStyleProfile(
                NodeFillPalette: new[]
                {
                    new PptxColor(255, 230, 201),
                    new PptxColor(255, 213, 172),
                    new PptxColor(255, 192, 138),
                    new PptxColor(255, 174, 112),
                },
                NodeOutlineColor: new PptxColor(170, 78, 24),
                ConnectorColor: new PptxColor(170, 78, 24),
                ConnectorWidthEmu: 22860,
                ConnectorDashStyle: PptxLineDashStyle.Dash,
                FlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.Open, PptxArrowheadLength.Long, PptxArrowheadWidth.Wide),
                NonFlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.None, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium)),

            _ => new SmartArtStyleProfile(
                NodeFillPalette: new[]
                {
                    options.DefaultNodeFillColor,
                },
                NodeOutlineColor: options.DefaultNodeOutlineColor,
                ConnectorColor: options.ConnectorColor,
                ConnectorWidthEmu: 19050,
                ConnectorDashStyle: PptxLineDashStyle.Solid,
                FlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.Triangle, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium),
                NonFlowArrow: new PptxLineEndStyle(PptxArrowheadStyle.None, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium)),
        };
    }

    private static IReadOnlyList<PptxSmartArtEdge> BuildDefaultLinearEdges(IReadOnlyList<PptxSmartArtNode> nodes)
    {
        if (nodes.Count <= 1)
        {
            return Array.Empty<PptxSmartArtEdge>();
        }

        var edges = new List<PptxSmartArtEdge>(nodes.Count - 1);
        for (var index = 0; index < nodes.Count - 1; index++)
        {
            edges.Add(new PptxSmartArtEdge
            {
                SourceId = nodes[index].Id,
                TargetId = nodes[index + 1].Id,
            });
        }

        return edges;
    }

    private static IReadOnlyList<PptxSmartArtEdge> BuildCycleEdges(IReadOnlyList<PptxSmartArtNode> nodes)
    {
        if (nodes.Count <= 2)
        {
            return BuildDefaultLinearEdges(nodes);
        }

        var edges = new List<PptxSmartArtEdge>(nodes.Count);
        for (var index = 0; index < nodes.Count; index++)
        {
            var next = (index + 1) % nodes.Count;
            edges.Add(new PptxSmartArtEdge
            {
                SourceId = nodes[index].Id,
                TargetId = nodes[next].Id,
            });
        }

        return edges;
    }

    private static IReadOnlyList<PptxSmartArtEdge> BuildHierarchyEdgesFromParents(IReadOnlyList<PptxSmartArtNode> nodes)
    {
        return nodes
            .Where(x => !string.IsNullOrWhiteSpace(x.ParentId))
            .Select(x => new PptxSmartArtEdge
            {
                SourceId = x.ParentId!,
                TargetId = x.Id,
            })
            .ToArray();
    }

    private static IReadOnlyList<IReadOnlyList<PptxSmartArtNode>> BuildHierarchyLevels(PptxSmartArtDefinition definition)
    {
        var nodeById = definition.Nodes.ToDictionary(x => x.Id, StringComparer.Ordinal);
        var children = new Dictionary<string, List<PptxSmartArtNode>>(StringComparer.Ordinal);
        var roots = new List<PptxSmartArtNode>();

        foreach (var node in definition.Nodes)
        {
            if (!string.IsNullOrWhiteSpace(node.ParentId) && nodeById.ContainsKey(node.ParentId!))
            {
                if (!children.TryGetValue(node.ParentId!, out var list))
                {
                    list = new List<PptxSmartArtNode>();
                    children[node.ParentId!] = list;
                }

                list.Add(node);
            }
            else
            {
                roots.Add(node);
            }
        }

        if (roots.Count == 0)
        {
            roots.AddRange(definition.Nodes.Take(1));
        }

        var levels = new List<IReadOnlyList<PptxSmartArtNode>>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        var queue = new Queue<(PptxSmartArtNode Node, int Level)>();
        foreach (var root in roots.OrderBy(x => x.Id, StringComparer.Ordinal))
        {
            queue.Enqueue((root, 0));
        }

        while (queue.Count > 0)
        {
            var (node, level) = queue.Dequeue();
            if (!visited.Add(node.Id))
            {
                continue;
            }

            while (levels.Count <= level)
            {
                levels.Add(new List<PptxSmartArtNode>());
            }

            ((List<PptxSmartArtNode>)levels[level]).Add(node);

            if (children.TryGetValue(node.Id, out var childList))
            {
                foreach (var child in childList.OrderBy(x => x.Id, StringComparer.Ordinal))
                {
                    queue.Enqueue((child, level + 1));
                }
            }
        }

        // Include disconnected nodes as a final level for robustness.
        var disconnected = definition.Nodes.Where(x => !visited.Contains(x.Id)).ToArray();
        if (disconnected.Length > 0)
        {
            levels.Add(disconnected);
        }

        return levels;
    }

    private static IReadOnlyList<IReadOnlyList<PptxSmartArtNode>> BuildPyramidLevels(PptxSmartArtDefinition definition)
    {
        var levels = BuildHierarchyLevels(definition);
        if (levels.Count > 1)
        {
            return levels;
        }

        var nodeCount = definition.Nodes.Count;
        var result = new List<IReadOnlyList<PptxSmartArtNode>>();
        var index = 0;
        var rowSize = 1;

        while (index < nodeCount)
        {
            var take = Math.Min(rowSize, nodeCount - index);
            result.Add(definition.Nodes.Skip(index).Take(take).ToArray());
            index += take;
            rowSize++;
        }

        return result;
    }

    private IReadOnlyList<P.Shape> ResolveSourceShapes(P.ShapeTree shapeTree, PptxShapeToSmartArtOptions options)
    {
        if (options.SourceShapeNames is not null && options.SourceShapeNames.Count > 0)
        {
            var map = shapeTree
                .Elements<P.Shape>()
                .ToDictionary(GetShapeName, StringComparer.OrdinalIgnoreCase);

            var selected = new List<P.Shape>(options.SourceShapeNames.Count);
            foreach (var name in options.SourceShapeNames)
            {
                if (map.TryGetValue(name, out var shape))
                {
                    selected.Add(shape);
                }
            }

            return selected;
        }

        return shapeTree
            .Elements<P.Shape>()
            .Where(x => IsAutoConvertCandidate(x))
            .ToArray();
    }

    private static bool IsAutoConvertCandidate(P.Shape shape)
    {
        var name = GetShapeName(shape);
        if (name.StartsWith("Line ", StringComparison.OrdinalIgnoreCase) ||
            name.StartsWith("Connector ", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        return shape.ShapeProperties?.GetFirstChild<A.Transform2D>() is not null;
    }

    private static string GetShapeName(P.Shape shape)
    {
        return shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value ?? string.Empty;
    }

    private static SourceNode? CreateSourceNode(P.Shape shape)
    {
        var xfrm = shape.ShapeProperties?.GetFirstChild<A.Transform2D>();
        var off = xfrm?.Offset;
        var ext = xfrm?.Extents;
        if (off is null || ext is null || ext.Cx is null || ext.Cy is null)
        {
            return null;
        }

        var rect = new PptxRect(
            off.X?.Value ?? 0,
            off.Y?.Value ?? 0,
            ext.Cx.Value,
            ext.Cy.Value);

        var text = string.Join(
            string.Empty,
            shape.TextBody?.Descendants<A.Text>().Select(x => x.Text) ?? Enumerable.Empty<string>());

        if (string.IsNullOrWhiteSpace(text))
        {
            text = GetShapeName(shape);
        }

        return new SourceNode(GetShapeName(shape), rect, text);
    }

    private static ConversionPlan BuildConversionPlan(IReadOnlyList<SourceNode> nodes, PptxShapeToSmartArtOptions options)
    {
        var targetLayout = options.TargetLayout ?? ResolveTargetLayout(nodes, options);
        return targetLayout switch
        {
            PptxSmartArtLayoutType.Process or PptxSmartArtLayoutType.List => BuildLinearPlan(nodes, targetLayout),
            PptxSmartArtLayoutType.Cycle => BuildCyclePlan(nodes),
            PptxSmartArtLayoutType.Matrix or PptxSmartArtLayoutType.Relationship => BuildMatrixPlan(nodes, targetLayout),
            PptxSmartArtLayoutType.Hierarchy => BuildHierarchyPlan(nodes),
            PptxSmartArtLayoutType.Pyramid => BuildPyramidPlan(nodes),
            _ => throw new PptxSmartArtConversionException(
                PptxSmartArtConvertCode.UnsupportedTopology,
                $"Conversion to layout '{targetLayout}' is not implemented in this phase."),
        };
    }

    private static PptxSmartArtLayoutType ResolveTargetLayout(IReadOnlyList<SourceNode> nodes, PptxShapeToSmartArtOptions options)
    {
        if (!options.AutoDetectLayout)
        {
            throw new PptxSmartArtConversionException(
                PptxSmartArtConvertCode.AmbiguousLayout,
                "TargetLayout is required when AutoDetectLayout is disabled.");
        }

        if (IsStrongCyclePattern(nodes))
        {
            return PptxSmartArtLayoutType.Cycle;
        }

        if (IsStrongPyramidPattern(nodes))
        {
            return PptxSmartArtLayoutType.Pyramid;
        }

        var cycleScore = ScoreCycle(nodes);
        var matrixScore = ScoreMatrix(nodes);
        var hierarchyScore = ScoreHierarchy(nodes);
        var pyramidScore = ScorePyramid(nodes);
        var linearScore = ScoreLinear(nodes);

        var candidates = new[]
        {
            (Layout: PptxSmartArtLayoutType.Cycle, Score: cycleScore),
            (Layout: PptxSmartArtLayoutType.Matrix, Score: matrixScore),
            (Layout: PptxSmartArtLayoutType.Hierarchy, Score: hierarchyScore),
            (Layout: PptxSmartArtLayoutType.Pyramid, Score: pyramidScore),
            (Layout: PptxSmartArtLayoutType.Process, Score: linearScore),
        }
        .OrderByDescending(x => x.Score)
        .ToArray();

        // Cycle patterns can resemble hierarchy in sparse diamonds; prefer cycle when the circular score is strong.
        if (cycleScore >= 0.60 &&
            cycleScore >= matrixScore &&
            cycleScore >= linearScore &&
            cycleScore >= (hierarchyScore - 0.03))
        {
            return PptxSmartArtLayoutType.Cycle;
        }

        if (candidates[0].Score < 0.56)
        {
            throw new PptxSmartArtConversionException(
                PptxSmartArtConvertCode.UnsupportedTopology,
                "The selected shapes do not match supported conversion topologies (linear, hierarchy, cycle, matrix, pyramid).");
        }

        if (Math.Abs(candidates[0].Score - candidates[1].Score) <= 0.07 && candidates[1].Score >= 0.56)
        {
            throw new PptxSmartArtConversionException(
                PptxSmartArtConvertCode.AmbiguousLayout,
                $"Auto-detect is ambiguous between '{candidates[0].Layout}' and '{candidates[1].Layout}'. Specify TargetLayout explicitly.");
        }

        return candidates[0].Layout;
    }

    private static bool IsStrongPyramidPattern(IReadOnlyList<SourceNode> nodes)
    {
        if (nodes.Count < 4)
        {
            return false;
        }

        var avgHeight = nodes.Average(x => (double)x.Rect.Height);
        var tolerance = Math.Max(avgHeight * 0.85, 10 * 9525.0);
        var centers = nodes.Select(n => n.CenterY).ToArray();

        var rows = nodes
            .GroupBy(x => ClusterCoordinate(x.CenterY, centers, tolerance))
            .OrderBy(x => x.Key)
            .Select(x => x.ToArray())
            .ToArray();

        if (rows.Length < 3)
        {
            return false;
        }

        if (rows[0].Length > 2)
        {
            return false;
        }

        for (var i = 1; i < rows.Length; i++)
        {
            if (rows[i].Length < rows[i - 1].Length)
            {
                return false;
            }
        }

        var topWidth = rows[0].Max(x => x.CenterX) - rows[0].Min(x => x.CenterX);
        var bottom = rows[^1];
        var bottomWidth = bottom.Max(x => x.CenterX) - bottom.Min(x => x.CenterX);
        return bottomWidth > topWidth;
    }

    private static bool IsStrongCyclePattern(IReadOnlyList<SourceNode> nodes)
    {
        if (nodes.Count < 4)
        {
            return false;
        }

        var centerX = nodes.Average(x => (double)x.CenterX);
        var centerY = nodes.Average(x => (double)x.CenterY);
        var distances = nodes.Select(x => Math.Sqrt(Math.Pow(x.CenterX - centerX, 2) + Math.Pow(x.CenterY - centerY, 2))).ToArray();
        var mean = distances.Average();
        if (mean <= 0)
        {
            return false;
        }

        var stdDev = Math.Sqrt(distances.Select(x => Math.Pow(x - mean, 2)).Average());
        var circularity = 1.0 - Math.Min(1.0, stdDev / mean);

        var xSpread = nodes.Max(x => x.CenterX) - nodes.Min(x => x.CenterX);
        var ySpread = nodes.Max(x => x.CenterY) - nodes.Min(x => x.CenterY);
        var avgWidth = nodes.Average(x => (double)x.Rect.Width);
        var avgHeight = nodes.Average(x => (double)x.Rect.Height);

        var topCount = nodes.Count(x => x.CenterY <= nodes.Min(y => y.CenterY) + (avgHeight * 0.8));
        var bottomCount = nodes.Count(x => x.CenterY >= nodes.Max(y => y.CenterY) - (avgHeight * 0.8));
        var leftCount = nodes.Count(x => x.CenterX <= nodes.Min(y => y.CenterX) + (avgWidth * 0.8));
        var rightCount = nodes.Count(x => x.CenterX >= nodes.Max(y => y.CenterX) - (avgWidth * 0.8));

        return circularity >= 0.72 &&
               xSpread >= avgWidth * 1.8 &&
               ySpread >= avgHeight * 1.8 &&
               topCount <= 2 && bottomCount <= 2 && leftCount <= 2 && rightCount <= 2;
    }

    private static ConversionPlan BuildLinearPlan(IReadOnlyList<SourceNode> nodes, PptxSmartArtLayoutType layoutType)
    {
        var ordered = nodes.OrderBy(x => x.CenterX).ThenBy(x => x.CenterY).ToArray();
        return new ConversionPlan(layoutType, ordered, new Dictionary<string, string>(StringComparer.Ordinal));
    }

    private static ConversionPlan BuildCyclePlan(IReadOnlyList<SourceNode> nodes)
    {
        var centerX = nodes.Average(x => (double)x.CenterX);
        var centerY = nodes.Average(x => (double)x.CenterY);
        var ordered = nodes
            .OrderBy(x => Math.Atan2(x.CenterY - centerY, x.CenterX - centerX))
            .ToArray();

        return new ConversionPlan(PptxSmartArtLayoutType.Cycle, ordered, new Dictionary<string, string>(StringComparer.Ordinal));
    }

    private static ConversionPlan BuildMatrixPlan(IReadOnlyList<SourceNode> nodes, PptxSmartArtLayoutType layoutType)
    {
        var averageHeight = nodes.Average(x => (double)x.Rect.Height);
        var tolerance = Math.Max(averageHeight * 0.85, 10 * 9525.0);
        var ordered = nodes
            .OrderBy(x => ClusterCoordinate(x.CenterY, nodes.Select(n => n.CenterY).ToArray(), tolerance))
            .ThenBy(x => x.CenterX)
            .ToArray();

        return new ConversionPlan(layoutType, ordered, new Dictionary<string, string>(StringComparer.Ordinal));
    }

    private static ConversionPlan BuildHierarchyPlan(IReadOnlyList<SourceNode> nodes)
    {
        var averageHeight = nodes.Average(x => (double)x.Rect.Height);
        var yTolerance = Math.Max(averageHeight * 0.85, 10 * 9525.0);
        var ordered = nodes
            .OrderBy(x => ClusterCoordinate(x.CenterY, nodes.Select(n => n.CenterY).ToArray(), yTolerance))
            .ThenBy(x => x.CenterX)
            .ToArray();

        var parentByName = new Dictionary<string, string>(StringComparer.Ordinal);
        for (var index = 0; index < ordered.Length; index++)
        {
            var child = ordered[index];
            var candidates = ordered
                .Take(index)
                .Where(x => x.CenterY < child.CenterY)
                .ToArray();

            if (candidates.Length == 0)
            {
                continue;
            }

            var parent = candidates
                .OrderByDescending(x => x.CenterY)
                .ThenBy(x => Math.Abs(x.CenterX - child.CenterX))
                .First();

            parentByName[child.Name] = parent.Name;
        }

        return new ConversionPlan(PptxSmartArtLayoutType.Hierarchy, ordered, parentByName);
    }

    private static ConversionPlan BuildPyramidPlan(IReadOnlyList<SourceNode> nodes)
    {
        var averageHeight = nodes.Average(x => (double)x.Rect.Height);
        var yTolerance = Math.Max(averageHeight * 0.85, 10 * 9525.0);
        var allCenters = nodes.Select(n => n.CenterY).ToArray();

        var orderedByRows = nodes
            .OrderBy(x => ClusterCoordinate(x.CenterY, allCenters, yTolerance))
            .ThenBy(x => x.CenterX)
            .ToArray();

        var rows = orderedByRows
            .GroupBy(x => ClusterCoordinate(x.CenterY, allCenters, yTolerance))
            .OrderBy(x => x.Key)
            .Select(x => x.OrderBy(y => y.CenterX).ToArray())
            .ToArray();

        var parentByName = new Dictionary<string, string>(StringComparer.Ordinal);
        for (var rowIndex = 1; rowIndex < rows.Length; rowIndex++)
        {
            var current = rows[rowIndex];
            var previous = rows[rowIndex - 1];
            foreach (var node in current)
            {
                var parent = previous.OrderBy(x => Math.Abs(x.CenterX - node.CenterX)).First();
                parentByName[node.Name] = parent.Name;
            }
        }

        return new ConversionPlan(PptxSmartArtLayoutType.Pyramid, orderedByRows, parentByName);
    }

    private static PptxSmartArtDefinition BuildDefinitionFromConversionPlan(ConversionPlan plan)
    {
        var idByName = plan.OrderedNodes
            .Select((x, index) => new { x.Name, Id = $"n{index + 1}" })
            .ToDictionary(x => x.Name, x => x.Id, StringComparer.Ordinal);

        var nodes = plan.OrderedNodes
            .Select(x => new PptxSmartArtNode
            {
                Id = idByName[x.Name],
                Text = x.Text,
                ParentId = plan.ParentByName.TryGetValue(x.Name, out var parentName)
                    ? idByName[parentName]
                    : null,
            })
            .ToArray();

        IReadOnlyList<PptxSmartArtEdge> edges = plan.LayoutType switch
        {
            PptxSmartArtLayoutType.Cycle => BuildCycleEdges(nodes),
            PptxSmartArtLayoutType.Hierarchy or PptxSmartArtLayoutType.Pyramid => BuildHierarchyEdgesFromParents(nodes),
            PptxSmartArtLayoutType.Process or PptxSmartArtLayoutType.List => BuildDefaultLinearEdges(nodes),
            _ => Array.Empty<PptxSmartArtEdge>(),
        };

        return new PptxSmartArtDefinition
        {
            LayoutType = plan.LayoutType,
            Nodes = nodes,
            Edges = edges,
        };
    }

    private static double ScoreLinear(IReadOnlyList<SourceNode> nodes)
    {
        var yRange = nodes.Max(x => x.CenterY) - nodes.Min(x => x.CenterY);
        var averageHeight = nodes.Average(x => (double)x.Rect.Height);
        var xSpread = nodes.Max(x => x.CenterX) - nodes.Min(x => x.CenterX);
        var averageWidth = nodes.Average(x => (double)x.Rect.Width);

        var alignment = 1.0 - Math.Min(1.0, yRange / Math.Max(1.0, averageHeight * 1.2));
        var spread = Math.Min(1.0, xSpread / Math.Max(1.0, averageWidth * nodes.Count / 2.0));
        return Clamp01((alignment * 0.7) + (spread * 0.3));
    }

    private static double ScoreHierarchy(IReadOnlyList<SourceNode> nodes)
    {
        if (nodes.Count < 3)
        {
            return 0;
        }

        var averageHeight = nodes.Average(x => (double)x.Rect.Height);
        var ySpread = (nodes.Max(x => x.CenterY) - nodes.Min(x => x.CenterY)) / Math.Max(1.0, averageHeight);
        if (ySpread < 1.1)
        {
            return 0;
        }

        var topThreshold = nodes.Min(x => x.CenterY) + Math.Max(averageHeight * 0.9, 8 * 9525.0);
        var topCount = nodes.Count(x => x.CenterY <= topThreshold);
        var spreadScore = Math.Min(1.0, ySpread / 3.2);
        var topScore = topCount <= 2 ? 1.0 : 0.35;
        var branchScore = Math.Min(1.0, (nodes.Count - topCount) / Math.Max(1.0, (double)nodes.Count));
        return Clamp01((spreadScore * 0.55) + (topScore * 0.3) + (branchScore * 0.15));
    }

    private static double ScoreCycle(IReadOnlyList<SourceNode> nodes)
    {
        if (nodes.Count < 3)
        {
            return 0;
        }

        var centerX = nodes.Average(x => (double)x.CenterX);
        var centerY = nodes.Average(x => (double)x.CenterY);
        var distances = nodes.Select(x => Math.Sqrt(Math.Pow(x.CenterX - centerX, 2) + Math.Pow(x.CenterY - centerY, 2))).ToArray();
        var mean = distances.Average();
        if (mean <= 0)
        {
            return 0;
        }

        var variance = distances.Select(x => Math.Pow(x - mean, 2)).Average();
        var stdDev = Math.Sqrt(variance);
        var circularity = 1.0 - Math.Min(1.0, stdDev / mean);

        var angles = nodes
            .Select(x => Math.Atan2(x.CenterY - centerY, x.CenterX - centerX))
            .OrderBy(x => x)
            .ToArray();
        var maxGap = 0.0;
        for (var i = 0; i < angles.Length; i++)
        {
            var current = angles[i];
            var next = i == angles.Length - 1 ? angles[0] + (Math.PI * 2.0) : angles[i + 1];
            maxGap = Math.Max(maxGap, next - current);
        }

        var coverage = Clamp01(((Math.PI * 2.0) - maxGap) / (Math.PI * 2.0));
        return Clamp01((circularity * 0.62) + (coverage * 0.38));
    }

    private static double ScoreMatrix(IReadOnlyList<SourceNode> nodes)
    {
        if (nodes.Count < 4)
        {
            return 0;
        }

        var xValues = nodes.Select(x => x.CenterX).ToArray();
        var yValues = nodes.Select(x => x.CenterY).ToArray();
        var avgWidth = nodes.Average(x => (double)x.Rect.Width);
        var avgHeight = nodes.Average(x => (double)x.Rect.Height);
        var xClusters = CountClusters(xValues, Math.Max(avgWidth * 0.8, 10 * 9525.0));
        var yClusters = CountClusters(yValues, Math.Max(avgHeight * 0.8, 10 * 9525.0));

        if (xClusters < 2 || yClusters < 2)
        {
            return 0;
        }

        var capacity = xClusters * yClusters;
        var coverage = Math.Min(1.0, nodes.Count / Math.Max(1.0, (double)capacity));
        var balance = 1.0 - (Math.Abs(xClusters - yClusters) / Math.Max(1.0, (double)Math.Max(xClusters, yClusters)));
        var density = Math.Min(1.0, nodes.Count / 6.0);
        return Clamp01((coverage * 0.45) + (balance * 0.35) + (density * 0.2));
    }

    private static double ScorePyramid(IReadOnlyList<SourceNode> nodes)
    {
        if (nodes.Count < 4)
        {
            return 0;
        }

        var avgHeight = nodes.Average(x => (double)x.Rect.Height);
        var tolerance = Math.Max(avgHeight * 0.85, 10 * 9525.0);
        var centers = nodes.Select(n => n.CenterY).ToArray();

        var rows = nodes
            .GroupBy(x => ClusterCoordinate(x.CenterY, centers, tolerance))
            .OrderBy(x => x.Key)
            .Select(x => x.OrderBy(y => y.CenterX).ToArray())
            .ToArray();

        if (rows.Length < 2)
        {
            return 0;
        }

        var topCount = rows[0].Length;
        var nonDecreasing = 1.0;
        for (var i = 1; i < rows.Length; i++)
        {
            if (rows[i].Length < rows[i - 1].Length)
            {
                nonDecreasing -= 0.35;
            }
        }

        var topWidth = rows[0].Max(x => x.CenterX) - rows[0].Min(x => x.CenterX);
        var bottom = rows[^1];
        var bottomWidth = bottom.Max(x => x.CenterX) - bottom.Min(x => x.CenterX);
        var widening = bottomWidth > topWidth ? 1.0 : 0.35;
        var apex = topCount <= 2 ? 1.0 : 0.35;
        var rowDepth = Math.Min(1.0, rows.Length / 3.0);

        return Clamp01((apex * 0.35) + (widening * 0.35) + (rowDepth * 0.2) + (Math.Max(0, nonDecreasing) * 0.1));
    }

    private static double Clamp01(double value)
    {
        if (value < 0)
        {
            return 0;
        }

        if (value > 1)
        {
            return 1;
        }

        return value;
    }

    private static int CountClusters(IReadOnlyList<long> values, double tolerance)
    {
        if (values.Count == 0)
        {
            return 0;
        }

        var sorted = values.OrderBy(x => x).ToArray();
        var clusters = 1;
        var current = sorted[0];
        for (var i = 1; i < sorted.Length; i++)
        {
            if (Math.Abs(sorted[i] - current) > tolerance)
            {
                clusters++;
            }

            current = sorted[i];
        }

        return clusters;
    }

    private static long ClusterCoordinate(long value, IReadOnlyList<long> allValues, double tolerance)
    {
        if (allValues.Count == 0)
        {
            return value;
        }

        var sorted = allValues.OrderBy(x => x).ToArray();
        var cluster = new List<long> { sorted[0] };
        var clusters = new List<List<long>>();

        for (var i = 1; i < sorted.Length; i++)
        {
            if (Math.Abs(sorted[i] - cluster[^1]) <= tolerance)
            {
                cluster.Add(sorted[i]);
            }
            else
            {
                clusters.Add(cluster);
                cluster = new List<long> { sorted[i] };
            }
        }

        clusters.Add(cluster);

        var closest = clusters
            .Select(x => new { Center = (long)x.Average(), Distance = Math.Abs(value - (long)x.Average()) })
            .OrderBy(x => x.Distance)
            .First();

        return closest.Center;
    }

    private static PptxRect ComputeBounds(IReadOnlyList<SourceNode> nodes)
    {
        var left = nodes.Min(x => x.Rect.X);
        var top = nodes.Min(x => x.Rect.Y);
        var right = nodes.Max(x => x.Rect.X + x.Rect.Width);
        var bottom = nodes.Max(x => x.Rect.Y + x.Rect.Height);
        return new PptxRect(left, top, right - left, bottom - top);
    }

    private sealed record SourceNode(string Name, PptxRect Rect, string Text)
    {
        public long CenterX => Rect.X + (Rect.Width / 2);
        public long CenterY => Rect.Y + (Rect.Height / 2);
    }

    private sealed record ConversionPlan(
        PptxSmartArtLayoutType LayoutType,
        IReadOnlyList<SourceNode> OrderedNodes,
        IReadOnlyDictionary<string, string> ParentByName);

    private readonly record struct SmartArtStyleProfile(
        IReadOnlyList<PptxColor> NodeFillPalette,
        PptxColor NodeOutlineColor,
        PptxColor ConnectorColor,
        int ConnectorWidthEmu,
        PptxLineDashStyle ConnectorDashStyle,
        PptxLineEndStyle FlowArrow,
        PptxLineEndStyle NonFlowArrow);
}
