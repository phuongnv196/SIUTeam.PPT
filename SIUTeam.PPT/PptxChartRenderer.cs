using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace SIUTeam.PPT;

/// <summary>Context passed from AddChart to the selected IChartRenderer.</summary>
internal sealed class ChartRenderContext
{
    public required PptxChartType ChartType { get; init; }
    public required PptxChartData Data { get; init; }
    public required PptxChartOptions Options { get; init; }
    public required C.ChartSpace ChartSpace { get; init; }
    public required C.Chart Chart { get; init; }
    public required C.PlotArea PlotArea { get; init; }
}

internal interface IChartRenderer
{
    bool CanRender(PptxChartType chartType);
    void Render(ChartRenderContext context);
}

// Renderer dispatch and implementations live as nested private types inside the partial class so
// they share access to private static Build* methods defined in PptxCharts.cs.
public sealed partial class PptxSlide
{
    /// <summary>
    /// Selects the concrete renderer based on the requested strategy and chart type.
    /// </summary>
    private static IChartRenderer ResolveChartRenderer(PptxChartRenderStrategy strategy, PptxChartType chartType)
    {
        if (strategy == PptxChartRenderStrategy.FallbackOnly)
            return FallbackChartRenderer.Instance;

        bool hasNative = NativeChartRenderer.SupportsNative(chartType);

        if (!hasNative && strategy == PptxChartRenderStrategy.NativePreferred)
        {
            throw new PptxOperationException(
                "AddChart",
                $"Chart type '{chartType}' has no native OOXML c: renderer. " +
                "Use RenderStrategy.Auto or FallbackOnly to allow the approximation fallback.",
                detailCode: "CHART_NO_NATIVE_RENDERER",
                targetName: chartType.ToString());
        }

        return hasNative ? NativeChartRenderer.Instance : FallbackChartRenderer.Instance;
    }

    // ── Native renderer ──────────────────────────────────────────────────────
    // Handles chart types that are emitted through the native OOXML chart path.

    private sealed class NativeChartRenderer : IChartRenderer
    {
        public static readonly NativeChartRenderer Instance = new();

        private static readonly HashSet<PptxChartType> SupportedTypes =
        [
            PptxChartType.ClusteredColumn, PptxChartType.StackedColumn, PptxChartType.Column3D,
            PptxChartType.ClusteredBar,    PptxChartType.StackedBar,    PptxChartType.Bar3D,
            PptxChartType.Line,            PptxChartType.Pie,           PptxChartType.Doughnut,
            PptxChartType.Area,            PptxChartType.Scatter,       PptxChartType.Stock,
            PptxChartType.Radar,           PptxChartType.ComboColumnLine,
            PptxChartType.Map,             PptxChartType.Treemap,       PptxChartType.Sunburst,
            PptxChartType.Histogram,       PptxChartType.BoxWhisker,    PptxChartType.Waterfall,
            PptxChartType.Funnel,
        ];

        public static bool SupportsNative(PptxChartType t) => SupportedTypes.Contains(t);
        public bool CanRender(PptxChartType t) => SupportsNative(t);

        public void Render(ChartRenderContext ctx)
        {
            switch (ctx.ChartType)
            {
                case PptxChartType.ClusteredColumn:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: false, C.BarGroupingValues.Clustered, is3d: false);
                    break;
                case PptxChartType.StackedColumn:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: false, C.BarGroupingValues.Stacked, is3d: false);
                    break;
                case PptxChartType.Column3D:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: false, C.BarGroupingValues.Clustered, is3d: true);
                    break;
                case PptxChartType.ClusteredBar:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: true, C.BarGroupingValues.Clustered, is3d: false);
                    break;
                case PptxChartType.StackedBar:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: true, C.BarGroupingValues.Stacked, is3d: false);
                    break;
                case PptxChartType.Bar3D:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: true, C.BarGroupingValues.Clustered, is3d: true);
                    break;
                case PptxChartType.Line:
                    BuildLineChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Pie:
                    BuildPieChart(ctx.PlotArea, ctx.Data, ctx.Options, doughnut: false);
                    break;
                case PptxChartType.Doughnut:
                    BuildPieChart(ctx.PlotArea, ctx.Data, ctx.Options, doughnut: true);
                    break;
                case PptxChartType.Area:
                    BuildAreaChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Scatter:
                    BuildScatterChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Stock:
                    BuildStockChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Radar:
                    BuildRadarChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.ComboColumnLine:
                    BuildComboChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Map:
                    BuildMapChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Treemap:
                    BuildTreemapChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Sunburst:
                    BuildSunburstChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Histogram:
                    BuildHistogramChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.BoxWhisker:
                    BuildBoxWhiskerChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Waterfall:
                    BuildWaterfallChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Funnel:
                    BuildFunnelChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                default:
                    throw new PptxOperationException(
                        "AddChart",
                        $"NativeChartRenderer has no implementation for '{ctx.ChartType}'.",
                        detailCode: "CHART_NO_NATIVE_RENDERER",
                        targetName: ctx.ChartType.ToString());
            }
        }
    }

    // ── Fallback renderer ─────────────────────────────────────────────────────
    // Handles all chart types including types that use approximation mappings.

    private sealed class FallbackChartRenderer : IChartRenderer
    {
        public static readonly FallbackChartRenderer Instance = new();

        public bool CanRender(PptxChartType t) => true;

        public void Render(ChartRenderContext ctx)
        {
            switch (ctx.ChartType)
            {
                case PptxChartType.ClusteredColumn:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: false, C.BarGroupingValues.Clustered, is3d: false);
                    break;
                case PptxChartType.StackedColumn:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: false, C.BarGroupingValues.Stacked, is3d: false);
                    break;
                case PptxChartType.Column3D:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: false, C.BarGroupingValues.Clustered, is3d: true);
                    break;
                case PptxChartType.ClusteredBar:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: true, C.BarGroupingValues.Clustered, is3d: false);
                    break;
                case PptxChartType.StackedBar:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: true, C.BarGroupingValues.Stacked, is3d: false);
                    break;
                case PptxChartType.Bar3D:
                    BuildBarOrColumnChart(ctx.PlotArea, ctx.Data, ctx.Options, isBar: true, C.BarGroupingValues.Clustered, is3d: true);
                    break;
                case PptxChartType.Line:
                    BuildLineChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Pie:
                    BuildPieChart(ctx.PlotArea, ctx.Data, ctx.Options, doughnut: false);
                    break;
                case PptxChartType.Doughnut:
                    BuildPieChart(ctx.PlotArea, ctx.Data, ctx.Options, doughnut: true);
                    break;
                case PptxChartType.Area:
                    BuildAreaChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Scatter:
                    BuildScatterChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Map:
                    BuildMapChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Stock:
                    BuildStockChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Radar:
                    BuildRadarChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Treemap:
                    BuildTreemapChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Sunburst:
                    BuildSunburstChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Histogram:
                    BuildHistogramChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.BoxWhisker:
                    BuildBoxWhiskerChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Waterfall:
                    BuildWaterfallChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.Funnel:
                    BuildFunnelChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                case PptxChartType.ComboColumnLine:
                    BuildComboChart(ctx.PlotArea, ctx.Data, ctx.Options);
                    break;
                default:
                    throw new NotSupportedException($"Chart type '{ctx.ChartType}' is not supported.");
            }
        }
    }
}
