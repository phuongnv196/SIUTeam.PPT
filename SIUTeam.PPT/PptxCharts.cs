using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

public enum PptxChartType
{
    ClusteredColumn,
    StackedColumn,
    Column3D,
    ClusteredBar,
    StackedBar,
    Bar3D,
    Line,
    Pie,
    Doughnut,
    Area,
    Scatter,
    Map,
    Stock,
    Radar,
    Treemap,
    Sunburst,
    Histogram,
    BoxWhisker,
    Waterfall,
    Funnel,
    ComboColumnLine
}

public enum PptxChartLegendPosition
{
    Right,
    Left,
    Top,
    Bottom,
    TopRight
}

public sealed record PptxChartOptions
{
    public bool ShowLegend { get; init; } = true;
    public PptxChartLegendPosition LegendPosition { get; init; } = PptxChartLegendPosition.Right;

    public bool ShowDataLabels { get; init; }
    public bool ShowLabelValue { get; init; } = true;
    public bool ShowLabelCategoryName { get; init; }
    public bool ShowLabelSeriesName { get; init; }

    public bool ShowMarkers { get; init; }
    public bool EnableSecondaryAxis { get; init; }

    public PptxChartRenderStrategy RenderStrategy { get; init; } = PptxChartRenderStrategy.Auto;
    public bool EmbedWorkbookData { get; init; }

    public string? CategoryAxisTitle { get; init; }
    public string? ValueAxisTitle { get; init; }
    public string? SecondaryValueAxisTitle { get; init; }

    public static PptxChartOptions Default { get; } = new();
}

public sealed record PptxChartSeries(string Name, IReadOnlyList<double> Values, IReadOnlyList<double>? XValues = null);

public sealed class PptxChartData
{
    public IReadOnlyList<string> Categories { get; init; } = Array.Empty<string>();
    public IReadOnlyList<PptxChartSeries> Series { get; init; } = Array.Empty<PptxChartSeries>();

    public static PptxChartData Create(IReadOnlyList<string> categories, params PptxChartSeries[] series)
    {
        return new PptxChartData
        {
            Categories = categories,
            Series = series
        };
    }

    public void Validate(bool requiresCategory)
    {
        if (Series.Count == 0)
        {
            throw new InvalidOperationException("Chart data must contain at least one series.");
        }

        if (requiresCategory && Categories.Count == 0)
        {
            throw new InvalidOperationException("Category-based chart data must include categories.");
        }

        foreach (var series in Series)
        {
            if (series.Values.Count == 0)
            {
                throw new InvalidOperationException($"Series '{series.Name}' has no data points.");
            }

            if (requiresCategory && series.Values.Count != Categories.Count)
            {
                throw new InvalidOperationException($"Series '{series.Name}' point count ({series.Values.Count}) must match category count ({Categories.Count}).");
            }
        }
    }
}

public sealed partial class PptxSlide
{
    public PptxSlide AddChart(PptxRect rect, PptxChartType chartType, PptxChartData data, string? chartTitle = null)
    {
        return AddChart(rect, chartType, data, chartTitle, null);
    }

    public PptxSlide AddChart(PptxRect rect, PptxChartType chartType, PptxChartData data, string? chartTitle, PptxChartOptions? options)
    {
        var chartOptions = options ?? PptxChartOptions.Default;
        var requiresCategory = chartType is not PptxChartType.Scatter and not PptxChartType.Histogram;
        data.Validate(requiresCategory);

        var chartPart = _slidePart.AddNewPart<ChartPart>();
        var chartSpace = new C.ChartSpace();
        chartSpace.Append(new C.EditingLanguage { Val = "en-US" });

        var chart = new C.Chart();
        if (!string.IsNullOrWhiteSpace(chartTitle))
        {
            chart.Append(CreateChartTitle(chartTitle));
        }

        var plotArea = new C.PlotArea();
        plotArea.Append(new C.Layout());


        var renderer = ResolveChartRenderer(chartOptions.RenderStrategy, chartType);
        renderer.Render(new ChartRenderContext
        {
            ChartType = chartType,
            Data = data,
            Options = chartOptions,
            ChartSpace = chartSpace,
            Chart = chart,
            PlotArea = plotArea,
        });
        chart.Append(plotArea);

        if (chartOptions.ShowLegend)
        {
            chart.Append(CreateLegend(chartOptions.LegendPosition));
        }

        chart.Append(new C.PlotVisibleOnly { Val = true });
        chart.Append(new C.DisplayBlanksAs { Val = C.DisplayBlanksAsValues.Gap });
        chart.Append(new C.ShowDataLabelsOverMaximum { Val = false });

        chartSpace.Append(chart);

        if (chartOptions.EmbedWorkbookData)
        {
            ChartWorkbookEmbedder.Embed(chartPart, chartSpace);
        }

        chartPart.ChartSpace = chartSpace;
        chartPart.ChartSpace.Save();

        AppendChartGraphicFrame(rect, chartPart, chartTitle ?? chartType.ToString());
        Slide.Save();
        return this;
    }

    private void AppendChartGraphicFrame(PptxRect rect, ChartPart chartPart, string title)
    {
        var shapeTree = GetShapeTree();
        var id = NextShapeId(shapeTree);
        var relationshipId = _slidePart.GetIdOfPart(chartPart);

        var graphicFrame = new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = $"{title} {id}" },
                new P.NonVisualGraphicFrameDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.Transform(
                new A.Offset { X = rect.X, Y = rect.Y },
                new A.Extents { Cx = rect.Width, Cy = rect.Height }),
            new A.Graphic(
                new A.GraphicData(
                    new C.ChartReference { Id = relationshipId })
                {
                    Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart"
                }));

        shapeTree.Append(graphicFrame);
    }

    private static C.Title CreateChartTitle(string title)
    {
        return new C.Title(
            new C.ChartText(
                new C.RichText(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(new A.Text(title)),
                        new A.EndParagraphRunProperties()))),
            new C.Overlay { Val = false });
    }

    private static C.Legend CreateLegend(PptxChartLegendPosition position)
    {
        return new C.Legend(
            new C.LegendPosition { Val = position switch
            {
                PptxChartLegendPosition.Left => C.LegendPositionValues.Left,
                PptxChartLegendPosition.Top => C.LegendPositionValues.Top,
                PptxChartLegendPosition.Bottom => C.LegendPositionValues.Bottom,
                PptxChartLegendPosition.TopRight => C.LegendPositionValues.TopRight,
                _ => C.LegendPositionValues.Right
            } },
            new C.Overlay { Val = false });
    }

    private static void BuildBarOrColumnChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options, bool isBar, C.BarGroupingValues grouping, bool is3d)
    {
        var axisIds = NextAxisIds();

        OpenXmlCompositeElement chart = is3d
            ? new C.Bar3DChart(
                new C.BarDirection { Val = isBar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column },
                new C.BarGrouping { Val = grouping },
                new C.VaryColors { Val = false })
            : new C.BarChart(
                new C.BarDirection { Val = isBar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column },
                new C.BarGrouping { Val = grouping },
                new C.VaryColors { Val = false });

        for (var i = 0; i < data.Series.Count; i++)
        {
            chart.Append(CreateBarChartSeries((uint)i, data.Categories, data.Series[i]));
        }

        if (options.ShowDataLabels)
        {
            chart.Append(CreateDataLabels(options));
        }

        chart.Append(new C.GapWidth { Val = (ushort)150 });
        chart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        chart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        plotArea.Append(chart);
        plotArea.Append(CreateCategoryAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));
    }

    private static void BuildLineChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var axisIds = NextAxisIds();
        var lineChart = new C.LineChart(new C.Grouping { Val = C.GroupingValues.Standard }, new C.VaryColors { Val = false });

        for (var i = 0; i < data.Series.Count; i++)
        {
            lineChart.Append(CreateLineChartSeries((uint)i, data.Categories, data.Series[i], options.ShowMarkers));
        }

        if (options.ShowDataLabels)
        {
            lineChart.Append(CreateDataLabels(options));
        }

        lineChart.Append(new C.Smooth { Val = false });
        lineChart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        lineChart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        plotArea.Append(lineChart);
        plotArea.Append(CreateCategoryAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));
    }

    private static void BuildPieChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options, bool doughnut)
    {
        var firstSeries = data.Series[0];

        if (doughnut)
        {
            var chart = new C.DoughnutChart(new C.VaryColors { Val = true });
            chart.Append(CreatePieChartSeries(0U, data.Categories, firstSeries));
            if (options.ShowDataLabels)
            {
                chart.Append(CreateDataLabels(options));
            }

            chart.Append(new C.FirstSliceAngle { Val = (ushort)0 });
            chart.Append(new C.HoleSize { Val = (byte)55 });
            plotArea.Append(chart);
            return;
        }

        var pie = new C.PieChart(new C.VaryColors { Val = true });
        pie.Append(CreatePieChartSeries(0U, data.Categories, firstSeries));
        if (options.ShowDataLabels)
        {
            pie.Append(CreateDataLabels(options));
        }

        pie.Append(new C.FirstSliceAngle { Val = (ushort)0 });
        plotArea.Append(pie);
    }

    private static void BuildAreaChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var axisIds = NextAxisIds();
        var chart = new C.AreaChart(new C.Grouping { Val = C.GroupingValues.Standard }, new C.VaryColors { Val = false });

        for (var i = 0; i < data.Series.Count; i++)
        {
            chart.Append(CreateAreaChartSeries((uint)i, data.Categories, data.Series[i]));
        }

        if (options.ShowDataLabels)
        {
            chart.Append(CreateDataLabels(options));
        }

        chart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        chart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        plotArea.Append(chart);
        plotArea.Append(CreateCategoryAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));
    }

    private static void BuildScatterChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var axisIds = NextAxisIds();
        var chart = new C.ScatterChart(new C.ScatterStyle { Val = C.ScatterStyleValues.LineMarker }, new C.VaryColors { Val = false });

        for (var i = 0; i < data.Series.Count; i++)
        {
            var series = data.Series[i];
            var xValues = series.XValues ?? Enumerable.Range(0, series.Values.Count).Select(v => (double)(v + 1)).ToArray();

            if (xValues.Count != series.Values.Count)
            {
                throw new InvalidOperationException($"Scatter series '{series.Name}' has mismatched X/Y lengths.");
            }

            chart.Append(CreateScatterSeries((uint)i, xValues, series.Values, series.Name, options.ShowMarkers));
        }

        if (options.ShowDataLabels)
        {
            chart.Append(CreateDataLabels(options));
        }

        chart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        chart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        plotArea.Append(chart);
        plotArea.Append(CreateValueAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, C.AxisPositionValues.Bottom, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));
    }

    private static void BuildMapChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        // Filled map charts are chartEx-only in OOXML and not strongly modeled in this SDK version.
        // Keep geographic semantics by plotting categories as labeled points.
        BuildScatterChart(plotArea, new PptxChartData
        {
            Categories = data.Categories,
            Series = data.Series.Select(s => s with { XValues = s.XValues ?? Enumerable.Range(0, s.Values.Count).Select(x => (double)x + 1).ToArray() }).ToArray()
        }, options with { ShowMarkers = true, ShowDataLabels = true, ShowLabelCategoryName = true });
    }

    private static void BuildTreemapChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        // Treemap-like visualization: single-series area with category labels.
        var firstSeries = data.Series[0];
        BuildAreaChart(plotArea, PptxChartData.Create(data.Categories, firstSeries), options with { ShowDataLabels = true, ShowLabelCategoryName = true });
    }

    private static void BuildSunburstChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var firstSeries = data.Series[0];
        BuildPieChart(plotArea, PptxChartData.Create(data.Categories, firstSeries), options with { ShowDataLabels = true, ShowLabelCategoryName = true }, doughnut: true);
    }

    private static void BuildHistogramChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var source = data.Series[0].Values.OrderBy(x => x).ToArray();
        if (source.Length == 0)
        {
            throw new InvalidOperationException("Histogram requires at least one value.");
        }

        var binCount = (int)Math.Max(5, Math.Ceiling(Math.Sqrt(source.Length)));
        var min = source.Min();
        var max = source.Max();
        var range = Math.Max(max - min, 1.0);
        var width = range / binCount;

        var bins = new double[binCount];
        foreach (var value in source)
        {
            var idx = (int)Math.Min(binCount - 1, Math.Floor((value - min) / width));
            bins[idx]++;
        }

        var categories = Enumerable.Range(0, binCount)
            .Select(i =>
            {
                var lower = min + (i * width);
                var upper = lower + width;
                return $"{lower:0.##}-{upper:0.##}";
            })
            .ToArray();

        var histogramData = PptxChartData.Create(categories, new PptxChartSeries(data.Series[0].Name, bins));
        BuildBarOrColumnChart(plotArea, histogramData, options with { ShowDataLabels = true }, isBar: false, C.BarGroupingValues.Clustered, is3d: false);
    }

    private static void BuildBoxWhiskerChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        if (data.Series.Count < 5)
        {
            throw new InvalidOperationException("BoxWhisker requires 5 series in this API order: Low, Q1, Median, Q3, High.");
        }

        var stockData = PptxChartData.Create(
            data.Categories,
            data.Series[4] with { Name = "High" },
            data.Series[0] with { Name = "Low" },
            data.Series[2] with { Name = "Close" },
            data.Series[1] with { Name = "Open" });

        BuildStockChart(plotArea, stockData, options with { ShowMarkers = false, ShowDataLabels = false });
    }

    private static void BuildWaterfallChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var deltas = data.Series[0].Values;
        var baseSeries = new double[deltas.Count];
        var changeSeries = new double[deltas.Count];
        double running = 0;

        for (var i = 0; i < deltas.Count; i++)
        {
            var delta = deltas[i];
            baseSeries[i] = delta >= 0 ? running : running + delta;
            changeSeries[i] = Math.Abs(delta);
            running += delta;
        }

        var waterfallData = PptxChartData.Create(
            data.Categories,
            new PptxChartSeries("Base", baseSeries),
            new PptxChartSeries(data.Series[0].Name, changeSeries));

        BuildBarOrColumnChart(plotArea, waterfallData, options with { ShowDataLabels = true }, isBar: false, C.BarGroupingValues.Stacked, is3d: false);
    }

    private static void BuildFunnelChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var ordered = data.Categories
            .Zip(data.Series[0].Values, (category, value) => new { category, value })
            .OrderByDescending(x => x.value)
            .ToArray();

        var categories = ordered.Select(x => x.category).ToArray();
        var values = ordered.Select(x => x.value).ToArray();
        var funnelData = PptxChartData.Create(categories, new PptxChartSeries(data.Series[0].Name, values));

        BuildBarOrColumnChart(plotArea, funnelData, options with { ShowDataLabels = true }, isBar: true, C.BarGroupingValues.Clustered, is3d: false);
    }

    private static void BuildStockChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        if (data.Series.Count < 4)
        {
            throw new InvalidOperationException("Stock chart requires 4 series in order: High, Low, Close, Open.");
        }

        var axisIds = NextAxisIds();
        var stockChart = new C.StockChart();

        stockChart.Append(CreateLineChartSeries(0, data.Categories, data.Series[0], options.ShowMarkers));
        stockChart.Append(CreateLineChartSeries(1, data.Categories, data.Series[1], options.ShowMarkers));
        stockChart.Append(CreateLineChartSeries(2, data.Categories, data.Series[2], options.ShowMarkers));
        stockChart.Append(CreateLineChartSeries(3, data.Categories, data.Series[3], options.ShowMarkers));

        stockChart.Append(new C.HighLowLines());

        stockChart.Append(new C.UpDownBars(new C.GapWidth { Val = 150 }));
        stockChart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        stockChart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        plotArea.Append(stockChart);
        plotArea.Append(CreateCategoryAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));
    }

    private static void BuildRadarChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var axisIds = NextAxisIds();
        var chart = new C.RadarChart(new C.RadarStyle { Val = C.RadarStyleValues.Standard }, new C.VaryColors { Val = false });

        for (var i = 0; i < data.Series.Count; i++)
        {
            chart.Append(CreateRadarSeries((uint)i, data.Categories, data.Series[i], options.ShowMarkers));
        }

        if (options.ShowDataLabels)
        {
            chart.Append(CreateDataLabels(options));
        }

        chart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        chart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        plotArea.Append(chart);
        plotArea.Append(CreateCategoryAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));
    }

    private static void BuildComboChart(C.PlotArea plotArea, PptxChartData data, PptxChartOptions options)
    {
        var axisIds = NextAxisIds();
        var secondaryAxisId = axisIds.ValueAxisId + 10U;

        var barChart = new C.BarChart(
            new C.BarDirection { Val = C.BarDirectionValues.Column },
            new C.BarGrouping { Val = C.BarGroupingValues.Clustered },
            new C.VaryColors { Val = false });

        var lineChart = new C.LineChart(new C.Grouping { Val = C.GroupingValues.Standard }, new C.VaryColors { Val = false });

        for (var i = 0; i < data.Series.Count; i++)
        {
            if (i == 0)
            {
                barChart.Append(CreateBarChartSeries((uint)i, data.Categories, data.Series[i]));
            }
            else
            {
                lineChart.Append(CreateLineChartSeries((uint)i, data.Categories, data.Series[i], options.ShowMarkers));
            }
        }

        if (options.ShowDataLabels)
        {
            barChart.Append(CreateDataLabels(options));
            lineChart.Append(CreateDataLabels(options));
        }

        barChart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        barChart.Append(new C.AxisId { Val = axisIds.ValueAxisId });

        lineChart.Append(new C.AxisId { Val = axisIds.CategoryAxisId });
        lineChart.Append(new C.AxisId { Val = options.EnableSecondaryAxis ? secondaryAxisId : axisIds.ValueAxisId });

        plotArea.Append(barChart);
        plotArea.Append(lineChart);
        plotArea.Append(CreateCategoryAxis(axisIds.CategoryAxisId, axisIds.ValueAxisId, options.CategoryAxisTitle));
        plotArea.Append(CreateValueAxis(axisIds.ValueAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Left, options.ValueAxisTitle));

        if (options.EnableSecondaryAxis)
        {
            plotArea.Append(CreateValueAxis(secondaryAxisId, axisIds.CategoryAxisId, C.AxisPositionValues.Right, options.SecondaryValueAxisTitle, crossAtMaximum: true));
        }
    }

    private static C.DataLabels CreateDataLabels(PptxChartOptions options)
    {
        return new C.DataLabels(
            new C.ShowLegendKey { Val = false },
            new C.ShowValue { Val = options.ShowLabelValue },
            new C.ShowCategoryName { Val = options.ShowLabelCategoryName },
            new C.ShowSeriesName { Val = options.ShowLabelSeriesName },
            new C.ShowPercent { Val = false },
            new C.ShowBubbleSize { Val = false });
    }

    private static C.BarChartSeries CreateBarChartSeries(uint index, IReadOnlyList<string> categories, PptxChartSeries series)
    {
        return new C.BarChartSeries(
            new C.Index { Val = index },
            new C.Order { Val = index },
            new C.SeriesText(new C.NumericValue(series.Name)),
            new C.CategoryAxisData(CreateStringLiteral(categories)),
            new C.Values(CreateNumberLiteral(series.Values)));
    }

    private static C.LineChartSeries CreateLineChartSeries(uint index, IReadOnlyList<string> categories, PptxChartSeries series, bool showMarker)
    {
        var markerStyle = showMarker ? C.MarkerStyleValues.Circle : C.MarkerStyleValues.None;

        return new C.LineChartSeries(
            new C.Index { Val = index },
            new C.Order { Val = index },
            new C.SeriesText(new C.NumericValue(series.Name)),
            new C.Marker(new C.Symbol { Val = markerStyle }),
            new C.CategoryAxisData(CreateStringLiteral(categories)),
            new C.Values(CreateNumberLiteral(series.Values)),
            new C.Smooth { Val = false });
    }

    private static C.AreaChartSeries CreateAreaChartSeries(uint index, IReadOnlyList<string> categories, PptxChartSeries series)
    {
        return new C.AreaChartSeries(
            new C.Index { Val = index },
            new C.Order { Val = index },
            new C.SeriesText(new C.NumericValue(series.Name)),
            new C.CategoryAxisData(CreateStringLiteral(categories)),
            new C.Values(CreateNumberLiteral(series.Values)));
    }

    private static C.PieChartSeries CreatePieChartSeries(uint index, IReadOnlyList<string> categories, PptxChartSeries series)
    {
        return new C.PieChartSeries(
            new C.Index { Val = index },
            new C.Order { Val = index },
            new C.SeriesText(new C.NumericValue(series.Name)),
            new C.CategoryAxisData(CreateStringLiteral(categories)),
            new C.Values(CreateNumberLiteral(series.Values)));
    }

    private static C.RadarChartSeries CreateRadarSeries(uint index, IReadOnlyList<string> categories, PptxChartSeries series, bool showMarker)
    {
        var markerStyle = showMarker ? C.MarkerStyleValues.Circle : C.MarkerStyleValues.None;

        return new C.RadarChartSeries(
            new C.Index { Val = index },
            new C.Order { Val = index },
            new C.SeriesText(new C.NumericValue(series.Name)),
            new C.Marker(new C.Symbol { Val = markerStyle }),
            new C.CategoryAxisData(CreateStringLiteral(categories)),
            new C.Values(CreateNumberLiteral(series.Values)));
    }

    private static C.ScatterChartSeries CreateScatterSeries(uint index, IReadOnlyList<double> xValues, IReadOnlyList<double> yValues, string name, bool showMarker)
    {
        var markerStyle = showMarker ? C.MarkerStyleValues.Circle : C.MarkerStyleValues.None;

        return new C.ScatterChartSeries(
            new C.Index { Val = index },
            new C.Order { Val = index },
            new C.SeriesText(new C.NumericValue(name)),
            new C.Marker(new C.Symbol { Val = markerStyle }),
            new C.XValues(CreateNumberLiteral(xValues)),
            new C.YValues(CreateNumberLiteral(yValues)));
    }

    private static C.StringLiteral CreateStringLiteral(IReadOnlyList<string> values)
    {
        var cache = new C.StringLiteral { PointCount = new C.PointCount { Val = (uint)values.Count } };
        for (var i = 0; i < values.Count; i++)
        {
            cache.Append(new C.StringPoint { Index = (uint)i, NumericValue = new C.NumericValue(values[i]) });
        }

        return cache;
    }

    private static C.NumberLiteral CreateNumberLiteral(IReadOnlyList<double> values)
    {
        var cache = new C.NumberLiteral
        {
            FormatCode = new C.FormatCode("General"),
            PointCount = new C.PointCount { Val = (uint)values.Count }
        };

        for (var i = 0; i < values.Count; i++)
        {
            cache.Append(new C.NumericPoint { Index = (uint)i, NumericValue = new C.NumericValue(values[i].ToString("G", System.Globalization.CultureInfo.InvariantCulture)) });
        }

        return cache;
    }

    private static C.CategoryAxis CreateCategoryAxis(uint axisId, uint crossingAxisId, string? title)
    {
        var axis = new C.CategoryAxis(
            new C.AxisId { Val = axisId },
            new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
            new C.Delete { Val = false },
            new C.AxisPosition { Val = C.AxisPositionValues.Bottom },
            new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo },
            new C.CrossingAxis { Val = crossingAxisId },
            new C.Crosses { Val = C.CrossesValues.AutoZero },
            new C.AutoLabeled { Val = true },
            new C.LabelAlignment { Val = C.LabelAlignmentValues.Center },
            new C.LabelOffset { Val = (ushort)100 });

        return axis;
    }

    private static C.ValueAxis CreateValueAxis(uint axisId, uint crossingAxisId, C.AxisPositionValues axisPosition, string? title, bool crossAtMaximum = false)
    {
        var axis = new C.ValueAxis(
            new C.AxisId { Val = axisId },
            new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
            new C.Delete { Val = false },
            new C.AxisPosition { Val = axisPosition },
            new C.MajorGridlines(),
            new C.NumberingFormat { FormatCode = "General", SourceLinked = true },
            new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo },
            new C.CrossingAxis { Val = crossingAxisId },
            crossAtMaximum ? new C.Crosses { Val = C.CrossesValues.Maximum } : new C.Crosses { Val = C.CrossesValues.AutoZero },
            new C.CrossBetween { Val = C.CrossBetweenValues.Between });

        return axis;
    }

    private static (uint CategoryAxisId, uint ValueAxisId) NextAxisIds()
    {
        var seed = (uint)Random.Shared.Next(100000, 900000);
        return (seed, seed + 1U);
    }
}
