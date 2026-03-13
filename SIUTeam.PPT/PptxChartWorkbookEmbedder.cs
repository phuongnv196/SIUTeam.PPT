using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace SIUTeam.PPT;

/// <summary>
/// Embeds a minimal xlsx workbook into a ChartPart so that desktop PowerPoint
/// can open the "Edit Data" pane. The chart still renders from its inline
/// literal values for cross-platform compatibility.
/// </summary>
internal static class ChartWorkbookEmbedder
{
    private const string XlsxContentType =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    internal static void Embed(ChartPart chartPart, C.ChartSpace chartSpace)
    {
        var bindings = ExtractSeriesBindings(chartSpace);
        if (bindings.Count == 0)
        {
            return;
        }

        var embeddedPart = chartPart.AddEmbeddedPackagePart(XlsxContentType);
        WriteWorkbook(embeddedPart, bindings);
        BindChartReferences(chartSpace, bindings);

        var relId = chartPart.GetIdOfPart(embeddedPart);
        chartSpace.Append(new C.ExternalData { Id = relId });
    }

    private static void WriteWorkbook(EmbeddedPackagePart part, IReadOnlyList<WorkbookSeriesBinding> bindings)
    {
        using var wb = SpreadsheetDocument.Create(
            part.GetStream(FileMode.Create),
            DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook);

        var wbPart = wb.AddWorkbookPart();
        wbPart.Workbook = new Workbook();

        var wsPart = wbPart.AddNewPart<WorksheetPart>();
        var sheetData = new SheetData();
        wsPart.Worksheet = new Worksheet(sheetData);

        var sheetId = wbPart.GetIdOfPart(wsPart);
        wbPart.Workbook.AppendChild(new Sheets(
            new Sheet { Id = sheetId, SheetId = 1U, Name = "Chart Data" }));

        var ordered = bindings.OrderBy(x => x.Index).ToArray();
        var header = ResolveHeaderCategories(ordered);
        var headerAsNumeric = ordered.All(x => x.NumericCategoryAxis);

        // Row 1: blank header | Category1 | Category2 | ...
        var headerRow = new Row { RowIndex = 1U };
        headerRow.AppendChild(MakeTextCell("A1", string.Empty));
        for (var c = 0; c < header.Count; c++)
        {
            var cellRef = ColLetter(c + 2) + "1";
            if (headerAsNumeric && double.TryParse(header[c], NumberStyles.Float, CultureInfo.InvariantCulture, out var numericHeader))
            {
                headerRow.AppendChild(MakeNumberCell(cellRef, numericHeader));
            }
            else
            {
                headerRow.AppendChild(MakeTextCell(cellRef, header[c]));
            }
        }
        sheetData.AppendChild(headerRow);

        // Row 2+: SeriesName | value1 | value2 | ...
        for (var r = 0; r < ordered.Length; r++)
        {
            var series = ordered[r];
            var dataRow = new Row { RowIndex = (uint)(r + 2) };
            dataRow.AppendChild(MakeTextCell("A" + (r + 2), series.Name));
            for (var c = 0; c < series.Values.Count; c++)
            {
                dataRow.AppendChild(MakeNumberCell(ColLetter(c + 2) + (r + 2), series.Values[c]));
            }
            sheetData.AppendChild(dataRow);
        }

        wbPart.Workbook.Save();
    }

    private static void BindChartReferences(C.ChartSpace chartSpace, IReadOnlyList<WorkbookSeriesBinding> bindings)
    {
        var ordered = bindings.OrderBy(x => x.Index).ToArray();
        var rowByIndex = ordered
            .Select((series, idx) => new { series.Index, Row = idx + 2 })
            .ToDictionary(x => x.Index, x => x.Row);

        var header = ResolveHeaderCategories(ordered);
        var headerEndColumn = ColLetter(header.Count + 1);

        foreach (var series in chartSpace.Descendants<C.BarChartSeries>())
        {
            BindStandardSeries(series.Index?.Val ?? 0U, series, rowByIndex, header, headerEndColumn);
        }

        foreach (var series in chartSpace.Descendants<C.LineChartSeries>())
        {
            BindStandardSeries(series.Index?.Val ?? 0U, series, rowByIndex, header, headerEndColumn);
        }

        foreach (var series in chartSpace.Descendants<C.AreaChartSeries>())
        {
            BindStandardSeries(series.Index?.Val ?? 0U, series, rowByIndex, header, headerEndColumn);
        }

        foreach (var series in chartSpace.Descendants<C.PieChartSeries>())
        {
            BindStandardSeries(series.Index?.Val ?? 0U, series, rowByIndex, header, headerEndColumn);
        }

        foreach (var series in chartSpace.Descendants<C.RadarChartSeries>())
        {
            BindStandardSeries(series.Index?.Val ?? 0U, series, rowByIndex, header, headerEndColumn);
        }

        foreach (var series in chartSpace.Descendants<C.ScatterChartSeries>())
        {
            var index = series.Index?.Val ?? 0U;
            if (!rowByIndex.TryGetValue(index, out var row))
            {
                continue;
            }

            var bound = ordered.First(x => x.Index == index);
            var seriesRow = row.ToString(CultureInfo.InvariantCulture);
            var valuesEndColumn = ColLetter(bound.Values.Count + 1);

            ReplaceChild(series, new C.SeriesText(
                new C.StringReference(
                    new C.Formula($"'Chart Data'!$A${seriesRow}"),
                    CreateStringCache([bound.Name]))));

            ReplaceChild(series, new C.XValues(
                new C.NumberReference(
                    new C.Formula($"'Chart Data'!$B$1:${headerEndColumn}$1"),
                    CreateNumberCache(bound.Categories
                        .Select(x => double.TryParse(x, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? n : 0d)
                        .ToArray()))));

            ReplaceChild(series, new C.YValues(
                new C.NumberReference(
                    new C.Formula($"'Chart Data'!$B${seriesRow}:${valuesEndColumn}${seriesRow}"),
                    CreateNumberCache(bound.Values))));
        }
    }

    private static void BindStandardSeries<TSeries>(
        uint index,
        TSeries series,
        IReadOnlyDictionary<uint, int> rowByIndex,
        IReadOnlyList<string> header,
        string headerEndColumn)
        where TSeries : OpenXmlCompositeElement
    {
        if (!rowByIndex.TryGetValue(index, out var row))
        {
            return;
        }

        var values = ReadNumberValues(series.GetFirstChild<C.Values>());
        var name = ReadSeriesName(series.GetFirstChild<C.SeriesText>());
        var seriesRow = row.ToString(CultureInfo.InvariantCulture);
        var valuesEndColumn = ColLetter(values.Count + 1);

        ReplaceChild(series, new C.SeriesText(
            new C.StringReference(
                new C.Formula($"'Chart Data'!$A${seriesRow}"),
                CreateStringCache([name]))));

        ReplaceChild(series, new C.CategoryAxisData(
            new C.StringReference(
                new C.Formula($"'Chart Data'!$B$1:${headerEndColumn}$1"),
                CreateStringCache(header))));

        ReplaceChild(series, new C.Values(
            new C.NumberReference(
                new C.Formula($"'Chart Data'!$B${seriesRow}:${valuesEndColumn}${seriesRow}"),
                CreateNumberCache(values))));
    }

    private static void ReplaceChild<TChild>(OpenXmlCompositeElement parent, TChild child)
        where TChild : OpenXmlElement
    {
        var existing = parent.GetFirstChild<TChild>();
        if (existing is null)
        {
            parent.Append(child);
            return;
        }

        parent.ReplaceChild(child, existing);
    }

    private static IReadOnlyList<WorkbookSeriesBinding> ExtractSeriesBindings(C.ChartSpace chartSpace)
    {
        var result = new List<WorkbookSeriesBinding>();

        result.AddRange(chartSpace.Descendants<C.BarChartSeries>().Select(x => new WorkbookSeriesBinding(
            x.Index?.Val ?? 0U,
            ReadSeriesName(x.GetFirstChild<C.SeriesText>()),
            ReadCategoryValues(x.GetFirstChild<C.CategoryAxisData>()),
            ReadNumberValues(x.GetFirstChild<C.Values>()),
            false)));

        result.AddRange(chartSpace.Descendants<C.LineChartSeries>().Select(x => new WorkbookSeriesBinding(
            x.Index?.Val ?? 0U,
            ReadSeriesName(x.GetFirstChild<C.SeriesText>()),
            ReadCategoryValues(x.GetFirstChild<C.CategoryAxisData>()),
            ReadNumberValues(x.GetFirstChild<C.Values>()),
            false)));

        result.AddRange(chartSpace.Descendants<C.AreaChartSeries>().Select(x => new WorkbookSeriesBinding(
            x.Index?.Val ?? 0U,
            ReadSeriesName(x.GetFirstChild<C.SeriesText>()),
            ReadCategoryValues(x.GetFirstChild<C.CategoryAxisData>()),
            ReadNumberValues(x.GetFirstChild<C.Values>()),
            false)));

        result.AddRange(chartSpace.Descendants<C.PieChartSeries>().Select(x => new WorkbookSeriesBinding(
            x.Index?.Val ?? 0U,
            ReadSeriesName(x.GetFirstChild<C.SeriesText>()),
            ReadCategoryValues(x.GetFirstChild<C.CategoryAxisData>()),
            ReadNumberValues(x.GetFirstChild<C.Values>()),
            false)));

        result.AddRange(chartSpace.Descendants<C.RadarChartSeries>().Select(x => new WorkbookSeriesBinding(
            x.Index?.Val ?? 0U,
            ReadSeriesName(x.GetFirstChild<C.SeriesText>()),
            ReadCategoryValues(x.GetFirstChild<C.CategoryAxisData>()),
            ReadNumberValues(x.GetFirstChild<C.Values>()),
            false)));

        result.AddRange(chartSpace.Descendants<C.ScatterChartSeries>().Select(x => new WorkbookSeriesBinding(
            x.Index?.Val ?? 0U,
            ReadSeriesName(x.GetFirstChild<C.SeriesText>()),
            ReadNumberValues(x.GetFirstChild<C.XValues>()).Select(v => v.ToString("G", CultureInfo.InvariantCulture)).ToArray(),
            ReadNumberValues(x.GetFirstChild<C.YValues>()),
            true)));

        return result.OrderBy(x => x.Index).ToArray();
    }

    private static string ReadSeriesName(C.SeriesText? seriesText)
    {
        if (seriesText is null)
        {
            return "Series";
        }

        var numericValue = seriesText.GetFirstChild<C.NumericValue>()?.Text;
        if (!string.IsNullOrWhiteSpace(numericValue))
        {
            return numericValue;
        }

        var stringPoint = seriesText.Descendants<C.StringPoint>().FirstOrDefault()?.NumericValue?.Text;
        if (!string.IsNullOrWhiteSpace(stringPoint))
        {
            return stringPoint;
        }

        var numericPoint = seriesText.Descendants<C.NumericPoint>().FirstOrDefault()?.NumericValue?.Text;
        if (!string.IsNullOrWhiteSpace(numericPoint))
        {
            return numericPoint;
        }

        return "Series";
    }

    private static IReadOnlyList<string> ReadCategoryValues(C.CategoryAxisData? categoryAxisData)
    {
        if (categoryAxisData is null)
        {
            return [];
        }

        var stringPoints = categoryAxisData.Descendants<C.StringPoint>()
            .OrderBy(x => x.Index?.Value ?? 0U)
            .Select(x => x.NumericValue?.Text ?? string.Empty)
            .ToArray();
        if (stringPoints.Length > 0)
        {
            return stringPoints;
        }

        var numericPoints = categoryAxisData.Descendants<C.NumericPoint>()
            .OrderBy(x => x.Index?.Value ?? 0U)
            .Select(x => x.NumericValue?.Text ?? string.Empty)
            .ToArray();
        if (numericPoints.Length > 0)
        {
            return numericPoints;
        }

        return [];
    }

    private static IReadOnlyList<double> ReadNumberValues(OpenXmlCompositeElement? valuesElement)
    {
        if (valuesElement is null)
        {
            return [];
        }

        return valuesElement.Descendants<C.NumericPoint>()
            .OrderBy(x => x.Index?.Value ?? 0U)
            .Select(x =>
            {
                var text = x.NumericValue?.Text ?? "0";
                return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed)
                    ? parsed
                    : 0d;
            })
            .ToArray();
    }

    private static IReadOnlyList<string> ResolveHeaderCategories(IReadOnlyList<WorkbookSeriesBinding> bindings)
    {
        var best = bindings
            .OrderByDescending(x => x.Categories.Count)
            .Select(x => x.Categories)
            .FirstOrDefault(x => x.Count > 0);

        if (best is not null)
        {
            return best;
        }

        var maxPoints = bindings.Max(x => x.Values.Count);
        return Enumerable.Range(1, maxPoints).Select(i => $"P{i}").ToArray();
    }

    private static C.StringCache CreateStringCache(IReadOnlyList<string> values)
    {
        var cache = new C.StringCache { PointCount = new C.PointCount { Val = (uint)values.Count } };
        for (var i = 0; i < values.Count; i++)
        {
            cache.Append(new C.StringPoint { Index = (uint)i, NumericValue = new C.NumericValue(values[i]) });
        }

        return cache;
    }

    private static C.NumberingCache CreateNumberCache(IReadOnlyList<double> values)
    {
        var cache = new C.NumberingCache
        {
            FormatCode = new C.FormatCode("General"),
            PointCount = new C.PointCount { Val = (uint)values.Count }
        };

        for (var i = 0; i < values.Count; i++)
        {
            cache.Append(new C.NumericPoint
            {
                Index = (uint)i,
                NumericValue = new C.NumericValue(values[i].ToString("G", CultureInfo.InvariantCulture))
            });
        }

        return cache;
    }

    private static Cell MakeTextCell(string cellRef, string text) =>
        new()
        {
            CellReference = cellRef,
            DataType = CellValues.InlineString,
            InlineString = new InlineString(new Text(text))
        };

    private static Cell MakeNumberCell(string cellRef, double value) =>
        new()
        {
            CellReference = cellRef,
            DataType = CellValues.Number,
            CellValue = new CellValue(value.ToString("G", CultureInfo.InvariantCulture))
        };

    /// <summary>Converts a 1-based column index to an Excel column letter (1=A, 2=B, 27=AA).</summary>
    private static string ColLetter(int oneBasedCol)
    {
        var sb = new StringBuilder();
        while (oneBasedCol > 0)
        {
            oneBasedCol--;
            sb.Insert(0, (char)('A' + oneBasedCol % 26));
            oneBasedCol /= 26;
        }
        return sb.ToString();
    }

    private sealed record WorkbookSeriesBinding(
        uint Index,
        string Name,
        IReadOnlyList<string> Categories,
        IReadOnlyList<double> Values,
        bool NumericCategoryAxis);
}
