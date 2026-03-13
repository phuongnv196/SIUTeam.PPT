using System.Globalization;
using System.Text;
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

    internal static void Embed(ChartPart chartPart, C.ChartSpace chartSpace, PptxChartData data)
    {
        var embeddedPart = chartPart.AddEmbeddedPackagePart(XlsxContentType);
        WriteWorkbook(embeddedPart, data);

        var relId = chartPart.GetIdOfPart(embeddedPart);
        chartSpace.Append(new C.ExternalData { Id = relId });
    }

    private static void WriteWorkbook(EmbeddedPackagePart part, PptxChartData data)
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

        // Row 1: blank header | Category1 | Category2 | …
        var headerRow = new Row { RowIndex = 1U };
        headerRow.AppendChild(MakeTextCell("A1", string.Empty));
        for (int c = 0; c < data.Categories.Count; c++)
        {
            headerRow.AppendChild(MakeTextCell(ColLetter(c + 2) + "1", data.Categories[c]));
        }
        sheetData.AppendChild(headerRow);

        // Row 2+: SeriesName | value1 | value2 | …
        for (int r = 0; r < data.Series.Count; r++)
        {
            var series = data.Series[r];
            var dataRow = new Row { RowIndex = (uint)(r + 2) };
            dataRow.AppendChild(MakeTextCell("A" + (r + 2), series.Name));
            for (int c = 0; c < series.Values.Count; c++)
            {
                dataRow.AppendChild(MakeNumberCell(ColLetter(c + 2) + (r + 2), series.Values[c]));
            }
            sheetData.AppendChild(dataRow);
        }

        wbPart.Workbook.Save();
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
}
