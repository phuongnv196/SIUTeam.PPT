namespace SIUTeam.PPT;

public enum PptxTextAlignment
{
    Left,
    Center,
    Right,
    Justify,
    Distributed
}

public enum PptxTextAutoFitMode
{
    None,
    Normal,
    Shape
}

public enum PptxVerticalTextMode
{
    Horizontal,
    Vertical,
    Vertical270,
    WordArtVertical
}

public enum PptxTextAnchor
{
    Top,
    Middle,
    Bottom
}

public enum PptxBulletType
{
    None,
    Symbol,
    Numbered
}

public sealed record PptxBulletOptions
{
    public PptxBulletType Type { get; init; }
    public char Character { get; init; } = '•';
    public string FontFamily { get; init; } = "Calibri";
    public int StartAt { get; init; } = 1;
}

public sealed record PptxTextRun(string Text)
{
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public string FontFamily { get; init; } = "Calibri";
    public int FontSize { get; init; } = 1800;
    public PptxColor Color { get; init; } = default;
}

public sealed record PptxParagraph
{
    public IReadOnlyList<PptxTextRun> Runs { get; init; } = Array.Empty<PptxTextRun>();
    public PptxTextAlignment Alignment { get; init; } = PptxTextAlignment.Left;
    public PptxBulletOptions? Bullet { get; init; }
    public int Level { get; init; }
    public int? LeftMargin { get; init; }
    public int? Indent { get; init; }
    public int? SpaceBeforePoints { get; init; }
    public int? SpaceAfterPoints { get; init; }
    public int? LineSpacingPercent { get; init; }

    public static PptxParagraph FromText(string text, int fontSize = 1800, string fontFamily = "Calibri", PptxColor? color = null)
    {
        return new PptxParagraph
        {
            Runs = new[]
            {
                new PptxTextRun(text)
                {
                    FontSize = fontSize,
                    FontFamily = fontFamily,
                    Color = color ?? PptxColor.Black
                }
            }
        };
    }
}

public sealed record PptxTextBodyOptions
{
    public PptxTextAutoFitMode AutoFit { get; init; } = PptxTextAutoFitMode.None;
    public PptxVerticalTextMode VerticalText { get; init; } = PptxVerticalTextMode.Horizontal;
    public PptxTextAnchor Anchor { get; init; } = PptxTextAnchor.Top;
    public int MarginLeft { get; init; }
    public int MarginTop { get; init; }
    public int MarginRight { get; init; }
    public int MarginBottom { get; init; }
}

public sealed record PptxTableOptions
{
    public bool FirstRow { get; init; } = true;
    public bool BandRow { get; init; } = true;
    public string? StyleId { get; init; } = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
    public IReadOnlyList<long>? ColumnWidths { get; init; }
}

public sealed record PptxTableCellOptions
{
    public IReadOnlyList<PptxParagraph> Paragraphs { get; init; } = Array.Empty<PptxParagraph>();
    public PptxTextBodyOptions? TextOptions { get; init; }
    public PptxColor? FillColor { get; init; }
    public PptxColor? BorderColor { get; init; }
    public int BorderWidthEmu { get; init; } = 12700;

    public static PptxTableCellOptions FromText(string text, int fontSize = 1800, string fontFamily = "Calibri", PptxColor? color = null)
    {
        return new PptxTableCellOptions
        {
            Paragraphs = new[] { PptxParagraph.FromText(text, fontSize, fontFamily, color) }
        };
    }
}