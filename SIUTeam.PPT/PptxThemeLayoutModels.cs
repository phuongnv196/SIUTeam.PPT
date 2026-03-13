namespace SIUTeam.PPT;

public enum PptxSlideLayoutKind
{
    Blank,
    Title,
    TitleAndContent,
    SectionHeader,
    Custom
}

public enum PptxPlaceholderKind
{
    Title,
    Subtitle,
    Body,
    Content,
    Picture,
    Chart,
    Table,
    Footer,
    SlideNumber,
    DateAndTime
}

public sealed record PptxThemeOptions
{
    public string Name { get; init; } = "Office Theme";
    public string ColorSchemeName { get; init; } = "Office";
    public string FontSchemeName { get; init; } = "Office";
    public string FormatSchemeName { get; init; } = "Office";
    public string MajorLatinFont { get; init; } = "Calibri";
    public string MinorLatinFont { get; init; } = "Calibri";
    public PptxColor Dark1 { get; init; } = PptxColor.Black;
    public PptxColor Light1 { get; init; } = PptxColor.White;
    public PptxColor Dark2 { get; init; } = new(31, 73, 125);
    public PptxColor Light2 { get; init; } = new(238, 236, 225);
    public PptxColor Accent1 { get; init; } = new(79, 129, 189);
    public PptxColor Accent2 { get; init; } = new(192, 80, 77);
    public PptxColor Accent3 { get; init; } = new(155, 187, 89);
    public PptxColor Accent4 { get; init; } = new(128, 100, 162);
    public PptxColor Accent5 { get; init; } = new(75, 172, 198);
    public PptxColor Accent6 { get; init; } = new(247, 150, 70);
    public PptxColor Hyperlink { get; init; } = new(0, 0, 255);
    public PptxColor FollowedHyperlink { get; init; } = new(128, 0, 128);
}

public sealed record PptxPlaceholderDefinition(PptxPlaceholderKind Kind, PptxRect Rect, string Name)
{
    public uint? Index { get; init; }
}

public sealed record PptxSlideLayoutOptions
{
    public string Name { get; init; } = "Custom Layout";
    public PptxSlideLayoutKind Kind { get; init; } = PptxSlideLayoutKind.Custom;
    public IReadOnlyList<PptxPlaceholderDefinition> Placeholders { get; init; } = Array.Empty<PptxPlaceholderDefinition>();
}

public sealed record PptxGradientStop(int PositionPercent, PptxColor Color);

public sealed record PptxGradientBackgroundOptions
{
    public IReadOnlyList<PptxGradientStop> Stops { get; init; } = Array.Empty<PptxGradientStop>();
    public int AngleDegrees { get; init; } = 90;
}