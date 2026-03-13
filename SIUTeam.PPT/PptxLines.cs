using DocumentFormat.OpenXml.Drawing;
using A = DocumentFormat.OpenXml.Drawing;

namespace SIUTeam.PPT;

public enum PptxLineDashStyle
{
    Solid,
    Dot,
    Dash,
    DashDot,
    LongDash,
    LongDashDot,
    SystemDot,
    SystemDash,
    SystemDashDot
}

public enum PptxLineJoinStyle
{
    Miter,
    Round,
    Bevel
}

public enum PptxArrowheadStyle
{
    None,
    Triangle,
    Stealth,
    Diamond,
    Oval,
    Open
}

public enum PptxArrowheadLength
{
    Short,
    Medium,
    Long
}

public enum PptxArrowheadWidth
{
    Narrow,
    Medium,
    Wide
}

public sealed record PptxLineEndStyle(
    PptxArrowheadStyle Style = PptxArrowheadStyle.None,
    PptxArrowheadLength Length = PptxArrowheadLength.Medium,
    PptxArrowheadWidth Width = PptxArrowheadWidth.Medium);

public sealed record PptxLineOptions
{
    public PptxColor Color { get; init; } = PptxColor.Black;
    public int WidthEmu { get; init; } = 12700;
    public PptxLineDashStyle DashStyle { get; init; } = PptxLineDashStyle.Solid;
    public PptxLineJoinStyle JoinStyle { get; init; } = PptxLineJoinStyle.Miter;
    public PptxLineEndStyle StartArrow { get; init; } = new();
    public PptxLineEndStyle EndArrow { get; init; } = new();
}

public enum PptxConnectorType
{
    Straight,
    Bent2,
    Bent3,
    Bent4,
    Bent5,
    Curved2,
    Curved3,
    Curved4,
    Curved5
}

internal static class PptxLineMapper
{
    internal static PresetLineDashValues ToDashValue(PptxLineDashStyle style)
    {
        return style switch
        {
            PptxLineDashStyle.Dot => PresetLineDashValues.Dot,
            PptxLineDashStyle.Dash => PresetLineDashValues.Dash,
            PptxLineDashStyle.DashDot => PresetLineDashValues.DashDot,
            PptxLineDashStyle.LongDash => PresetLineDashValues.LargeDash,
            PptxLineDashStyle.LongDashDot => PresetLineDashValues.LargeDashDot,
            PptxLineDashStyle.SystemDot => PresetLineDashValues.SystemDot,
            PptxLineDashStyle.SystemDash => PresetLineDashValues.SystemDash,
            PptxLineDashStyle.SystemDashDot => PresetLineDashValues.SystemDashDot,
            _ => PresetLineDashValues.Solid
        };
    }

    internal static LineEndValues ToLineEndValue(PptxArrowheadStyle style)
    {
        return style switch
        {
            PptxArrowheadStyle.Triangle => LineEndValues.Triangle,
            PptxArrowheadStyle.Stealth => LineEndValues.Stealth,
            PptxArrowheadStyle.Diamond => LineEndValues.Diamond,
            PptxArrowheadStyle.Oval => LineEndValues.Oval,
            PptxArrowheadStyle.Open => LineEndValues.Arrow,
            _ => LineEndValues.None
        };
    }

    internal static LineEndLengthValues ToLineEndLength(PptxArrowheadLength length)
    {
        return length switch
        {
            PptxArrowheadLength.Short => LineEndLengthValues.Small,
            PptxArrowheadLength.Long => LineEndLengthValues.Large,
            _ => LineEndLengthValues.Medium
        };
    }

    internal static LineEndWidthValues ToLineEndWidth(PptxArrowheadWidth width)
    {
        return width switch
        {
            PptxArrowheadWidth.Narrow => LineEndWidthValues.Small,
            PptxArrowheadWidth.Wide => LineEndWidthValues.Large,
            _ => LineEndWidthValues.Medium
        };
    }

    internal static ShapeTypeValues ToConnectorShapeType(PptxConnectorType connectorType)
    {
        return connectorType switch
        {
            PptxConnectorType.Bent2 => ShapeTypeValues.BentConnector2,
            PptxConnectorType.Bent3 => ShapeTypeValues.BentConnector3,
            PptxConnectorType.Bent4 => ShapeTypeValues.BentConnector4,
            PptxConnectorType.Bent5 => ShapeTypeValues.BentConnector5,
            PptxConnectorType.Curved2 => ShapeTypeValues.CurvedConnector2,
            PptxConnectorType.Curved3 => ShapeTypeValues.CurvedConnector3,
            PptxConnectorType.Curved4 => ShapeTypeValues.CurvedConnector4,
            PptxConnectorType.Curved5 => ShapeTypeValues.CurvedConnector5,
            _ => ShapeTypeValues.StraightConnector1
        };
    }
}
