namespace SIUTeam.PPT;

public enum PptxBevelPreset
{
    None,
    RelaxedInset,
    Circle,
    Slope,
    Cross,
    Angle,
    SoftRound,
    Convex,
    CoolSlant,
    Divot,
    Riblet,
    HardEdge,
    ArtDeco
}

public sealed record PptxVisualEffectsOptions
{
    public bool EnableShadow { get; init; }
    public int ShadowBlurRadiusPoints { get; init; } = 4;
    public int ShadowDistancePoints { get; init; } = 2;
    public int ShadowDirectionDegrees { get; init; } = 90;
    public PptxColor ShadowColor { get; init; } = PptxColor.Black;

    public bool EnableReflection { get; init; }
    public int ReflectionBlurRadiusPoints { get; init; } = 1;
    public int ReflectionDistancePoints { get; init; } = 1;
    public int ReflectionStartOpacityPercent { get; init; } = 50;

    public bool EnableGlow { get; init; }
    public int GlowRadiusPoints { get; init; }
    public PptxColor GlowColor { get; init; } = new(255, 192, 0);

    public int SoftEdgesRadiusPoints { get; init; }

    public bool Enable3D { get; init; }
    public int RotationXDegrees { get; init; }
    public int RotationYDegrees { get; init; }
    public int RotationZDegrees { get; init; }
    public PptxBevelPreset TopBevelPreset { get; init; } = PptxBevelPreset.None;
    public int TopBevelWidthPoints { get; init; }
    public int TopBevelHeightPoints { get; init; }

    public static PptxVisualEffectsOptions Max => new()
    {
        EnableShadow = true,
        ShadowBlurRadiusPoints = 24,
        ShadowDistancePoints = 24,
        ShadowDirectionDegrees = 315,
        ShadowColor = PptxColor.Black,
        EnableReflection = true,
        ReflectionBlurRadiusPoints = 8,
        ReflectionDistancePoints = 12,
        ReflectionStartOpacityPercent = 90,
        EnableGlow = true,
        GlowRadiusPoints = 18,
        GlowColor = new PptxColor(255, 192, 0),
        SoftEdgesRadiusPoints = 18,
        Enable3D = true,
        RotationXDegrees = 30,
        RotationYDegrees = 30,
        RotationZDegrees = 340,
        TopBevelPreset = PptxBevelPreset.Angle,
        TopBevelWidthPoints = 20,
        TopBevelHeightPoints = 10,
    };
}

internal static class PptxBevelPresetMapper
{
    internal static DocumentFormat.OpenXml.Drawing.BevelPresetValues? ToOpenXmlValue(PptxBevelPreset preset)
    {
        return preset switch
        {
            PptxBevelPreset.None => null,
            PptxBevelPreset.RelaxedInset => DocumentFormat.OpenXml.Drawing.BevelPresetValues.RelaxedInset,
            PptxBevelPreset.Circle => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Circle,
            PptxBevelPreset.Slope => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Slope,
            PptxBevelPreset.Cross => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Cross,
            PptxBevelPreset.Angle => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Angle,
            PptxBevelPreset.SoftRound => DocumentFormat.OpenXml.Drawing.BevelPresetValues.SoftRound,
            PptxBevelPreset.Convex => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Convex,
            PptxBevelPreset.CoolSlant => DocumentFormat.OpenXml.Drawing.BevelPresetValues.CoolSlant,
            PptxBevelPreset.Divot => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Divot,
            PptxBevelPreset.Riblet => DocumentFormat.OpenXml.Drawing.BevelPresetValues.Riblet,
            PptxBevelPreset.HardEdge => DocumentFormat.OpenXml.Drawing.BevelPresetValues.HardEdge,
            PptxBevelPreset.ArtDeco => DocumentFormat.OpenXml.Drawing.BevelPresetValues.ArtDeco,
            _ => null,
        };
    }
}