namespace SIUTeam.PPT;

/// <summary>
/// Specifies the source type when inserting a picture.
/// </summary>
public enum PptxPictureSourceType
{
    /// <summary>
    /// Picture from local device/file system.
    /// </summary>
    Device,
    
    /// <summary>
    /// Picture from optional online stock service (e.g., Microsoft 365 Stock Images).
    /// </summary>
    StockImages,
    
    /// <summary>
    /// Picture from online search (e.g., Bing Images).
    /// </summary>
    OnlineSearch
}

/// <summary>
/// Picture enhancement and effect options.
/// </summary>
public sealed class PptxPictureOptions
{
    /// <summary>
    /// Source type of the picture (Device, Stock, Online).
    /// </summary>
    public PptxPictureSourceType SourceType { get; set; } = PptxPictureSourceType.Device;

    /// <summary>
    /// Border color for the picture frame.
    /// </summary>
    public PptxColor? BorderColor { get; set; }

    /// <summary>
    /// Border width in EMU (English Metric Units). 1 point ≈ 12700 EMU.
    /// Default: 9525 (0.75 points).
    /// </summary>
    public int BorderWidthEmu { get; set; } = 9525;

    /// <summary>
    /// Enable shadow effect on picture.
    /// </summary>
    public bool EnableShadow { get; set; }

    /// <summary>
    /// Shadow blur radius in points (if enabled).
    /// </summary>
    public int ShadowBlurRadius { get; set; } = 4;

    /// <summary>
    /// Enable reflection effect.
    /// </summary>
    public bool EnableReflection { get; set; }

    /// <summary>
    /// Advanced visual effects (glow, soft edges, bevel, 3D rotation).
    /// Legacy shadow/reflection properties remain supported and are merged when this is null.
    /// </summary>
    public PptxVisualEffectsOptions? Effects { get; set; }

    /// <summary>
    /// Brightness offset (-100 to 100).
    /// </summary>
    public int BrightnessOffset { get; set; }

    /// <summary>
    /// Contrast offset (-100 to 100).
    /// </summary>
    public int ContrastOffset { get; set; }

    /// <summary>
    /// Apply grayscale. Any value greater than 0 enables grayscale output.
    /// </summary>
    public int GrayscalePercent { get; set; }

    /// <summary>
    /// Compress picture quality (0-100, default -1 for no compression).
    /// </summary>
    public int CompressionQuality { get; set; } = -1;

    /// <summary>
    /// Enable artistic blur effect (0-4, 0=none).
    /// </summary>
    public int ArtisticBlur { get; set; }

    /// <summary>
    /// Enable pencil sketch effect (0-4, 0=none).
    /// </summary>
    public int PencilSketch { get; set; }

    /// <summary>
    /// Picture rotation in degrees.
    /// </summary>
    public int RotationDegrees { get; set; }

    /// <summary>
    /// Horizontal flip (mirror).
    /// </summary>
    public bool HorizontalFlip { get; set; }

    /// <summary>
    /// Vertical flip.
    /// </summary>
    public bool VerticalFlip { get; set; }

    /// <summary>
    /// Crop amount from the left in DrawingML percent units (0-100000).
    /// </summary>
    public int CropLeft { get; set; }

    /// <summary>
    /// Crop amount from the top in DrawingML percent units (0-100000).
    /// </summary>
    public int CropTop { get; set; }

    /// <summary>
    /// Crop amount from the right in DrawingML percent units (0-100000).
    /// </summary>
    public int CropRight { get; set; }

    /// <summary>
    /// Crop amount from the bottom in DrawingML percent units (0-100000).
    /// </summary>
    public int CropBottom { get; set; }

    /// <summary>
    /// Transparency level (0-100000, where 100000 = 100% transparent).
    /// </summary>
    public int TransparencyPercent { get; set; }

    /// <summary>
    /// Alt text for accessibility.
    /// </summary>
    public string? AltText { get; set; }

    /// <summary>
    /// Picture description for accessibility.
    /// </summary>
    public string? Description { get; set; }
}

/// <summary>
/// Picture source information for tracking where image came from.
/// </summary>
internal sealed record PptxPictureSource(PptxPictureSourceType SourceType, string? SourceUrl = null, string? SearchTerm = null);

public enum PptxPictureRenderSupportLevel
{
    NativeLikely,
    CodecDependent,
    FallbackRecommended
}

public sealed record PptxPictureFormatSupport(
    string Extension,
    PptxPictureRenderSupportLevel SupportLevel,
    string Notes);

public static class PptxPictureFormatSupportCatalog
{
    public static PptxPictureFormatSupport Evaluate(string extension)
    {
        var normalized = extension.StartsWith('.') ? extension.ToLowerInvariant() : $".{extension.ToLowerInvariant()}";

        return normalized switch
        {
            ".png" or ".jpg" or ".jpeg" or ".jfif" or ".jpe" or ".gif" or ".bmp" or ".dib" or ".rle" or ".tif" or ".tiff" =>
                new PptxPictureFormatSupport(normalized, PptxPictureRenderSupportLevel.NativeLikely, "Widely supported by desktop PowerPoint."),
            ".emf" or ".wmf" =>
                new PptxPictureFormatSupport(normalized, PptxPictureRenderSupportLevel.NativeLikely, "Commonly supported vector/metafile formats in Windows PowerPoint."),
            ".svg" =>
                new PptxPictureFormatSupport(normalized, PptxPictureRenderSupportLevel.CodecDependent, "Usually supported in modern Microsoft 365 builds, but older PowerPoint versions may rasterize or fail."),
            ".heic" or ".heif" or ".hif" or ".avif" or ".webp" =>
                new PptxPictureFormatSupport(normalized, PptxPictureRenderSupportLevel.CodecDependent, "Support depends on PowerPoint version and installed codecs. PNG/JPEG fallback is recommended for broad compatibility."),
            ".ico" or ".emz" or ".wmz" =>
                new PptxPictureFormatSupport(normalized, PptxPictureRenderSupportLevel.FallbackRecommended, "May be accepted by package content types, but rendering behavior is inconsistent in PowerPoint. Prefer PNG/JPEG fallback."),
            _ => new PptxPictureFormatSupport(normalized, PptxPictureRenderSupportLevel.FallbackRecommended, "Unknown rendering support. Prefer PNG/JPEG fallback.")
        };
    }
}
