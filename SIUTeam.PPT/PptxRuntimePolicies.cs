namespace SIUTeam.PPT;

public enum PptxChartRenderStrategy
{
    Auto,
    NativePreferred,
    FallbackOnly
}

public sealed record PptxInputPolicy
{
    public long MaxImageBytes { get; init; } = 50L * 1024 * 1024;
    public long MaxTemplateBytes { get; init; } = 200L * 1024 * 1024;
    public IReadOnlySet<string> AllowedImageExtensions { get; init; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".png", ".jpg", ".jpeg", ".jfif", ".jpe",
            ".gif", ".bmp", ".dib", ".rle", ".tif", ".tiff",
            ".emf", ".wmf", ".emz", ".wmz", ".svg", ".ico",
            ".heif", ".heic", ".hif", ".avif", ".webp"
        };
}

public static class PptxRuntimeOptions
{
    private static PptxInputPolicy _inputPolicy = new();

    public static PptxInputPolicy InputPolicy => _inputPolicy;

    public static void ConfigureInputPolicy(PptxInputPolicy policy)
    {
        ArgumentNullException.ThrowIfNull(policy);
        _inputPolicy = policy;
    }
}

public sealed class PptxOperationException : InvalidOperationException
{
    public string Operation { get; }
    public string? SlideName { get; }
    public string? TargetName { get; }
    public string? DetailCode { get; }

    public PptxOperationException(
        string operation,
        string message,
        string? detailCode = null,
        string? slideName = null,
        string? targetName = null,
        Exception? innerException = null)
        : base(message, innerException)
    {
        Operation = operation;
        SlideName = slideName;
        TargetName = targetName;
        DetailCode = detailCode;
    }
}
