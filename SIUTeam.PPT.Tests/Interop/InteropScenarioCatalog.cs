namespace SIUTeam.PPT.Tests.Interop;

public sealed record InteropScenarioDefinition(
    string Name,
    bool IncludeTable = true,
    bool IncludeChart = false,
    bool IncludeImage = false,
    bool IncludeGradientBackground = false,
    bool IncludeTransition = false,
    bool IncludeAnimation = false,
    bool UseCustomLayout = false,
    bool IncludeSecondSlide = false);

internal static class InteropScenarioCatalog
{
    private static readonly IReadOnlyList<InteropScenarioDefinition> Scenarios =
    [
        new("baseline-content", IncludeTable: true),
        new("chart-basic", IncludeChart: true, IncludeSecondSlide: true),
        new("image-basic", IncludeImage: true),
        new("gradient-and-table", IncludeGradientBackground: true, IncludeTable: true),
        new("desktop-motion", IncludeTransition: true, IncludeAnimation: true),
        new("custom-layout", UseCustomLayout: true, IncludeTable: true),
        new("content-mixed", IncludeTable: true, IncludeImage: true, IncludeChart: true, IncludeSecondSlide: true),
        new("chart-and-gradient", IncludeChart: true, IncludeGradientBackground: true, IncludeSecondSlide: true),
        new("layout-and-image", UseCustomLayout: true, IncludeImage: true),
        new("full-smoke", IncludeTable: true, IncludeChart: true, IncludeImage: true, IncludeGradientBackground: true, IncludeTransition: true, IncludeAnimation: true, UseCustomLayout: true, IncludeSecondSlide: true),
    ];

    private static readonly IReadOnlyList<InteropEnvironment> Environments =
    [
        InteropEnvironment.DesktopWindows,
        InteropEnvironment.PowerPointWeb,
        InteropEnvironment.MacOS,
    ];

    public static IReadOnlyList<InteropScenarioDefinition> GetScenarios() => Scenarios;

    public static IReadOnlyList<InteropEnvironment> GetEnvironments() => Environments;

    public static IEnumerable<object[]> GetMatrixTheoryData()
    {
        foreach (var environment in Environments)
        {
            foreach (var scenario in Scenarios)
            {
                yield return [environment, scenario];
            }
        }
    }
}
