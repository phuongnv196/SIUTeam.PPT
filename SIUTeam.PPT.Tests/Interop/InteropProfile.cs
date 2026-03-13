namespace SIUTeam.PPT.Tests.Interop;

public enum InteropEnvironment
{
    DesktopWindows,
    PowerPointWeb,
    MacOS,
}

public sealed record InteropScenarioResult(
    string ScenarioName,
    InteropEnvironment Environment,
    bool Passed,
    string? Notes);
