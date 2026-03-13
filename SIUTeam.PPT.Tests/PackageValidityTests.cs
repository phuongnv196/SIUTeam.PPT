using Xunit;

namespace SIUTeam.PPT.Tests;

public class PackageValidityTests
{
    [Theory]
    [InlineData("slide")]
    [InlineData("chart")]
    [InlineData("picture")]
    [InlineData("animation")]
    public void GeneratedPackagesPassOpenXmlValidation(string scenario)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath($"package-valid-{scenario}");

        try
        {
            BuildScenario(scenario, filePath);
            OpenXmlTestHelper.AssertPackageValid(filePath);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    private static void BuildScenario(string scenario, string filePath)
    {
        switch (scenario)
        {
            case "slide":
                GoldenFileScenarioBuilder.CreateSlideSnapshot(filePath);
                break;
            case "chart":
                GoldenFileScenarioBuilder.CreateChartSnapshot(filePath);
                break;
            case "picture":
                GoldenFileScenarioBuilder.CreatePictureSnapshot(filePath);
                break;
            case "animation":
                GoldenFileScenarioBuilder.CreateAnimationSnapshot(filePath);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(scenario), scenario, "Unknown test scenario.");
        }
    }
}