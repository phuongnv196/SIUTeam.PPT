using Xunit;

namespace SIUTeam.PPT.Tests;

public class GoldenFileTests
{
    [Fact]
    public void SlideXmlMatchesGoldenFile()
    {
        AssertGolden("golden-slide", GoldenFileScenarioBuilder.CreateSlideSnapshot, "ppt/slides/slide1.xml", "slide.snapshot.xml");
    }

    [Fact]
    public void ChartXmlMatchesGoldenFile()
    {
        AssertGolden("golden-chart", GoldenFileScenarioBuilder.CreateChartSnapshot, "ppt/slides/charts/chart1.xml", "chart.snapshot.xml");
    }

    [Fact]
    public void PictureXmlMatchesGoldenFile()
    {
        AssertGolden("golden-picture", GoldenFileScenarioBuilder.CreatePictureSnapshot, "ppt/slides/slide1.xml", "picture.snapshot.xml");
    }

    [Fact]
    public void AnimationXmlMatchesGoldenFile()
    {
        AssertGolden("golden-animation", GoldenFileScenarioBuilder.CreateAnimationSnapshot, "ppt/slides/slide1.xml", "animation.snapshot.xml");
    }

    private static void AssertGolden(string prefix, Action<string> builder, string entryName, string baselineFileName)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath(prefix);

        try
        {
            builder(filePath);
            OpenXmlTestHelper.AssertPackageValid(filePath);

            var actualXml = OpenXmlTestHelper.ReadPackageEntryXml(filePath, entryName);
            OpenXmlTestHelper.AssertGoldenFileMatches(baselineFileName, actualXml);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }
}