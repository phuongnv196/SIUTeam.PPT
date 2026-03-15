using System.IO.Compression;
using System.Text;
using Xunit;

namespace SIUTeam.PPT.Tests;

public class NativeSmartArtSnapshotTests
{
    [Fact]
    public void NativeListSnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-list",
            GoldenFileScenarioBuilder.CreateNativeSmartArtListSnapshot,
            "native-smartart-list.snapshot.txt");
    }

    [Fact]
    public void NativeProcessSnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-process",
            GoldenFileScenarioBuilder.CreateNativeSmartArtProcessSnapshot,
            "native-smartart-process.snapshot.txt");
    }

    [Fact]
    public void NativeHierarchySnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-hierarchy",
            GoldenFileScenarioBuilder.CreateNativeSmartArtHierarchySnapshot,
            "native-smartart-hierarchy.snapshot.txt");
    }

    [Fact]
    public void NativeCycleSnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-cycle",
            GoldenFileScenarioBuilder.CreateNativeSmartArtCycleSnapshot,
            "native-smartart-cycle.snapshot.txt");
    }

    [Fact]
    public void NativeMatrixSnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-matrix",
            GoldenFileScenarioBuilder.CreateNativeSmartArtMatrixSnapshot,
            "native-smartart-matrix.snapshot.txt");
    }

    [Fact]
    public void NativeRelationshipSnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-relationship",
            GoldenFileScenarioBuilder.CreateNativeSmartArtRelationshipSnapshot,
            "native-smartart-relationship.snapshot.txt");
    }

    [Fact]
    public void NativePyramidSnapshotMatchesGoldenFile()
    {
        AssertNativeSnapshot(
            "native-smartart-pyramid",
            GoldenFileScenarioBuilder.CreateNativeSmartArtPyramidSnapshot,
            "native-smartart-pyramid.snapshot.txt");
    }

    private static void AssertNativeSnapshot(string prefix, Action<string> builder, string baselineFileName)
    {
        var filePath = OpenXmlTestHelper.CreateTempPath(prefix);

        try
        {
            builder(filePath);
            OpenXmlTestHelper.AssertPackageValid(filePath);

            var actual = BuildSnapshot(filePath);
            var baselinePath = Path.Combine(OpenXmlTestHelper.GetTestsProjectRoot(), "Baselines", baselineFileName);
            Assert.True(File.Exists(baselinePath), $"Missing baseline file: {baselinePath}");

            var expected = File.ReadAllText(baselinePath).Trim();
            Assert.Equal(expected, actual.Trim());
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    private static string BuildSnapshot(string packagePath)
    {
        using var archive = ZipFile.OpenRead(packagePath);
        var entries = archive.Entries
            .Where(x => x.FullName.StartsWith("ppt/diagrams/", StringComparison.OrdinalIgnoreCase)
                     || x.FullName == "ppt/slides/slide1.xml"
                     || x.FullName == "ppt/slides/_rels/slide1.xml.rels")
            .OrderBy(x => x.FullName, StringComparer.Ordinal)
            .ToList();

        var sb = new StringBuilder();
        foreach (var entry in entries)
        {
            sb.AppendLine($"--- {entry.FullName} ---");
            using var stream = entry.Open();
            using var reader = new StreamReader(stream);
            var xml = reader.ReadToEnd();
            sb.AppendLine(OpenXmlTestHelper.NormalizeXmlForSnapshot(xml));
        }

        return sb.ToString().Trim();
    }
}
