using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace SIUTeam.PPT.Tests;

internal static partial class OpenXmlTestHelper
{
    public static string CreateTempPath(string prefix, string extension = ".pptx")
    {
        return Path.Combine(Path.GetTempPath(), $"{prefix}-{Guid.NewGuid():N}{extension}");
    }

    public static void AssertPackageValid(string filePath)
    {
        using var document = PresentationDocument.Open(filePath, false);
        var validator = new OpenXmlValidator();
        AssertNoValidationErrors(validator.Validate(document));
    }

    public static void AssertNoValidationErrors(IEnumerable<ValidationErrorInfo> errors)
    {
        var list = errors.ToList();
        if (list.Count == 0)
        {
            return;
        }

        var details = string.Join(
            Environment.NewLine,
            list.Select(x => $"{x.Description} | Part: {x.Part?.Uri} | Path: {x.Path?.XPath}"));

        Assert.Fail(details);
    }

    public static void AssertGoldenFileMatches(string baselineFileName, string actualXml)
    {
        var baselinePath = Path.Combine(GetTestsProjectRoot(), "Baselines", baselineFileName);
        Assert.True(File.Exists(baselinePath), $"Missing baseline file: {baselinePath}");

        var expected = NormalizeXmlForSnapshot(File.ReadAllText(baselinePath));
        var actual = NormalizeXmlForSnapshot(actualXml);
        Assert.Equal(expected, actual);
    }

    public static string NormalizeXmlForSnapshot(string xml)
    {
        return NormalizeXml(xml);
    }

    public static string ReadPackageEntryXml(string packagePath, string entryName)
    {
        using var archive = ZipFile.OpenRead(packagePath);
        var entry = archive.GetEntry(entryName);
        Assert.NotNull(entry);

        using var stream = entry!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public static void ReplacePackageEntryText(string packagePath, string entryName, string content)
    {
        using var archive = ZipFile.Open(packagePath, ZipArchiveMode.Update);
        var existing = archive.GetEntry(entryName);
        Assert.NotNull(existing);

        existing!.Delete();
        var replacement = archive.CreateEntry(entryName);
        using var stream = replacement.Open();
        using var writer = new StreamWriter(stream);
        writer.Write(content);
    }

    public static void UpdatePackageEntryXml(string packagePath, string entryName, Action<XDocument> update)
    {
        using var archive = ZipFile.Open(packagePath, ZipArchiveMode.Update);
        var existing = archive.GetEntry(entryName);
        Assert.NotNull(existing);

        XDocument document;
        using (var stream = existing!.Open())
        {
            document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        }

        update(document);

        existing.Delete();
        var replacement = archive.CreateEntry(entryName);
        using var output = replacement.Open();
        document.Save(output, SaveOptions.DisableFormatting);
    }

    public static string GetTestsProjectRoot()
    {
        var current = new DirectoryInfo(AppContext.BaseDirectory);
        while (current is not null)
        {
            if (File.Exists(Path.Combine(current.FullName, "SIUTeam.PPT.Tests.csproj")))
            {
                return current.FullName;
            }

            current = current.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate the SIUTeam.PPT.Tests project root.");
    }

    private static string NormalizeXml(string xml)
    {
        var document = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
        var normalized = document.ToString(SaveOptions.DisableFormatting);
        normalized = RelationshipIdRegex().Replace(normalized, "rId#");
        normalized = GuidRegex().Replace(normalized, "{GUID#}");
        normalized = ChartAxisIdRegex().Replace(normalized, "$1AXIS#$2");
        return normalized;
    }

    [GeneratedRegex("rId\\d+|R[0-9A-Fa-f]+")]
    private static partial Regex RelationshipIdRegex();

    [GeneratedRegex("(<c:(?:axId|crossAx) val=\")\\d+(\"\\s*/?>)")]
    private static partial Regex ChartAxisIdRegex();

    [GeneratedRegex(@"\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}")]
    private static partial Regex GuidRegex();
}