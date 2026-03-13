using System.Text;
using System.Text.Json;

namespace SIUTeam.PPT.Tests.Interop;

internal static class InteropReportWriter
{
    public static (string MarkdownPath, string JsonPath) WriteReleaseArtifacts(string testsProjectRoot, IReadOnlyList<InteropScenarioResult> results)
    {
        var outputDirectory = Path.Combine(testsProjectRoot, "Artifacts", "Interop", "Latest");
        return WriteArtifacts(outputDirectory, results);
    }

    public static (string MarkdownPath, string JsonPath) WriteArtifacts(string outputDirectory, IReadOnlyList<InteropScenarioResult> results)
    {
        Directory.CreateDirectory(outputDirectory);

        var markdownPath = Path.Combine(outputDirectory, "interop-report.md");
        var jsonPath = Path.Combine(outputDirectory, "interop-report.json");

        File.WriteAllText(markdownPath, BuildMarkdown(results));

        var json = JsonSerializer.Serialize(
            results,
            new JsonSerializerOptions
            {
                WriteIndented = true,
            });
        File.WriteAllText(jsonPath, json);

        return (markdownPath, jsonPath);
    }

    private static string BuildMarkdown(IReadOnlyList<InteropScenarioResult> results)
    {
        var sb = new StringBuilder();
        sb.AppendLine("# Interop Matrix Report");
        sb.AppendLine();
        sb.AppendLine($"Generated: {DateTime.UtcNow:O}");
        sb.AppendLine();

        var grouped = results
            .OrderBy(x => x.Environment)
            .ThenBy(x => x.ScenarioName)
            .GroupBy(x => x.Environment);

        foreach (var envGroup in grouped)
        {
            sb.AppendLine($"## {envGroup.Key}");
            sb.AppendLine();
            sb.AppendLine("| Scenario | Status | Notes |");
            sb.AppendLine("|---|---|---|");

            foreach (var item in envGroup)
            {
                var status = item.Passed ? "PASS" : "FAIL";
                sb.AppendLine($"| {item.ScenarioName} | {status} | {item.Notes ?? string.Empty} |");
            }

            var total = envGroup.Count();
            var passed = envGroup.Count(x => x.Passed);
            var rate = total == 0 ? 0 : (passed * 100.0 / total);

            sb.AppendLine();
            sb.AppendLine($"Pass rate: {passed}/{total} ({rate:0.##}%)");
            sb.AppendLine();
        }

        return sb.ToString();
    }
}
