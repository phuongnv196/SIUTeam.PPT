using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace SIUTeam.PPT.Benchmarks;

internal static class BenchmarkMetricsRunner
{
    internal static int Run(string outputJsonPath, string? outputMarkdownPath)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(outputJsonPath)!);
        if (!string.IsNullOrWhiteSpace(outputMarkdownPath))
        {
            Directory.CreateDirectory(Path.GetDirectoryName(outputMarkdownPath!)!);
        }

        var report = CollectReport();
        var json = JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(outputJsonPath, json);

        if (!string.IsNullOrWhiteSpace(outputMarkdownPath))
        {
            File.WriteAllText(outputMarkdownPath!, BuildMarkdown(report));
        }

        Console.WriteLine($"Metrics JSON: {outputJsonPath}");
        if (!string.IsNullOrWhiteSpace(outputMarkdownPath))
        {
            Console.WriteLine($"Metrics Markdown: {outputMarkdownPath}");
        }

        return 0;
    }

    private static BenchmarkMetricsReport CollectReport()
    {
        var benchmarks = new DeckBuildBenchmarks();
        benchmarks.GlobalSetup();

        try
        {
            var scenarios = new[]
            {
                Measure("SmartArt_Process100Nodes", benchmarks.SmartArt_Process100Nodes),
                Measure("SmartArt_Hierarchy50Nodes", benchmarks.SmartArt_Hierarchy50Nodes),
                Measure("NativeSmartArt_Process100Nodes", benchmarks.NativeSmartArt_Process100Nodes),
                Measure("NativeSmartArt_Hierarchy50Nodes", benchmarks.NativeSmartArt_Hierarchy50Nodes),
                Measure("MediumDeck_Create50Slides", benchmarks.MediumDeck_Create50Slides),
                Measure("LargeDeck_Create200Slides", benchmarks.LargeDeck_Create200Slides),
                Measure("ChartHeavy_Create12Charts", benchmarks.ChartHeavy_Create12Charts),
                Measure("ImageHeavy_Create40Images", benchmarks.ImageHeavy_Create40Images),
                Measure("EditExisting_OpenAndAppend", () => benchmarks.EditExisting_OpenAndAppend()),
            };

            return new BenchmarkMetricsReport(
                GeneratedAtUtc: DateTime.UtcNow,
                MachineName: Environment.MachineName,
                Runtime: System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
                Scenarios: scenarios);
        }
        finally
        {
            benchmarks.GlobalCleanup();
        }
    }

    private static ScenarioMetric Measure(string name, Func<long> action)
    {
        const int warmups = 1;
        const int iterations = 6;

        for (var i = 0; i < warmups; i++)
        {
            action();
        }

        var elapsed = new List<double>(iterations);
        var allocated = new List<long>(iterations);
        var outputs = new List<long>(iterations);

        for (var i = 0; i < iterations; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            var beforeAllocated = GC.GetTotalAllocatedBytes(true);
            var sw = Stopwatch.StartNew();
            var result = action();
            sw.Stop();
            var afterAllocated = GC.GetTotalAllocatedBytes(true);

            elapsed.Add(sw.Elapsed.TotalMilliseconds);
            allocated.Add(afterAllocated - beforeAllocated);
            outputs.Add(result);
        }

        return new ScenarioMetric(
            Name: name,
            MedianMilliseconds: Median(elapsed),
            MeanMilliseconds: elapsed.Average(),
            MedianAllocatedBytes: Median(allocated.Select(x => (double)x).ToList()),
            MeanAllocatedBytes: allocated.Average(),
            MedianOutputBytes: Median(outputs.Select(x => (double)x).ToList()),
            MeanOutputBytes: outputs.Average());
    }

    private static double Median(IReadOnlyList<double> values)
    {
        var ordered = values.OrderBy(x => x).ToArray();
        var mid = ordered.Length / 2;
        return ordered.Length % 2 == 0
            ? (ordered[mid - 1] + ordered[mid]) / 2.0
            : ordered[mid];
    }

    private static string BuildMarkdown(BenchmarkMetricsReport report)
    {
        var sb = new StringBuilder();
        sb.AppendLine("# SIUTeam.PPT Phase 4 Native SmartArt Metrics");
        sb.AppendLine();
        sb.AppendLine($"- GeneratedAtUtc: {report.GeneratedAtUtc:O}");
        sb.AppendLine($"- Machine: {report.MachineName}");
        sb.AppendLine($"- Runtime: {report.Runtime}");
        sb.AppendLine();
        sb.AppendLine("| Scenario | Median ms | Mean ms | Median alloc bytes | Mean alloc bytes | Median output bytes |");
        sb.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: |");

        foreach (var scenario in report.Scenarios)
        {
            sb.AppendLine($"| {scenario.Name} | {scenario.MedianMilliseconds:F2} | {scenario.MeanMilliseconds:F2} | {scenario.MedianAllocatedBytes:F0} | {scenario.MeanAllocatedBytes:F0} | {scenario.MedianOutputBytes:F0} |");
        }

        return sb.ToString();
    }
}

internal sealed record BenchmarkMetricsReport(
    DateTime GeneratedAtUtc,
    string MachineName,
    string Runtime,
    IReadOnlyList<ScenarioMetric> Scenarios);

internal sealed record ScenarioMetric(
    string Name,
    double MedianMilliseconds,
    double MeanMilliseconds,
    double MedianAllocatedBytes,
    double MeanAllocatedBytes,
    double MedianOutputBytes,
    double MeanOutputBytes);
