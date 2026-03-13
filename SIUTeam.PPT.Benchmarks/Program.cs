using BenchmarkDotNet.Running;
using SIUTeam.PPT.Benchmarks;

if (args.Length >= 2 && string.Equals(args[0], "--metrics-json", StringComparison.OrdinalIgnoreCase))
{
	var jsonPath = args[1];
	string? markdownPath = null;

	for (var i = 2; i < args.Length - 1; i++)
	{
		if (string.Equals(args[i], "--metrics-markdown", StringComparison.OrdinalIgnoreCase))
		{
			markdownPath = args[i + 1];
			break;
		}
	}

	return BenchmarkMetricsRunner.Run(jsonPath, markdownPath);
}

BenchmarkRunner.Run<DeckBuildBenchmarks>();
return 0;
