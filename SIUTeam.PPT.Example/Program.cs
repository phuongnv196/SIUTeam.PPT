using SIUTeam.PPT.Example;

var outputPath = Path.Combine(AppContext.BaseDirectory, "demo-output.pptx");
DemoDeckBuilder.Build(outputPath);
PresentationValidationReporter.PrintSummary(outputPath);
