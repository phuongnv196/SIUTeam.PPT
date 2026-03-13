using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace SIUTeam.PPT.Example;

internal static class PresentationValidationReporter
{
    public static void PrintSummary(string outputPath)
    {
        using var generated = PresentationDocument.Open(outputPath, false);
        var validator = new OpenXmlValidator();
        var errors = validator.Validate(generated).Take(10).ToList();

        Console.WriteLine($"Generated: {outputPath}");
        Console.WriteLine($"Validation errors: {errors.Count}");

        foreach (var error in errors)
        {
            Console.WriteLine($"- {error.Description}");
            Console.WriteLine($"  Part: {error.Part?.Uri}");
            Console.WriteLine($"  Path: {error.Path?.XPath}");
        }
    }
}