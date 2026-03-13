using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT.Tests;

public class ShapeApiTests
{
    [Fact]
    public void AddShapeSupportsActionButtonsAndEquationShapes()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"shape-families-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide();
                slide.AddShape(PptxRect.FromPixels(40, 40, 120, 80), PptxShapeType.ActionButtonHome, text: "Home");
                slide.AddShape(PptxRect.FromPixels(180, 40, 120, 80), PptxShapeType.ActionButtonHelp, text: "Help");
                slide.AddShape(PptxRect.FromPixels(320, 40, 120, 80), PptxShapeType.MathPlus, text: "+");
                slide.AddShape(PptxRect.FromPixels(460, 40, 120, 80), PptxShapeType.MathNotEqual, text: "!=");
                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var shapes = document.PresentationPart!.SlideParts.Single().Slide!
                .Descendants<P.Shape>()
                .Where(x => x.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value?.Contains(' ') == true)
                .ToList();

            Assert.True(shapes.Count >= 4);

            var presets = shapes
                .Select(x => x.ShapeProperties?.GetFirstChild<PresetGeometry>()?.Preset?.Value)
                .Where(x => x.HasValue)
                .Select(x => x!.Value)
                .ToList();

            Assert.Contains(ShapeTypeValues.ActionButtonHome, presets);
            Assert.Contains(ShapeTypeValues.ActionButtonHelp, presets);
            Assert.Contains(ShapeTypeValues.MathPlus, presets);
            Assert.Contains(ShapeTypeValues.MathNotEqual, presets);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void AddLineAndConnectorApplyDashJoinAndArrowHeads()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"line-connector-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var lineOptions = new PptxLineOptions
                {
                    Color = new PptxColor(220, 40, 40),
                    WidthEmu = 38100,
                    DashStyle = PptxLineDashStyle.DashDot,
                    JoinStyle = PptxLineJoinStyle.Round,
                    StartArrow = new PptxLineEndStyle(PptxArrowheadStyle.Oval, PptxArrowheadLength.Short, PptxArrowheadWidth.Narrow),
                    EndArrow = new PptxLineEndStyle(PptxArrowheadStyle.Triangle, PptxArrowheadLength.Long, PptxArrowheadWidth.Wide)
                };

                var connectorOptions = new PptxLineOptions
                {
                    Color = new PptxColor(40, 90, 200),
                    DashStyle = PptxLineDashStyle.SystemDashDot,
                    JoinStyle = PptxLineJoinStyle.Bevel,
                    EndArrow = new PptxLineEndStyle(PptxArrowheadStyle.Stealth, PptxArrowheadLength.Medium, PptxArrowheadWidth.Medium)
                };

                ppt.AddSlide()
                    .AddLine(PptxPoint.FromPixels(50, 120), PptxPoint.FromPixels(450, 120), lineOptions)
                    .AddConnector(PptxRect.FromPixels(50, 180, 420, 120), PptxConnectorType.Curved3, connectorOptions);

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slide = document.PresentationPart!.SlideParts.Single().Slide!;
            var shapes = slide.Descendants<P.Shape>().ToList();

            var lineShape = shapes.Single(x => x.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value!.StartsWith("Line "));
            var lineOutline = lineShape.ShapeProperties!.GetFirstChild<Outline>()!;
            Assert.Equal(38100, lineOutline.Width!.Value);
            Assert.Equal(PresetLineDashValues.DashDot, lineOutline.GetFirstChild<PresetDash>()!.Val!.Value);
            Assert.NotNull(lineOutline.GetFirstChild<Round>());
            Assert.Equal(LineEndValues.Triangle, lineOutline.GetFirstChild<TailEnd>()!.Type!.Value);

            var connectorShape = shapes.Single(x => x.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value!.StartsWith("Connector "));
            var connectorPreset = connectorShape.ShapeProperties!.GetFirstChild<PresetGeometry>()!.Preset!.Value;
            Assert.Equal(ShapeTypeValues.CurvedConnector3, connectorPreset);

            var connectorOutline = connectorShape.ShapeProperties.GetFirstChild<Outline>()!;
            Assert.Equal(PresetLineDashValues.SystemDashDot, connectorOutline.GetFirstChild<PresetDash>()!.Val!.Value);
            Assert.Equal(LineEndValues.Stealth, connectorOutline.GetFirstChild<TailEnd>()!.Type!.Value);
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }
}
