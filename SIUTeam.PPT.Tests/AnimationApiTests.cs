using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using SIUTeam.PPT;
using Xunit;
using IOPath = System.IO.Path;

namespace SIUTeam.PPT.Tests;

public class AnimationApiTests
{
    [Fact]
    public void AddAnimationSupportsRepeatRewindAutoReverseAndTextIterate()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"anim-advanced-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide()
                    .AddTextBox(PptxRect.FromPixels(40, 40, 300, 80), "Animated")
                    .AddTextBox(PptxRect.FromPixels(40, 140, 300, 80), "Trigger");

                slide.AddAnimation("TextBox 2", PptxAnimationEffect.Fade, opt =>
                {
                    opt.TriggerType = PptxAnimationTriggerType.OnDoubleClickShape;
                    opt.TriggerShapeName = "TextBox 3";
                    opt.DurationMs = 900;
                    opt.DelayMs = 120;
                    opt.RepeatCount = 3;
                    opt.AutoReverse = true;
                    opt.RewindWhenDone = true;
                    opt.SmoothStartPercent = 20000;
                    opt.SmoothEndPercent = 30000;
                    opt.TextAnimation = PptxTextAnimationMode.ByWord;
                    opt.TextParagraphDelayMs = 140;
                    opt.TextReverseOrder = true;
                });

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var ctn = slidePart.Slide!.Descendants<CommonTimeNode>()
                .First(x => x.GroupId?.Value is not null && x.PresetId?.Value is not null);

            Assert.Equal("3", ctn.RepeatCount!.Value);
            Assert.True(ctn.AutoReverse!.Value);
            Assert.Equal(TimeNodeFillValues.Remove, ctn.Fill!.Value);
            Assert.Equal(20000, ctn.Acceleration!.Value);
            Assert.Equal(30000, ctn.Deceleration!.Value);
            Assert.Equal(IterateValues.Word, ctn.Iterate!.Type!.Value);
            Assert.True(ctn.Iterate.Backwards!.Value);

            var startCondition = ctn.StartConditionList!.Elements<Condition>().First();
            Assert.Equal(TriggerEventValues.OnDoubleClick, startCondition.Event!.Value);
            Assert.NotNull(startCondition.TargetElement?.GetFirstChild<ShapeTarget>());

            var validator = new OpenXmlValidator();
            AssertNoValidationErrors(validator.Validate(document));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Fact]
    public void RemoveUpdateAndReorderAnimationWorks()
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"anim-edit-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide().AddTextBox(PptxRect.FromPixels(50, 50, 300, 80), "A");

                slide.AddAnimation("TextBox 2", PptxAnimationEffect.Fade);
                slide.AddAnimation("TextBox 2", PptxAnimationEffect.Spin, opt => opt.Start = PptxAnimationStartMode.WithPrevious);
                slide.AddAnimation("TextBox 2", PptxAnimationEffect.Zoom, opt => opt.Start = PptxAnimationStartMode.AfterPrevious);

                var initial = slide.GetAnimations();
                Assert.Equal(3, initial.Count);

                Assert.True(slide.ReorderAnimation(initial[2].GroupId, 0));

                var reordered = slide.GetAnimations();
                Assert.Equal(initial[2].GroupId, reordered[0].GroupId);

                Assert.True(slide.UpdateAnimation(reordered[0].GroupId, opt =>
                {
                    opt.TriggerType = PptxAnimationTriggerType.OnNext;
                    opt.RepeatCount = 2;
                    opt.AutoReverse = true;
                }));

                var updated = slide.GetAnimations();
                Assert.Equal(3, updated.Count);

                Assert.True(slide.RemoveAnimation(updated[1].GroupId));
                Assert.Equal(2, slide.GetAnimations().Count);

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var slidePart = document.PresentationPart!.SlideParts.Single();
            var groupNodes = slidePart.Slide!.Descendants<CommonTimeNode>()
                .Where(x => x.GroupId?.Value is not null && x.PresetId?.Value is not null)
                .ToList();

            Assert.Equal(2, groupNodes.Count);
            Assert.Contains(groupNodes, x => x.StartConditionList?.Elements<Condition>().FirstOrDefault()?.Event?.Value == TriggerEventValues.OnNext);

            var validator = new OpenXmlValidator();
            AssertNoValidationErrors(validator.Validate(document));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    [Theory]
    [InlineData(PptxAnimationTriggerType.OnClickShape)]
    [InlineData(PptxAnimationTriggerType.OnMouseOverShape)]
    [InlineData(PptxAnimationTriggerType.OnMouseOutShape)]
    [InlineData(PptxAnimationTriggerType.OnPrevious)]
    public void AddAnimationSupportsExtendedTriggerTypes(PptxAnimationTriggerType triggerType)
    {
        var filePath = IOPath.Combine(IOPath.GetTempPath(), $"anim-trigger-{Guid.NewGuid():N}.pptx");

        try
        {
            using (var ppt = PptxDocument.Create(filePath))
            {
                var slide = ppt.AddSlide()
                    .AddTextBox(PptxRect.FromPixels(50, 50, 300, 80), "Target")
                    .AddTextBox(PptxRect.FromPixels(50, 150, 300, 80), "Trigger");

                slide.AddAnimation("TextBox 2", PptxAnimationEffect.Appear, opt =>
                {
                    opt.TriggerType = triggerType;
                    if (triggerType is PptxAnimationTriggerType.OnClickShape or PptxAnimationTriggerType.OnMouseOverShape or PptxAnimationTriggerType.OnMouseOutShape)
                    {
                        opt.TriggerShapeName = "TextBox 3";
                    }
                });

                ppt.Save();
            }

            using var document = PresentationDocument.Open(filePath, false);
            var ctn = document.PresentationPart!.SlideParts.Single().Slide!
                .Descendants<CommonTimeNode>()
                .First(x => x.GroupId?.Value is not null && x.PresetId?.Value is not null);

            var condition = ctn.StartConditionList!.Elements<Condition>().First();
            var expected = triggerType switch
            {
                PptxAnimationTriggerType.OnClickShape => TriggerEventValues.OnClick,
                PptxAnimationTriggerType.OnMouseOverShape => TriggerEventValues.OnMouseOver,
                PptxAnimationTriggerType.OnMouseOutShape => TriggerEventValues.OnMouseOut,
                _ => TriggerEventValues.OnPrevious
            };

            Assert.Equal(expected, condition.Event!.Value);

            var validator = new OpenXmlValidator();
            AssertNoValidationErrors(validator.Validate(document));
        }
        finally
        {
            if (File.Exists(filePath)) File.Delete(filePath);
        }
    }

    private static void AssertNoValidationErrors(IEnumerable<ValidationErrorInfo> errors)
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
}
