using SIUTeam.PPT;
using Xunit;

namespace SIUTeam.PPT.Tests;

[Collection(TestCollections.GlobalStateSerialCollection)]
public class InputPolicyTests
{
    [Fact]
    public void AddImageRejectsPayloadOverConfiguredLimit()
    {
        var originalPolicy = PptxRuntimeOptions.InputPolicy;
        var filePath = OpenXmlTestHelper.CreateTempPath("policy-image-limit");

        try
        {
            PptxRuntimeOptions.ConfigureInputPolicy(originalPolicy with { MaxImageBytes = 2 });

            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();

            var exception = Assert.Throws<PptxOperationException>(() =>
                slide.AddImage(PptxRect.FromPixels(20, 20, 40, 40), new byte[] { 1, 2, 3 }, ".png"));

            Assert.Equal("AddImage", exception.Operation);
            Assert.Equal("IMAGE_PAYLOAD_TOO_LARGE", exception.DetailCode);
        }
        finally
        {
            PptxRuntimeOptions.ConfigureInputPolicy(originalPolicy);
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void AddImageRejectsDisallowedExtension()
    {
        var originalPolicy = PptxRuntimeOptions.InputPolicy;
        var filePath = OpenXmlTestHelper.CreateTempPath("policy-extension");

        try
        {
            PptxRuntimeOptions.ConfigureInputPolicy(originalPolicy with
            {
                AllowedImageExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".png" }
            });

            using var ppt = PptxDocument.Create(filePath);
            var slide = ppt.AddSlide();

            var exception = Assert.Throws<PptxOperationException>(() =>
                slide.AddImage(PptxRect.FromPixels(20, 20, 40, 40), new byte[] { 1, 2, 3 }, ".jpg"));

            Assert.Equal("AddImage", exception.Operation);
            Assert.Equal("IMAGE_EXTENSION_NOT_ALLOWED", exception.DetailCode);
        }
        finally
        {
            PptxRuntimeOptions.ConfigureInputPolicy(originalPolicy);
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void CreateFromTemplateRejectsOversizedTemplate()
    {
        var originalPolicy = PptxRuntimeOptions.InputPolicy;
        var templatePath = OpenXmlTestHelper.CreateTempPath("policy-template-source");
        var outputPath = OpenXmlTestHelper.CreateTempPath("policy-template-output");

        try
        {
            using (var template = PptxDocument.Create(templatePath))
            {
                template.AddSlide().AddTextBox(PptxRect.FromPixels(30, 30, 120, 40), "seed");
                template.Save();
            }

            var templateLength = new FileInfo(templatePath).Length;
            Assert.True(templateLength > 0);

            PptxRuntimeOptions.ConfigureInputPolicy(originalPolicy with { MaxTemplateBytes = templateLength - 1 });

            var exception = Assert.Throws<PptxOperationException>(() =>
                PptxDocument.CreateFromTemplate(templatePath, outputPath));

            Assert.Equal("CreateFromTemplate", exception.Operation);
            Assert.Equal("TEMPLATE_TOO_LARGE", exception.DetailCode);
        }
        finally
        {
            PptxRuntimeOptions.ConfigureInputPolicy(originalPolicy);
            if (File.Exists(templatePath))
            {
                File.Delete(templatePath);
            }

            if (File.Exists(outputPath))
            {
                File.Delete(outputPath);
            }
        }
    }
}
