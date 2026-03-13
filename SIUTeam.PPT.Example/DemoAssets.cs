namespace SIUTeam.PPT.Example;

internal static class DemoAssets
{
    public static byte[] LoadTestImageBytes()
    {
        var imagePath = Path.Combine(AppContext.BaseDirectory, "test.png");
        if (!File.Exists(imagePath))
        {
            throw new FileNotFoundException("Expected test image was not found.", imagePath);
        }

        return File.ReadAllBytes(imagePath);
    }
}