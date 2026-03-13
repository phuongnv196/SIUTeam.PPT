namespace SIUTeam.PPT;

public readonly record struct PptxColor(byte R, byte G, byte B)
{
    public string ToHex() => $"{R:X2}{G:X2}{B:X2}";

    public static PptxColor White => new(255, 255, 255);
    public static PptxColor Black => new(0, 0, 0);
    public static PptxColor Red => new(255, 0, 0);
    public static PptxColor Green => new(0, 255, 0);
    public static PptxColor Blue => new(0, 0, 255);
}

public readonly record struct PptxRect(long X, long Y, long Width, long Height)
{
    public static PptxRect FromPixels(int x, int y, int width, int height)
    {
        const long emuPerPixel = 9525L;
        return new PptxRect(x * emuPerPixel, y * emuPerPixel, width * emuPerPixel, height * emuPerPixel);
    }
}

public readonly record struct PptxPoint(long X, long Y)
{
    public static PptxPoint FromPixels(int x, int y)
    {
        const long emuPerPixel = 9525L;
        return new PptxPoint(x * emuPerPixel, y * emuPerPixel);
    }
}

public enum PptxTransitionType
{
    None,
    Fade,
    Push,
    Wipe
}