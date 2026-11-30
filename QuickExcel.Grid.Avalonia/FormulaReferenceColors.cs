using Avalonia.Media;

namespace QuickExcel.Grid.Avalonia;

public static class FormulaReferenceColors
{
    private static readonly Color[] Palette =
    [
        Color.FromRgb(0x32, 0x6A, 0xC7), Color.FromRgb(0xC0, 0x35, 0x3E),
        Color.FromRgb(0x81, 0x57, 0xB7), Color.FromRgb(0x21, 0x73, 0x46),
        Color.FromRgb(0xA9, 0x5A, 0x0A), Color.FromRgb(0x00, 0x78, 0x80),
        Color.FromRgb(0xAC, 0x39, 0x7D), Color.FromRgb(0x67, 0x68, 0x1B)
    ];

    public static Color At(int colorIndex)
    {
        if (colorIndex < Palette.Length) return Palette[colorIndex];
        // Spread additional references around the hue circle as the formula grows.
        var extra = colorIndex - Palette.Length;
        return new HslColor(1, (extra * 137.507764 + 18) % 360, 0.67, 0.37 + extra / 180 % 3 * 0.05).ToRgb();
    }
}
