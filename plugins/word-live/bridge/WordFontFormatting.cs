namespace WordLiveBridge;

internal sealed partial class WordController
{
    private static void ApplyFontFamily(object fontObject, string fontName)
    {
        dynamic font = fontObject;
        font.Name = fontName;
        font.NameAscii = fontName;
        font.NameOther = fontName;
    }
}
