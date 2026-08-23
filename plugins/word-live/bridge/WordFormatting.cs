using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int WdColorAutomatic = unchecked((int)0xFF000000);
    private const int WdUndefined = 9_999_999;
    private const int WdPaperA4 = 7;
    private const int WdPaperLetter = 2;
    private const int WdPaperLegal = 4;
    private const int WdOrientPortrait = 0;
    private const int WdOrientLandscape = 1;

    private static readonly Regex ChapterHeadingPattern = new(
        @"^\s*(rozdział|chapter)\s+([0-9IVXLCDM]+)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    private static readonly Regex NumberedHeadingPattern = new(
        @"^\s*(?<number>\d+(?:\.\d+)*)\.\s+\S|^\s*(?<number>\d+(?:\.\d+)+)\s+\S",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);

    internal static bool RunFormattingSelfTest()
    {
        return DetectAcademicHeadingLevel("Rozdział 1. Wprowadzenie") == 1 &&
               DetectAcademicHeadingLevel("1.1. Cel i zakres pracy") == 2 &&
               DetectAcademicHeadingLevel("2.3 Metody badawcze") == 2 &&
               DetectAcademicHeadingLevel("2024 rok przyniósł zmiany.") == 0 &&
               BuiltInStyleId("heading9") == -10 &&
               Math.Abs(CmToPoints(2.54) - 72f) < 0.01f;
    }

    private static object GetFormatting(dynamic document, JsonElement args)
    {
        object? rangeObject = null;
        object? selectionObject = null;
        object? fontObject = null;
        object? paragraphFormatObject = null;
        object? sectionsObject = null;
        object? sectionObject = null;
        object? pageSetupObject = null;

        try
        {
            string scope;
            int? startParagraph;
            int? endParagraph;
            rangeObject = GetFormattingRange(
                (object)document,
                args,
                out selectionObject,
                out scope,
                out startParagraph,
                out endParagraph);
            dynamic range = rangeObject;
            fontObject = range.Font;
            paragraphFormatObject = range.ParagraphFormat;
            dynamic font = fontObject;
            dynamic paragraphFormat = paragraphFormatObject;

            sectionsObject = document.Sections;
            dynamic sections = sectionsObject;
            sectionObject = sections.Item(1);
            dynamic section = sectionObject;
            pageSetupObject = section.PageSetup;
            dynamic pageSetup = pageSetupObject;

            var fontSize = SafeFormattingNumber(font.Size, 1, 200);
            var fontColor = WordColorToHex(SafeFormattingInteger(font.Color));
            var lineSpacingRule = LineSpacingName(SafeFormattingInteger(paragraphFormat.LineSpacingRule));
            var alignment = AlignmentName(SafeFormattingInteger(paragraphFormat.Alignment));

            return new
            {
                document = (string)document.Name,
                scope,
                startParagraph,
                endParagraph,
                paragraphs = (int)range.Paragraphs.Count,
                font = new
                {
                    name = SafeFormattingString(font.Name),
                    size = fontSize,
                    color = fontColor,
                    bold = TriStateBoolean(SafeFormattingInteger(font.Bold)),
                    italic = TriStateBoolean(SafeFormattingInteger(font.Italic)),
                    underline = UnderlineName(SafeFormattingInteger(font.Underline)),
                },
                paragraph = new
                {
                    alignment,
                    lineSpacing = lineSpacingRule,
                    spaceBeforePt = SafeFormattingNumber(paragraphFormat.SpaceBefore, 0, 1584),
                    spaceAfterPt = SafeFormattingNumber(paragraphFormat.SpaceAfter, 0, 1584),
                    firstLineIndentCm = PointsToCm(SafeFormattingNumber(paragraphFormat.FirstLineIndent, -1584, 1584)),
                    leftIndentCm = PointsToCm(SafeFormattingNumber(paragraphFormat.LeftIndent, -1584, 1584)),
                    rightIndentCm = PointsToCm(SafeFormattingNumber(paragraphFormat.RightIndent, -1584, 1584)),
                },
                page = new
                {
                    paperSize = PaperSizeName(SafeFormattingInteger(pageSetup.PaperSize)),
                    orientation = OrientationName(SafeFormattingInteger(pageSetup.Orientation)),
                    topMarginCm = PointsToCm(SafeFormattingNumber(pageSetup.TopMargin, 0, 1584)),
                    bottomMarginCm = PointsToCm(SafeFormattingNumber(pageSetup.BottomMargin, 0, 1584)),
                    leftMarginCm = PointsToCm(SafeFormattingNumber(pageSetup.LeftMargin, 0, 1584)),
                    rightMarginCm = PointsToCm(SafeFormattingNumber(pageSetup.RightMargin, 0, 1584)),
                },
            };
        }
        finally
        {
            ReleaseCom(pageSetupObject);
            ReleaseCom(sectionObject);
            ReleaseCom(sectionsObject);
            ReleaseCom(paragraphFormatObject);
            ReleaseCom(fontObject);
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object ClearFormatting(dynamic document, JsonElement args)
    {
        object? rangeObject = null;
        object? selectionObject = null;
        try
        {
            string scope;
            int? startParagraph;
            int? endParagraph;
            rangeObject = GetFormattingRange(
                (object)document,
                args,
                out selectionObject,
                out scope,
                out startParagraph,
                out endParagraph);
            dynamic range = rangeObject;
            var resetToNormal = GetOptionalBoolean(args, "resetToNormal", true);
            ResetRangeFormattingCore(range, resetToNormal);
            return FinishEdit(document, args, "clear_formatting", new
            {
                scope,
                startParagraph,
                endParagraph,
                resetToNormal,
            });
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object FormatText(dynamic document, JsonElement args)
    {
        object? rangeObject = null;
        object? selectionObject = null;
        object? fontObject = null;
        object? shadingObject = null;
        try
        {
            string scope;
            int? startParagraph;
            int? endParagraph;
            rangeObject = GetFormattingRange(
                (object)document,
                args,
                out selectionObject,
                out scope,
                out startParagraph,
                out endParagraph);
            dynamic range = rangeObject;
            fontObject = range.Font;
            dynamic font = fontObject;
            var changes = new List<string>();

            var fontName = GetOptionalNullableString(args, "fontName");
            if (fontName is not null)
            {
                font.Name = fontName;
                font.NameAscii = fontName;
                font.NameOther = fontName;
                changes.Add("fontName");
            }

            var fontSize = GetOptionalNullableDouble(args, "fontSize", 1, 200);
            if (fontSize.HasValue)
            {
                font.Size = (float)fontSize.Value;
                changes.Add("fontSize");
            }

            var fontColor = GetOptionalNullableString(args, "fontColor");
            if (fontColor is not null)
            {
                font.Color = ParseHexColor(fontColor, "fontColor");
                changes.Add("fontColor");
            }

            ApplyNullableFontBoolean(font, args, "bold", changes);
            ApplyNullableFontBoolean(font, args, "italic", changes);
            ApplyNullableFontBoolean(font, args, "allCaps", changes);
            ApplyNullableFontBoolean(font, args, "smallCaps", changes);
            ApplyNullableFontBoolean(font, args, "strikeThrough", changes);

            var underline = GetOptionalNullableString(args, "underline");
            if (underline is not null)
            {
                font.Underline = underline switch
                {
                    "none" => 0,
                    "single" => 1,
                    "double" => 3,
                    _ => throw new ArgumentException("underline musi mieć wartość none, single albo double."),
                };
                changes.Add("underline");
            }

            var backgroundColor = GetOptionalNullableString(args, "backgroundColor");
            if (backgroundColor is not null)
            {
                shadingObject = range.Shading;
                dynamic shading = shadingObject;
                shading.BackgroundPatternColor = string.Equals(backgroundColor, "none", StringComparison.OrdinalIgnoreCase)
                    ? WdColorAutomatic
                    : ParseHexColor(backgroundColor, "backgroundColor");
                changes.Add("backgroundColor");
            }

            if (changes.Count == 0)
            {
                throw new ArgumentException("Podaj co najmniej jedną właściwość formatowania tekstu.");
            }

            return FinishEdit(document, args, "format_text", new
            {
                scope,
                startParagraph,
                endParagraph,
                changes,
            });
        }
        finally
        {
            ReleaseCom(shadingObject);
            ReleaseCom(fontObject);
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object FormatParagraphs(dynamic document, JsonElement args)
    {
        object? rangeObject = null;
        object? selectionObject = null;
        object? paragraphFormatObject = null;
        try
        {
            string scope;
            int? startParagraph;
            int? endParagraph;
            rangeObject = GetFormattingRange(
                (object)document,
                args,
                out selectionObject,
                out scope,
                out startParagraph,
                out endParagraph);
            dynamic range = rangeObject;
            paragraphFormatObject = range.ParagraphFormat;
            dynamic paragraphFormat = paragraphFormatObject;
            var changes = ApplyParagraphProperties(paragraphFormat, args);
            if (changes.Count == 0)
            {
                throw new ArgumentException("Podaj co najmniej jedną właściwość formatowania akapitu.");
            }

            return FinishEdit(document, args, "format_paragraphs", new
            {
                scope,
                startParagraph,
                endParagraph,
                changes,
            });
        }
        finally
        {
            ReleaseCom(paragraphFormatObject);
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object ApplyStyle(dynamic document, JsonElement args)
    {
        object? rangeObject = null;
        object? selectionObject = null;
        try
        {
            string scope;
            int? startParagraph;
            int? endParagraph;
            rangeObject = GetFormattingRange(
                (object)document,
                args,
                out selectionObject,
                out scope,
                out startParagraph,
                out endParagraph);
            dynamic range = rangeObject;
            var style = GetRequiredString(args, "style").Trim().ToLowerInvariant();
            range.Style = BuiltInStyleId(style);

            var clearDirectFormatting = GetOptionalBoolean(args, "clearDirectFormatting", true);
            if (clearDirectFormatting)
            {
                ResetDirectFormattingCore(range);
            }

            return FinishEdit(document, args, "apply_style", new
            {
                scope,
                startParagraph,
                endParagraph,
                style,
                clearDirectFormatting,
            });
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object SetPageLayout(dynamic document, JsonElement args)
    {
        var paperSize = GetOptionalNullableString(args, "paperSize");
        var orientation = GetOptionalNullableString(args, "orientation");
        var topMarginCm = GetOptionalNullableDouble(args, "topMarginCm", 0, 20);
        var bottomMarginCm = GetOptionalNullableDouble(args, "bottomMarginCm", 0, 20);
        var leftMarginCm = GetOptionalNullableDouble(args, "leftMarginCm", 0, 20);
        var rightMarginCm = GetOptionalNullableDouble(args, "rightMarginCm", 0, 20);
        var gutterCm = GetOptionalNullableDouble(args, "gutterCm", 0, 10);
        var headerDistanceCm = GetOptionalNullableDouble(args, "headerDistanceCm", 0, 10);
        var footerDistanceCm = GetOptionalNullableDouble(args, "footerDistanceCm", 0, 10);
        var differentFirstPage = GetOptionalNullableBoolean(args, "differentFirstPage");
        var mirrorMargins = GetOptionalNullableBoolean(args, "mirrorMargins");

        int sections;
        var changes = ApplyPageLayoutCore(
            (object)document,
            paperSize,
            orientation,
            topMarginCm,
            bottomMarginCm,
            leftMarginCm,
            rightMarginCm,
            gutterCm,
            headerDistanceCm,
            footerDistanceCm,
            differentFirstPage,
            mirrorMargins,
            out sections);
        if (changes.Count == 0)
        {
            throw new ArgumentException("Podaj co najmniej jedną właściwość układu strony.");
        }

        return FinishEdit(document, args, "set_page_layout", new { sections, changes });
    }

    private static object ApplyAcademicFormat(dynamic document, JsonElement args)
    {
        var bodyFontName = GetOptionalNullableString(args, "bodyFontName") ?? "Times New Roman";
        var bodyFontSize = GetOptionalNullableDouble(args, "bodyFontSize", 8, 24) ?? 12;
        var chapterHeadingSize = GetOptionalNullableDouble(args, "chapterHeadingSize", 8, 36) ?? 14;
        var sectionHeadingSize = GetOptionalNullableDouble(args, "sectionHeadingSize", 8, 36) ?? 12;
        var firstLineIndentCm = GetOptionalNullableDouble(args, "firstLineIndentCm", 0, 5) ?? 1.25;
        var lineSpacing = GetOptionalString(args, "lineSpacing", "1.5");
        var topMarginCm = GetOptionalNullableDouble(args, "topMarginCm", 0, 10) ?? 2.5;
        var bottomMarginCm = GetOptionalNullableDouble(args, "bottomMarginCm", 0, 10) ?? 2.5;
        var leftMarginCm = GetOptionalNullableDouble(args, "leftMarginCm", 0, 10) ?? 3.5;
        var rightMarginCm = GetOptionalNullableDouble(args, "rightMarginCm", 0, 10) ?? 2.5;
        var headingDetection = GetOptionalBoolean(args, "headingDetection", true);
        var chapterPageBreak = GetOptionalBoolean(args, "chapterPageBreak", true);
        var chapterAlignment = GetOptionalString(args, "chapterAlignment", "left");
        var clearDirectFormatting = GetOptionalBoolean(args, "clearDirectFormatting", true);

        object? contentObject = null;
        object? fontObject = null;
        object? shadingObject = null;
        object? paragraphFormatObject = null;
        object? paragraphsObject = null;
        var headingCount = 0;

        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            if (clearDirectFormatting)
            {
                ResetRangeFormattingCore(content, resetToNormal: true);
            }

            fontObject = content.Font;
            dynamic font = fontObject;
            font.Name = bodyFontName;
            font.NameAscii = bodyFontName;
            font.NameOther = bodyFontName;
            font.Size = (float)bodyFontSize;
            font.Color = PythonSyntax.Rgb(0, 0, 0);
            font.Bold = 0;
            font.Italic = 0;
            font.Underline = 0;

            shadingObject = content.Shading;
            ((dynamic)shadingObject).BackgroundPatternColor = WdColorAutomatic;

            paragraphFormatObject = content.ParagraphFormat;
            dynamic paragraphFormat = paragraphFormatObject;
            paragraphFormat.Alignment = 3;
            ApplyLineSpacing(paragraphFormat, lineSpacing);
            paragraphFormat.FirstLineIndent = CmToPoints(firstLineIndentCm);
            paragraphFormat.LeftIndent = 0f;
            paragraphFormat.RightIndent = 0f;
            paragraphFormat.SpaceBefore = 0f;
            paragraphFormat.SpaceAfter = 0f;
            paragraphFormat.KeepWithNext = 0;
            paragraphFormat.KeepTogether = 0;
            paragraphFormat.PageBreakBefore = 0;
            paragraphFormat.WidowControl = -1;

            if (headingDetection)
            {
                paragraphsObject = document.Paragraphs;
                dynamic paragraphs = paragraphsObject;
                var paragraphCount = (int)paragraphs.Count;
                for (var index = 1; index <= paragraphCount; index++)
                {
                    object? paragraphObject = null;
                    object? paragraphRangeObject = null;
                    object? headingFontObject = null;
                    object? headingFormatObject = null;
                    try
                    {
                        paragraphObject = paragraphs.Item(index);
                        dynamic paragraph = paragraphObject;
                        paragraphRangeObject = paragraph.Range;
                        dynamic paragraphRange = paragraphRangeObject;
                        var text = StripFinalParagraph((string)paragraphRange.Text).Trim();
                        var level = DetectAcademicHeadingLevel(text);
                        if (level == 0)
                        {
                            if (text.Length == 0)
                            {
                                headingFormatObject = paragraphRange.ParagraphFormat;
                                ((dynamic)headingFormatObject).FirstLineIndent = 0f;
                            }
                            continue;
                        }

                        headingCount++;
                        level = Math.Min(level, 9);
                        paragraphRange.Style = -(level + 1);
                        headingFontObject = paragraphRange.Font;
                        dynamic headingFont = headingFontObject;
                        headingFont.Name = bodyFontName;
                        headingFont.NameAscii = bodyFontName;
                        headingFont.NameOther = bodyFontName;
                        headingFont.Size = (float)(level == 1 ? chapterHeadingSize : sectionHeadingSize);
                        headingFont.Color = PythonSyntax.Rgb(0, 0, 0);
                        headingFont.Bold = -1;
                        headingFont.Italic = 0;
                        headingFont.Underline = 0;

                        headingFormatObject = paragraphRange.ParagraphFormat;
                        dynamic headingFormat = headingFormatObject;
                        headingFormat.Alignment = level == 1 ? AlignmentId(chapterAlignment) : 0;
                        headingFormat.FirstLineIndent = 0f;
                        headingFormat.LeftIndent = 0f;
                        headingFormat.RightIndent = 0f;
                        headingFormat.SpaceBefore = level == 1 ? 18f : 12f;
                        headingFormat.SpaceAfter = level == 1 ? 12f : 6f;
                        headingFormat.KeepWithNext = -1;
                        headingFormat.KeepTogether = -1;
                        headingFormat.PageBreakBefore = level == 1 && chapterPageBreak ? -1 : 0;
                    }
                    finally
                    {
                        ReleaseCom(headingFormatObject);
                        ReleaseCom(headingFontObject);
                        ReleaseCom(paragraphRangeObject);
                        ReleaseCom(paragraphObject);
                    }
                }
            }
        }
        finally
        {
            ReleaseCom(paragraphsObject);
            ReleaseCom(paragraphFormatObject);
            ReleaseCom(shadingObject);
            ReleaseCom(fontObject);
            ReleaseCom(contentObject);
        }

        int sections;
        var pageChanges = ApplyPageLayoutCore(
            (object)document,
            "a4",
            "portrait",
            topMarginCm,
            bottomMarginCm,
            leftMarginCm,
            rightMarginCm,
            0,
            1.25,
            1.25,
            false,
            false,
            out sections);

        return FinishEdit(document, args, "apply_academic_format", new
        {
            profile = "polish-thesis",
            bodyFontName,
            bodyFontSize,
            lineSpacing,
            firstLineIndentCm,
            marginsCm = new { top = topMarginCm, bottom = bottomMarginCm, left = leftMarginCm, right = rightMarginCm },
            headingDetection,
            headingsFormatted = headingCount,
            chapterPageBreak,
            chapterAlignment,
            clearDirectFormatting,
            sections,
            pageChanges,
        });
    }

    private static object GetFormattingRange(
        dynamic document,
        JsonElement args,
        out object? selectionObject,
        out string scope,
        out int? startParagraph,
        out int? endParagraph)
    {
        selectionObject = null;
        startParagraph = null;
        endParagraph = null;
        scope = GetOptionalString(args, "scope", "document").Trim().ToLowerInvariant();

        if (scope == "document")
        {
            return (object)document.Content;
        }

        if (scope == "selection")
        {
            selectionObject = GetDocumentSelection(document);
            return (object)((dynamic)selectionObject).Range;
        }

        if (scope != "paragraphs")
        {
            throw new ArgumentException("scope musi mieć wartość document, selection albo paragraphs.");
        }

        object? paragraphsObject = null;
        object? firstParagraphObject = null;
        object? lastParagraphObject = null;
        object? firstRangeObject = null;
        object? lastRangeObject = null;
        try
        {
            paragraphsObject = document.Paragraphs;
            dynamic paragraphs = paragraphsObject;
            var count = (int)paragraphs.Count;
            if (count == 0)
            {
                throw new InvalidOperationException("Dokument nie zawiera akapitów.");
            }

            startParagraph = GetOptionalNullableInteger(args, "startParagraph", 1, count) ?? 1;
            endParagraph = GetOptionalNullableInteger(args, "endParagraph", 1, count) ?? startParagraph;
            if (endParagraph < startParagraph)
            {
                throw new ArgumentException("endParagraph nie może być mniejszy niż startParagraph.");
            }

            firstParagraphObject = paragraphs.Item(startParagraph.Value);
            lastParagraphObject = paragraphs.Item(endParagraph.Value);
            firstRangeObject = ((dynamic)firstParagraphObject).Range;
            lastRangeObject = ((dynamic)lastParagraphObject).Range;
            var start = (int)((dynamic)firstRangeObject).Start;
            var end = (int)((dynamic)lastRangeObject).End;
            return (object)document.Range(start, end);
        }
        finally
        {
            ReleaseCom(lastRangeObject);
            ReleaseCom(firstRangeObject);
            ReleaseCom(lastParagraphObject);
            ReleaseCom(firstParagraphObject);
            ReleaseCom(paragraphsObject);
        }
    }

    private static void ResetRangeFormattingCore(dynamic range, bool resetToNormal)
    {
        if (resetToNormal)
        {
            range.Style = -1;
        }
        ResetDirectFormattingCore(range);

        object? shadingObject = null;
        try
        {
            shadingObject = range.Shading;
            ((dynamic)shadingObject).BackgroundPatternColor = WdColorAutomatic;
        }
        finally
        {
            ReleaseCom(shadingObject);
        }
    }

    private static void ResetDirectFormattingCore(dynamic range)
    {
        object? fontObject = null;
        object? paragraphFormatObject = null;
        try
        {
            fontObject = range.Font;
            dynamic font = fontObject;
            font.Reset();
            font.HighlightColorIndex = 0;

            paragraphFormatObject = range.ParagraphFormat;
            ((dynamic)paragraphFormatObject).Reset();
        }
        finally
        {
            ReleaseCom(paragraphFormatObject);
            ReleaseCom(fontObject);
        }
    }

    private static void ApplyNullableFontBoolean(dynamic font, JsonElement args, string name, ICollection<string> changes)
    {
        var value = GetOptionalNullableBoolean(args, name);
        if (!value.HasValue) return;
        var wordValue = value.Value ? -1 : 0;
        switch (name)
        {
            case "bold": font.Bold = wordValue; break;
            case "italic": font.Italic = wordValue; break;
            case "allCaps": font.AllCaps = wordValue; break;
            case "smallCaps": font.SmallCaps = wordValue; break;
            case "strikeThrough": font.StrikeThrough = wordValue; break;
            default: throw new ArgumentException($"Nieznana właściwość czcionki: {name}.");
        }
        changes.Add(name);
    }

    private static List<string> ApplyParagraphProperties(dynamic paragraphFormat, JsonElement args)
    {
        var changes = new List<string>();
        var alignment = GetOptionalNullableString(args, "alignment");
        if (alignment is not null)
        {
            paragraphFormat.Alignment = AlignmentId(alignment);
            changes.Add("alignment");
        }

        var lineSpacing = GetOptionalNullableString(args, "lineSpacing");
        if (lineSpacing is not null)
        {
            ApplyLineSpacing(paragraphFormat, lineSpacing);
            changes.Add("lineSpacing");
        }

        ApplyParagraphPointValue(paragraphFormat, args, "spaceBeforePt", changes);
        ApplyParagraphPointValue(paragraphFormat, args, "spaceAfterPt", changes);
        ApplyParagraphCentimeterValue(paragraphFormat, args, "firstLineIndentCm", changes);
        ApplyParagraphCentimeterValue(paragraphFormat, args, "leftIndentCm", changes);
        ApplyParagraphCentimeterValue(paragraphFormat, args, "rightIndentCm", changes);
        ApplyParagraphBoolean(paragraphFormat, args, "keepWithNext", changes);
        ApplyParagraphBoolean(paragraphFormat, args, "keepTogether", changes);
        ApplyParagraphBoolean(paragraphFormat, args, "pageBreakBefore", changes);
        ApplyParagraphBoolean(paragraphFormat, args, "widowControl", changes);
        return changes;
    }

    private static void ApplyParagraphPointValue(dynamic paragraphFormat, JsonElement args, string name, ICollection<string> changes)
    {
        var value = GetOptionalNullableDouble(args, name, 0, 1584);
        if (!value.HasValue) return;
        if (name == "spaceBeforePt") paragraphFormat.SpaceBefore = (float)value.Value;
        else if (name == "spaceAfterPt") paragraphFormat.SpaceAfter = (float)value.Value;
        else throw new ArgumentException($"Nieznana właściwość akapitu: {name}.");
        changes.Add(name);
    }

    private static void ApplyParagraphCentimeterValue(dynamic paragraphFormat, JsonElement args, string name, ICollection<string> changes)
    {
        var value = GetOptionalNullableDouble(args, name, -20, 20);
        if (!value.HasValue) return;
        var points = CmToPoints(value.Value);
        if (name == "firstLineIndentCm") paragraphFormat.FirstLineIndent = points;
        else if (name == "leftIndentCm") paragraphFormat.LeftIndent = points;
        else if (name == "rightIndentCm") paragraphFormat.RightIndent = points;
        else throw new ArgumentException($"Nieznana właściwość akapitu: {name}.");
        changes.Add(name);
    }

    private static void ApplyParagraphBoolean(dynamic paragraphFormat, JsonElement args, string name, ICollection<string> changes)
    {
        var value = GetOptionalNullableBoolean(args, name);
        if (!value.HasValue) return;
        var wordValue = value.Value ? -1 : 0;
        if (name == "keepWithNext") paragraphFormat.KeepWithNext = wordValue;
        else if (name == "keepTogether") paragraphFormat.KeepTogether = wordValue;
        else if (name == "pageBreakBefore") paragraphFormat.PageBreakBefore = wordValue;
        else if (name == "widowControl") paragraphFormat.WidowControl = wordValue;
        else throw new ArgumentException($"Nieznana właściwość akapitu: {name}.");
        changes.Add(name);
    }

    private static void ApplyLineSpacing(dynamic paragraphFormat, string value)
    {
        paragraphFormat.LineSpacingRule = value.Trim().ToLowerInvariant() switch
        {
            "single" => 0,
            "1.5" => 1,
            "double" => 2,
            _ => throw new ArgumentException("lineSpacing musi mieć wartość single, 1.5 albo double."),
        };
    }

    private static List<string> ApplyPageLayoutCore(
        dynamic document,
        string? paperSize,
        string? orientation,
        double? topMarginCm,
        double? bottomMarginCm,
        double? leftMarginCm,
        double? rightMarginCm,
        double? gutterCm,
        double? headerDistanceCm,
        double? footerDistanceCm,
        bool? differentFirstPage,
        bool? mirrorMargins,
        out int sectionCount)
    {
        var changes = new List<string>();
        if (paperSize is not null) changes.Add("paperSize");
        if (orientation is not null) changes.Add("orientation");
        if (topMarginCm.HasValue) changes.Add("topMarginCm");
        if (bottomMarginCm.HasValue) changes.Add("bottomMarginCm");
        if (leftMarginCm.HasValue) changes.Add("leftMarginCm");
        if (rightMarginCm.HasValue) changes.Add("rightMarginCm");
        if (gutterCm.HasValue) changes.Add("gutterCm");
        if (headerDistanceCm.HasValue) changes.Add("headerDistanceCm");
        if (footerDistanceCm.HasValue) changes.Add("footerDistanceCm");
        if (differentFirstPage.HasValue) changes.Add("differentFirstPage");
        if (mirrorMargins.HasValue) changes.Add("mirrorMargins");

        object? sectionsObject = null;
        sectionCount = 0;
        try
        {
            sectionsObject = document.Sections;
            dynamic sections = sectionsObject;
            sectionCount = (int)sections.Count;
            for (var index = 1; index <= sectionCount; index++)
            {
                object? sectionObject = null;
                object? pageSetupObject = null;
                try
                {
                    sectionObject = sections.Item(index);
                    pageSetupObject = ((dynamic)sectionObject).PageSetup;
                    dynamic pageSetup = pageSetupObject;
                    if (paperSize is not null) pageSetup.PaperSize = PaperSizeId(paperSize);
                    if (orientation is not null) pageSetup.Orientation = OrientationId(orientation);
                    if (topMarginCm.HasValue) pageSetup.TopMargin = CmToPoints(topMarginCm.Value);
                    if (bottomMarginCm.HasValue) pageSetup.BottomMargin = CmToPoints(bottomMarginCm.Value);
                    if (leftMarginCm.HasValue) pageSetup.LeftMargin = CmToPoints(leftMarginCm.Value);
                    if (rightMarginCm.HasValue) pageSetup.RightMargin = CmToPoints(rightMarginCm.Value);
                    if (gutterCm.HasValue) pageSetup.Gutter = CmToPoints(gutterCm.Value);
                    if (headerDistanceCm.HasValue) pageSetup.HeaderDistance = CmToPoints(headerDistanceCm.Value);
                    if (footerDistanceCm.HasValue) pageSetup.FooterDistance = CmToPoints(footerDistanceCm.Value);
                    if (differentFirstPage.HasValue) pageSetup.DifferentFirstPageHeaderFooter = differentFirstPage.Value ? -1 : 0;
                    if (mirrorMargins.HasValue) pageSetup.MirrorMargins = mirrorMargins.Value ? -1 : 0;
                }
                finally
                {
                    ReleaseCom(pageSetupObject);
                    ReleaseCom(sectionObject);
                }
            }
        }
        finally
        {
            ReleaseCom(sectionsObject);
        }
        return changes;
    }

    private static int DetectAcademicHeadingLevel(string text)
    {
        if (text.Length == 0 || text.Length > 240) return 0;
        if (ChapterHeadingPattern.IsMatch(text)) return 1;
        var match = NumberedHeadingPattern.Match(text);
        if (!match.Success) return 0;
        var number = match.Groups["number"].Value;
        return number.Count(character => character == '.') + 1;
    }

    private static int BuiltInStyleId(string style)
    {
        if (style == "normal") return -1;
        if (style == "body-text") return -67;
        if (style == "caption") return -35;
        if (style == "quote") return -181;
        if (style.StartsWith("heading", StringComparison.Ordinal) &&
            int.TryParse(style[7..], out var level) && level is >= 1 and <= 9)
        {
            return -(level + 1);
        }
        throw new ArgumentException("Nieznany styl. Użyj normal, body-text, heading1–heading9, caption albo quote.");
    }

    private static int AlignmentId(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "left" => 0,
            "center" => 1,
            "right" => 2,
            "justify" => 3,
            _ => throw new ArgumentException("alignment musi mieć wartość left, center, right albo justify."),
        };
    }

    private static int PaperSizeId(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "a4" => WdPaperA4,
            "letter" => WdPaperLetter,
            "legal" => WdPaperLegal,
            _ => throw new ArgumentException("paperSize musi mieć wartość a4, letter albo legal."),
        };
    }

    private static int OrientationId(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "portrait" => WdOrientPortrait,
            "landscape" => WdOrientLandscape,
            _ => throw new ArgumentException("orientation musi mieć wartość portrait albo landscape."),
        };
    }

    private static int? GetOptionalNullableInteger(JsonElement args, string name, int minimum, int maximum)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)) return null;
        if (value.ValueKind != JsonValueKind.Number || !value.TryGetInt32(out var result))
        {
            throw new ArgumentException($"{name} musi być liczbą całkowitą.");
        }
        if (result < minimum || result > maximum)
        {
            throw new ArgumentOutOfRangeException(name, $"{name} musi należeć do zakresu {minimum}–{maximum}.");
        }
        return result;
    }

    private static float CmToPoints(double value) => (float)(value * 72d / 2.54d);

    private static double? PointsToCm(double? value) => value.HasValue ? Math.Round(value.Value * 2.54d / 72d, 2) : null;

    private static string? SafeFormattingString(object? value)
    {
        try
        {
            var result = Convert.ToString(value)?.Trim();
            return string.IsNullOrEmpty(result) ? null : result;
        }
        catch { return null; }
    }

    private static int? SafeFormattingInteger(object? value)
    {
        try
        {
            var result = Convert.ToInt32(value);
            return result == WdUndefined ? null : result;
        }
        catch { return null; }
    }

    private static double? SafeFormattingNumber(object? value, double minimum, double maximum)
    {
        try
        {
            var result = Convert.ToDouble(value);
            if (Math.Abs(result - WdUndefined) < 0.01 || result < minimum || result > maximum) return null;
            return Math.Round(result, 2);
        }
        catch { return null; }
    }

    private static bool? TriStateBoolean(int? value) => value switch { -1 => true, 0 => false, _ => null };

    private static string? WordColorToHex(int? color)
    {
        if (!color.HasValue || color.Value < 0) return null;
        var value = color.Value;
        var red = value & 0xFF;
        var green = (value >> 8) & 0xFF;
        var blue = (value >> 16) & 0xFF;
        return $"#{red:X2}{green:X2}{blue:X2}";
    }

    private static string? AlignmentName(int? value) => value switch
    {
        0 => "left",
        1 => "center",
        2 => "right",
        3 => "justify",
        _ => null,
    };

    private static string? LineSpacingName(int? value) => value switch
    {
        0 => "single",
        1 => "1.5",
        2 => "double",
        3 => "at-least",
        4 => "exactly",
        5 => "multiple",
        _ => null,
    };

    private static string? UnderlineName(int? value) => value switch
    {
        0 => "none",
        1 => "single",
        3 => "double",
        _ => null,
    };

    private static string? PaperSizeName(int? value) => value switch
    {
        WdPaperA4 => "a4",
        WdPaperLetter => "letter",
        WdPaperLegal => "legal",
        _ => null,
    };

    private static string? OrientationName(int? value) => value switch
    {
        WdOrientPortrait => "portrait",
        WdOrientLandscape => "landscape",
        _ => null,
    };
}
