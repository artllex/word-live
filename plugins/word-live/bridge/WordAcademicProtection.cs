using System.Security.Cryptography;
using System.Text;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const string WordLiveCodeBookmarkPrefix = "WordLiveCode_";

    private static string AddWordLiveCodeBookmark(object documentObject, object rangeObject)
    {
        dynamic document = documentObject;
        object? bookmarksObject = null;
        object? bookmarkObject = null;
        var name = WordLiveCodeBookmarkPrefix + Guid.NewGuid().ToString("N")[..20];
        try
        {
            bookmarksObject = document.Bookmarks;
            bookmarkObject = ((dynamic)bookmarksObject).Add(name, (dynamic)rangeObject);
            return name;
        }
        finally
        {
            ReleaseCom(bookmarkObject);
            ReleaseCom(bookmarksObject);
        }
    }

    private static IReadOnlyList<AcademicCodeGuard> ReadAcademicCodeGuards(object documentObject)
    {
        dynamic document = documentObject;
        object? bookmarksObject = null;
        var guards = new List<AcademicCodeGuard>();
        try
        {
            bookmarksObject = document.Bookmarks;
            dynamic bookmarks = bookmarksObject;
            for (var index = 1; index <= (int)bookmarks.Count; index++)
            {
                object? bookmarkObject = null;
                object? rangeObject = null;
                try
                {
                    bookmarkObject = bookmarks.Item(index);
                    var name = Convert.ToString(((dynamic)bookmarkObject).Name) ?? string.Empty;
                    if (!name.StartsWith(WordLiveCodeBookmarkPrefix, StringComparison.Ordinal)) continue;

                    rangeObject = ((dynamic)bookmarkObject).Range;
                    dynamic range = rangeObject;
                    var protectedRange = ExpandAcademicRangeToParagraphs(
                        documentObject,
                        (int)range.Start,
                        (int)range.End,
                        includePreviousParagraph: false);
                    var text = Convert.ToString(range.Text) ?? string.Empty;
                    var hash = BuildAcademicCodeFormattingFingerprint(rangeObject);
                    guards.Add(new AcademicCodeGuard(
                        name,
                        protectedRange.Start,
                        protectedRange.End,
                        text,
                        hash));
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(bookmarkObject);
                }
            }
        }
        finally
        {
            ReleaseCom(bookmarksObject);
        }
        return guards.OrderBy(item => item.Name, StringComparer.Ordinal).ToArray();
    }

    private static string BuildAcademicCodeFormattingFingerprint(object rangeObject)
    {
        dynamic range = rangeObject;
        object? paragraphFormatObject = null;
        object? shadingObject = null;
        object? charactersObject = null;
        var values = new List<string>();
        try
        {
            paragraphFormatObject = range.ParagraphFormat;
            dynamic paragraphFormat = paragraphFormatObject;
            values.Add(string.Join("|",
                AcademicFormatValue(paragraphFormat.Alignment),
                AcademicFormatValue(paragraphFormat.LineSpacingRule),
                AcademicFormatValue(paragraphFormat.LineSpacing),
                AcademicFormatValue(paragraphFormat.FirstLineIndent),
                AcademicFormatValue(paragraphFormat.LeftIndent),
                AcademicFormatValue(paragraphFormat.RightIndent),
                AcademicFormatValue(paragraphFormat.SpaceBefore),
                AcademicFormatValue(paragraphFormat.SpaceAfter)));

            shadingObject = range.Shading;
            values.Add(AcademicFormatValue(((dynamic)shadingObject).BackgroundPatternColor));

            charactersObject = range.Characters;
            dynamic characters = charactersObject;
            for (var index = 1; index <= (int)characters.Count; index++)
            {
                object? characterObject = null;
                object? fontObject = null;
                try
                {
                    characterObject = characters.Item(index);
                    fontObject = ((dynamic)characterObject).Font;
                    dynamic font = fontObject;
                    values.Add(string.Join("|",
                        AcademicFormatValue(font.Name),
                        AcademicFormatValue(font.NameAscii),
                        AcademicFormatValue(font.NameOther),
                        AcademicFormatValue(font.Size),
                        AcademicFormatValue(font.Bold),
                        AcademicFormatValue(font.Italic),
                        AcademicFormatValue(font.Underline),
                        AcademicFormatValue(font.Color)));
                }
                finally
                {
                    ReleaseCom(fontObject);
                    ReleaseCom(characterObject);
                }
            }

            var serialized = string.Join("\n", values);
            return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(serialized)));
        }
        finally
        {
            ReleaseCom(charactersObject);
            ReleaseCom(shadingObject);
            ReleaseCom(paragraphFormatObject);
        }
    }

    private static bool AcademicCodeGuardsEqual(
        IReadOnlyList<AcademicCodeGuard> before,
        IReadOnlyList<AcademicCodeGuard> after,
        out string mismatch)
    {
        if (before.Count != after.Count)
        {
            mismatch = $"liczba bloków kodu zmieniła się z {before.Count} na {after.Count}";
            return false;
        }

        for (var index = 0; index < before.Count; index++)
        {
            var left = before[index];
            var right = after[index];
            if (!string.Equals(left.Name, right.Name, StringComparison.Ordinal) ||
                !string.Equals(left.Text, right.Text, StringComparison.Ordinal) ||
                !string.Equals(left.FormattingFingerprint, right.FormattingFingerprint, StringComparison.Ordinal))
            {
                mismatch = $"formatowanie bloku kodu {left.Name} uległo zmianie";
                return false;
            }
        }

        mismatch = string.Empty;
        return true;
    }

    private static IReadOnlyList<AcademicProtectedRange> ReadAcademicAutomaticListProtectedRanges(
        object documentObject)
    {
        dynamic document = documentObject;
        var ranges = new List<AcademicProtectedRange>();
        object? tablesOfContentsObject = null;
        object? tablesOfFiguresObject = null;
        try
        {
            tablesOfContentsObject = document.TablesOfContents;
            dynamic tablesOfContents = tablesOfContentsObject;
            for (var index = 1; index <= (int)tablesOfContents.Count; index++)
            {
                object? tableObject = null;
                object? rangeObject = null;
                try
                {
                    tableObject = tablesOfContents.Item(index);
                    rangeObject = ((dynamic)tableObject).Range;
                    ranges.Add(ExpandAcademicRangeToParagraphs(
                        documentObject,
                        (int)((dynamic)rangeObject).Start,
                        (int)((dynamic)rangeObject).End,
                        includePreviousParagraph: true));
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(tableObject);
                }
            }

            tablesOfFiguresObject = document.TablesOfFigures;
            dynamic tablesOfFigures = tablesOfFiguresObject;
            for (var index = 1; index <= (int)tablesOfFigures.Count; index++)
            {
                object? tableObject = null;
                object? rangeObject = null;
                try
                {
                    tableObject = tablesOfFigures.Item(index);
                    rangeObject = ((dynamic)tableObject).Range;
                    ranges.Add(ExpandAcademicRangeToParagraphs(
                        documentObject,
                        (int)((dynamic)rangeObject).Start,
                        (int)((dynamic)rangeObject).End,
                        includePreviousParagraph: true));
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(tableObject);
                }
            }
        }
        finally
        {
            ReleaseCom(tablesOfFiguresObject);
            ReleaseCom(tablesOfContentsObject);
        }
        return ranges;
    }

    private static AcademicProtectedRange? ReadAcademicFirstSectionProtectedRange(
        object documentObject)
    {
        dynamic document = documentObject;
        object? sectionsObject = null;
        object? sectionObject = null;
        object? rangeObject = null;
        try
        {
            sectionsObject = document.Sections;
            if ((int)((dynamic)sectionsObject).Count < 2) return null;
            sectionObject = ((dynamic)sectionsObject).Item(1);
            rangeObject = ((dynamic)sectionObject).Range;
            return ExpandAcademicRangeToParagraphs(
                documentObject,
                (int)((dynamic)rangeObject).Start,
                (int)((dynamic)rangeObject).End,
                includePreviousParagraph: false);
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(sectionObject);
            ReleaseCom(sectionsObject);
        }
    }

    private static AcademicProtectedRange ExpandAcademicRangeToParagraphs(
        object documentObject,
        int start,
        int end,
        bool includePreviousParagraph)
    {
        dynamic document = documentObject;
        object? contentObject = null;
        object? rangeObject = null;
        object? paragraphsObject = null;
        object? firstParagraphObject = null;
        object? lastParagraphObject = null;
        object? firstRangeObject = null;
        object? lastRangeObject = null;
        try
        {
            contentObject = document.Content;
            var contentStart = (int)((dynamic)contentObject).Start;
            var contentEnd = (int)((dynamic)contentObject).End;
            var rangeStart = Math.Clamp(start - (includePreviousParagraph && start > contentStart ? 1 : 0), contentStart, contentEnd);
            var rangeEnd = Math.Clamp(Math.Max(start, end), rangeStart, contentEnd);
            rangeObject = document.Range(rangeStart, rangeEnd);
            paragraphsObject = ((dynamic)rangeObject).Paragraphs;
            dynamic paragraphs = paragraphsObject;
            var paragraphCount = (int)paragraphs.Count;
            if (paragraphCount == 0) return new AcademicProtectedRange(rangeStart, rangeEnd);

            firstParagraphObject = paragraphs.Item(1);
            lastParagraphObject = paragraphs.Item(paragraphCount);
            firstRangeObject = ((dynamic)firstParagraphObject).Range;
            lastRangeObject = ((dynamic)lastParagraphObject).Range;
            return new AcademicProtectedRange(
                (int)((dynamic)firstRangeObject).Start,
                (int)((dynamic)lastRangeObject).End);
        }
        finally
        {
            ReleaseCom(lastRangeObject);
            ReleaseCom(firstRangeObject);
            ReleaseCom(lastParagraphObject);
            ReleaseCom(firstParagraphObject);
            ReleaseCom(paragraphsObject);
            ReleaseCom(rangeObject);
            ReleaseCom(contentObject);
        }
    }
}

internal sealed record AcademicCodeGuard(
    string Name,
    int ProtectionStart,
    int ProtectionEnd,
    string Text,
    string FormattingFingerprint);
