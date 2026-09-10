using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int WdGoToPage = 1;
    private const int WdGoToAbsolute = 1;
    private const int WdStatisticWords = 0;
    private const int WdStatisticPages = 2;
    private const int WdStatisticCharacters = 3;
    private const int WdStatisticParagraphs = 4;
    private const int WdCollapseEnd = 0;
    private const int WdPageBreak = 7;
    private const int WdSectionBreakNextPage = 2;
    private const int WdSectionBreakContinuous = 3;
    private const int WdSectionBreakEvenPage = 4;
    private const int WdSectionBreakOddPage = 5;
    private const int WdHeaderFooterPrimary = 1;
    private const int WdHeaderFooterFirstPage = 2;
    private const int WdHeaderFooterEvenPages = 3;
    private const int WdActiveEndAdjustedPageNumber = 1;
    private const int WdStyleTocHeading = -267;

    internal static bool RunStructureSelfTest()
    {
        return BreakTypeId("page") == WdPageBreak &&
               BreakTypeId("section-next-page") == WdSectionBreakNextPage &&
               PageNumberAlignmentId("center") == 1 &&
               !HasPreviousSection(1) &&
               HasPreviousSection(2) &&
               FindTextOccurrence("Ala ma kota. Ala ma psa.", "Ala", 2, matchCase: true) == 13 &&
               FindTextOccurrence("Ala", "ala", 1, matchCase: false) == 0 &&
               NormalizePageText("A\rB\vC\f\a") == "A\nB\nC";
    }

    private static object GetPages(dynamic document, JsonElement args)
    {
        var includeText = GetOptionalBoolean(args, "includeText", true);
        var includeFootnotes = GetOptionalBoolean(args, "includeFootnotes", true);
        var maxCharsPerPage = GetOptionalInteger(args, "maxCharsPerPage", 6_000, 100, 50_000);
        WordPerformance.Repaginate(document);

        var totalPages = GetDocumentPageCount((object)document, includeFootnotes);
        var footnotesByPage = includeFootnotes
            ? GetFootnotesByPage((object)document, totalPages)
            : new Dictionary<int, List<object>>();
        var startPage = GetOptionalInteger(args, "startPage", 1, 1, totalPages);
        var endPage = GetOptionalInteger(args, "endPage", totalPages, 1, totalPages);
        if (endPage < startPage)
        {
            throw new ArgumentException("endPage nie może być mniejsze niż startPage.");
        }

        object? contentObject = null;
        object? sectionsObject = null;
        object? footnotesObject = null;
        object? tocsObject = null;
        var pages = new List<object>();
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var contentEnd = (int)content.End;

            for (var page = startPage; page <= endPage; page++)
            {
                object? startRangeObject = null;
                object? nextRangeObject = null;
                object? pageRangeObject = null;
                object? pageSectionsObject = null;
                object? pageSectionObject = null;
                try
                {
                    startRangeObject = GetPageStart((object)document, page);
                    var start = (int)((dynamic)startRangeObject).Start;
                    var end = contentEnd;
                    if (page < totalPages)
                    {
                        nextRangeObject = GetPageStart((object)document, page + 1);
                        end = (int)((dynamic)nextRangeObject).Start;
                    }
                    if (end < start) end = start;

                    pageRangeObject = document.Range(start, end);
                    dynamic pageRange = pageRangeObject;
                    var rawText = (string)pageRange.Text;
                    var normalized = NormalizePageText(rawText);
                    var truncated = normalized.Length > maxCharsPerPage;
                    var text = includeText
                        ? normalized[..Math.Min(normalized.Length, maxCharsPerPage)]
                        : null;

                    int? section = null;
                    try
                    {
                        pageSectionsObject = pageRange.Sections;
                        dynamic pageSections = pageSectionsObject;
                        if ((int)pageSections.Count > 0)
                        {
                            pageSectionObject = pageSections.Item(1);
                            section = (int)((dynamic)pageSectionObject).Index;
                        }
                    }
                    catch (COMException)
                    {
                        section = null;
                    }

                    pages.Add(new
                    {
                        page,
                        section,
                        start,
                        end,
                        characters = normalized.Length,
                        text,
                        truncated,
                        footnotes = footnotesByPage.TryGetValue(page, out var pageFootnotes)
                            ? (IReadOnlyList<object>)pageFootnotes
                            : Array.Empty<object>(),
                    });
                }
                finally
                {
                    ReleaseCom(pageSectionObject);
                    ReleaseCom(pageSectionsObject);
                    ReleaseCom(pageRangeObject);
                    ReleaseCom(nextRangeObject);
                    ReleaseCom(startRangeObject);
                }
            }

            sectionsObject = document.Sections;
            footnotesObject = document.Footnotes;
            tocsObject = document.TablesOfContents;
            return new
            {
                document = (string)document.Name,
                totalPages,
                startPage,
                endPage,
                words = Convert.ToInt32(document.ComputeStatistics(WdStatisticWords, includeFootnotes)),
                characters = Convert.ToInt32(document.ComputeStatistics(WdStatisticCharacters, includeFootnotes)),
                paragraphs = Convert.ToInt32(document.ComputeStatistics(WdStatisticParagraphs, includeFootnotes)),
                sections = (int)((dynamic)sectionsObject).Count,
                footnotes = (int)((dynamic)footnotesObject).Count,
                tablesOfContents = (int)((dynamic)tocsObject).Count,
                pages,
            };
        }
        finally
        {
            ReleaseCom(tocsObject);
            ReleaseCom(footnotesObject);
            ReleaseCom(sectionsObject);
            ReleaseCom(contentObject);
        }
    }

    private static object InsertBreak(dynamic document, JsonElement args)
    {
        var type = GetRequiredString(args, "type").Trim().ToLowerInvariant();
        var breakType = BreakTypeId(type);
        object? rangeObject = null;
        object? selectionObject = null;
        try
        {
            rangeObject = GetInsertionPoint(
                (object)document,
                args,
                defaultLocation: "selection",
                out selectionObject,
                out var location,
                out var position);
            dynamic range = rangeObject;
            range.Collapse(WdCollapseEnd);
            range.InsertBreak(breakType);
            WordPerformance.Repaginate(document);

            return FinishEdit(document, args, "insert_break", new
            {
                type,
                location,
                position,
                pages = GetDocumentPageCount((object)document, includeFootnotes: true),
                sections = GetSectionCount((object)document),
            });
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object ListTablesOfContents(dynamic document, JsonElement args)
    {
        var page = ReadObjectPage(args);
        object? tocsObject = null;
        var results = new List<object>();
        try
        {
            WordPerformance.Repaginate(document);
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            tocsObject = document.TablesOfContents;
            dynamic tocs = tocsObject;
            var count = (int)tocs.Count;
            foreach (var index in page.Indexes(count))
            {
                object? tocObject = null;
                object? rangeObject = null;
                try
                {
                    tocObject = tocs.Item(index);
                    dynamic toc = tocObject;
                    rangeObject = toc.Range;
                    dynamic range = rangeObject;
                    var start = (int)range.Start;
                    var end = (int)range.End;
                    var text = NormalizePageText((string)range.Text);
                    results.Add(new
                    {
                        table = index,
                        page = FindPageForPosition((object)document, start, totalPages),
                        start,
                        end,
                        upperHeadingLevel = (int)toc.UpperHeadingLevel,
                        lowerHeadingLevel = (int)toc.LowerHeadingLevel,
                        includePageNumbers = (bool)toc.IncludePageNumbers,
                        useHyperlinks = (bool)toc.UseHyperlinks,
                        preview = text[..Math.Min(text.Length, 500)],
                    });
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(tocObject);
                }
            }

            return new
            {
                document = (string)document.Name,
                count,
                offset = page.Offset, returned = results.Count,
                truncated = page.HasMore(count), nextOffset = page.NextOffset(count),
                tablesOfContents = results,
            };
        }
        finally
        {
            ReleaseCom(tocsObject);
        }
    }

    private static object InsertTableOfContents(dynamic document, JsonElement args)
    {
        var upperHeadingLevel = GetOptionalInteger(args, "upperHeadingLevel", 1, 1, 9);
        var lowerHeadingLevel = GetOptionalInteger(args, "lowerHeadingLevel", 3, 1, 9);
        if (lowerHeadingLevel < upperHeadingLevel)
        {
            throw new ArgumentException("lowerHeadingLevel nie może być mniejsze niż upperHeadingLevel.");
        }
        var includePageNumbers = GetOptionalBoolean(args, "includePageNumbers", true);
        var rightAlignPageNumbers = GetOptionalBoolean(args, "rightAlignPageNumbers", true);
        var useHyperlinks = GetOptionalBoolean(args, "useHyperlinks", true);
        var updateIfExists = GetOptionalBoolean(args, "updateIfExists", true);
        var pageBreakAfter = GetOptionalBoolean(args, "pageBreakAfter", true);
        var title = GetOptionalString(args, "title", "Spis treści").Trim();
        var titleFontName = GetOptionalString(args, "titleFontName", "Times New Roman").Trim();
        var titleFontSize = GetOptionalNullableDouble(args, "titleFontSize", 8, 36) ?? 14;
        var titleAlignment = GetOptionalString(args, "titleAlignment", "left");

        object? existingTocsObject = null;
        try
        {
            existingTocsObject = document.TablesOfContents;
            dynamic existingTocs = existingTocsObject;
            if ((int)existingTocs.Count > 0)
            {
                if (!updateIfExists)
                {
                    throw new InvalidOperationException("Dokument zawiera już spis treści. Ustaw updateIfExists na true albo użyj aktualizacji spisu.");
                }
                var updated = UpdateTablesOfContentsCore(existingTocs, tableIndex: null, pageNumbersOnly: false);
                WordPerformance.Repaginate(document);
                return FinishEdit(document, args, "update_table_of_contents", new
                {
                    updated,
                    existing = true,
                    pages = GetDocumentPageCount((object)document, includeFootnotes: true),
                });
            }
        }
        finally
        {
            ReleaseCom(existingTocsObject);
        }

        object? insertionRangeObject = null;
        object? selectionObject = null;
        object? titleRangeObject = null;
        object? titleFontObject = null;
        object? titleFormatObject = null;
        object? tocRangeObject = null;
        object? tocsObject = null;
        object? tocObject = null;
        object? resultingTocRangeObject = null;
        object? breakRangeObject = null;
        try
        {
            insertionRangeObject = GetInsertionPoint(
                (object)document,
                args,
                defaultLocation: "start",
                out selectionObject,
                out var location,
                out var position);
            dynamic insertionRange = insertionRangeObject;
            insertionRange.Collapse(WdCollapseEnd);

            var tocPosition = position;
            if (title.Length > 0)
            {
                var titleText = NormalizeForWord(title) + "\r";
                insertionRange.Text = titleText;
                titleRangeObject = document.Range(position, position + title.Length);
                dynamic titleRange = titleRangeObject;
                titleRange.Style = WdStyleTocHeading;

                titleFontObject = titleRange.Font;
                dynamic titleFont = titleFontObject;
                ApplyFontFamily(titleFontObject, titleFontName);
                titleFont.Size = (float)titleFontSize;
                titleFont.Color = PythonSyntax.Rgb(0, 0, 0);
                titleFont.Bold = -1;

                titleFormatObject = titleRange.ParagraphFormat;
                dynamic titleFormat = titleFormatObject;
                titleFormat.Alignment = AlignmentId(titleAlignment);
                titleFormat.SpaceAfter = 12f;
                titleFormat.KeepWithNext = -1;
                titleFormat.FirstLineIndent = 0f;
                tocPosition = position + titleText.Length;
            }

            tocRangeObject = document.Range(tocPosition, tocPosition);
            tocsObject = document.TablesOfContents;
            dynamic tocs = tocsObject;
            tocObject = tocs.Add(
                tocRangeObject,
                true,
                upperHeadingLevel,
                lowerHeadingLevel,
                false,
                Type.Missing,
                rightAlignPageNumbers,
                includePageNumbers,
                Type.Missing,
                useHyperlinks,
                true,
                false);
            dynamic toc = tocObject;
            toc.Update();
            toc.UpdatePageNumbers();

            resultingTocRangeObject = toc.Range;
            dynamic resultingTocRange = resultingTocRangeObject;
            var tocStart = (int)resultingTocRange.Start;
            var tocEnd = (int)resultingTocRange.End;
            if (pageBreakAfter)
            {
                breakRangeObject = document.Range(tocEnd, tocEnd);
                dynamic breakRange = breakRangeObject;
                breakRange.Collapse(WdCollapseEnd);
                breakRange.InsertBreak(WdPageBreak);
            }

            WordPerformance.Repaginate(document);
            toc.UpdatePageNumbers();
            WordPerformance.Repaginate(document);
            return FinishEdit(document, args, "insert_table_of_contents", new
            {
                table = 1,
                title,
                location,
                position,
                start = tocStart,
                end = tocEnd,
                upperHeadingLevel,
                lowerHeadingLevel,
                includePageNumbers,
                rightAlignPageNumbers,
                useHyperlinks,
                pageBreakAfter,
                pages = GetDocumentPageCount((object)document, includeFootnotes: true),
            });
        }
        finally
        {
            ReleaseCom(breakRangeObject);
            ReleaseCom(resultingTocRangeObject);
            ReleaseCom(tocObject);
            ReleaseCom(tocsObject);
            ReleaseCom(tocRangeObject);
            ReleaseCom(titleFormatObject);
            ReleaseCom(titleFontObject);
            ReleaseCom(titleRangeObject);
            ReleaseCom(insertionRangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object UpdateTablesOfContents(dynamic document, JsonElement args)
    {
        var table = GetOptionalNullableInteger(args, "table", 1, 1000);
        var pageNumbersOnly = GetOptionalString(args, "mode", "full") == "page-numbers";
        object? tocsObject = null;
        try
        {
            tocsObject = document.TablesOfContents;
            var updated = UpdateTablesOfContentsCore((dynamic)tocsObject, table, pageNumbersOnly);
            WordPerformance.Repaginate(document);
            return FinishEdit(document, args, "update_table_of_contents", new
            {
                updated,
                table,
                mode = pageNumbersOnly ? "page-numbers" : "full",
                pages = GetDocumentPageCount((object)document, includeFootnotes: true),
            });
        }
        finally
        {
            ReleaseCom(tocsObject);
        }
    }

    private static object SetPageNumbers(dynamic document, JsonElement args)
    {
        var enabled = GetOptionalBoolean(args, "enabled", true);
        var location = GetOptionalString(args, "location", "footer").Trim().ToLowerInvariant();
        if (location is not ("header" or "footer"))
        {
            throw new ArgumentException("location musi mieć wartość header albo footer.");
        }
        var alignment = GetOptionalString(args, "alignment", "center");
        var alignmentId = PageNumberAlignmentId(alignment);
        var sectionCount = GetSectionCount((object)document);
        var startSection = GetOptionalInteger(args, "startSection", 1, 1, sectionCount);
        var startAt = GetOptionalInteger(args, "startAt", 1, 1, 1_000_000);
        var skipFirstPage = GetOptionalBoolean(args, "skipFirstPage", false);
        var clearEarlierSections = GetOptionalBoolean(args, "clearEarlierSections", true);

        object? sectionsObject = null;
        var configuredSections = 0;
        try
        {
            // Field/TOC updates can leave Word's header/footer model briefly
            // unavailable even though the Section objects are already visible.
            WordPerformance.Repaginate(document);
            sectionsObject = document.Sections;
            dynamic sections = sectionsObject;
            for (var index = 1; index <= sectionCount; index++)
            {
                object? sectionObject = null;
                try
                {
                    sectionObject = sections.Item(index);
                    dynamic section = sectionObject;
                    if (index < startSection)
                    {
                        if (clearEarlierSections)
                        {
                            ClearPageNumbersInSection(section, location, HasPreviousSection(index));
                        }
                        continue;
                    }

                    if (!enabled)
                    {
                        ClearPageNumbersInSection(section, location, HasPreviousSection(index));
                        configuredSections++;
                        continue;
                    }

                    var firstTargetSection = index == startSection;
                    if (!firstTargetSection)
                    {
                        LinkSectionPageNumbersToPrevious(section, location);
                        configuredSections++;
                        continue;
                    }

                    ConfigureSectionPageNumbers(
                        section,
                        location,
                        alignmentId,
                        true,
                        startAt,
                        skipFirstPage,
                        HasPreviousSection(index));
                    configuredSections++;
                }
                finally
                {
                    ReleaseCom(sectionObject);
                }
            }

            if (enabled)
            {
                // Configuring a later continuous section can make Word reuse the
                // PageNumbers collection metadata and clear the restart flag on
                // the first numbered section. Reapply the requested starting
                // point after all header/footer parts have been detached.
                SetSectionPageNumberStart(
                    sections,
                    startSection,
                    location,
                    startAt,
                    skipFirstPage);
            }

            WordPerformance.Repaginate(document);
            var verification = VerifyPageNumberConfiguration(
                (object)document,
                location,
                enabled,
                startSection,
                startAt,
                skipFirstPage,
                clearEarlierSections);
            return FinishEdit(document, args, "set_page_numbers", new
            {
                enabled,
                location,
                alignment,
                startSection,
                startAt,
                skipFirstPage,
                clearEarlierSections,
                configuredSections,
                verified = true,
                earlierSectionsCleared = verification.EarlierSectionsCleared,
                adjustedStartNumber = verification.AdjustedStartNumber,
                pages = GetDocumentPageCount((object)document, includeFootnotes: true),
            });
        }
        finally
        {
            ReleaseCom(sectionsObject);
        }
    }

    private static object ListFootnotes(dynamic document, JsonElement args)
    {
        var page = ReadObjectPage(args);
        object? footnotesObject = null;
        var results = new List<object>();
        try
        {
            WordPerformance.Repaginate(document);
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            footnotesObject = document.Footnotes;
            dynamic footnotes = footnotesObject;
            var count = (int)footnotes.Count;
            foreach (var index in page.Indexes(count))
            {
                object? footnoteObject = null;
                object? referenceRangeObject = null;
                object? noteRangeObject = null;
                object? contentObject = null;
                object? contextRangeObject = null;
                try
                {
                    footnoteObject = footnotes.Item(index);
                    dynamic footnote = footnoteObject;
                    referenceRangeObject = footnote.Reference;
                    noteRangeObject = footnote.Range;
                    dynamic referenceRange = referenceRangeObject;
                    dynamic noteRange = noteRangeObject;
                    var position = (int)referenceRange.Start;

                    contentObject = document.Content;
                    var contentEnd = (int)((dynamic)contentObject).End;
                    var contextStart = Math.Max(0, position - 50);
                    var contextEnd = Math.Min(contentEnd, position + 51);
                    contextRangeObject = document.Range(contextStart, contextEnd);
                    var context = NormalizePageText((string)((dynamic)contextRangeObject).Text);
                    var noteText = NormalizePageText((string)noteRange.Text);
                    results.Add(new
                    {
                        footnote = index,
                        page = FindPageForPosition((object)document, position, totalPages),
                        position,
                        reference = NormalizePageText((string)referenceRange.Text),
                        text = noteText,
                        context,
                    });
                }
                finally
                {
                    ReleaseCom(contextRangeObject);
                    ReleaseCom(contentObject);
                    ReleaseCom(noteRangeObject);
                    ReleaseCom(referenceRangeObject);
                    ReleaseCom(footnoteObject);
                }
            }

            return new
            {
                document = (string)document.Name,
                count,
                offset = page.Offset, returned = results.Count,
                truncated = page.HasMore(count), nextOffset = page.NextOffset(count),
                footnotes = results,
            };
        }
        finally
        {
            ReleaseCom(footnotesObject);
        }
    }

    private static object InsertFootnote(dynamic document, JsonElement args)
    {
        var text = NormalizeForWord(GetRequiredString(args, "text"));
        var reference = GetOptionalNullableString(args, "reference");
        object? rangeObject = null;
        object? selectionObject = null;
        object? footnotesObject = null;
        object? footnoteObject = null;
        try
        {
            rangeObject = GetFootnoteInsertionPoint(
                (object)document,
                args,
                out selectionObject,
                out var location,
                out var position);
            dynamic range = rangeObject;
            range.Collapse(WdCollapseEnd);

            footnotesObject = document.Footnotes;
            dynamic footnotes = footnotesObject;
            footnoteObject = reference is null
                ? footnotes.Add(rangeObject, Type.Missing, text)
                : footnotes.Add(rangeObject, reference, text);
            var index = (int)footnotes.Count;
            WordPerformance.Repaginate(document);
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            return FinishEdit(document, args, "insert_footnote", new
            {
                footnote = index,
                location,
                position,
                page = FindPageForPosition((object)document, position, totalPages),
                automaticReference = reference is null,
                characters = text.Length,
            });
        }
        finally
        {
            ReleaseCom(footnoteObject);
            ReleaseCom(footnotesObject);
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object GetInsertionPoint(
        object documentObject,
        JsonElement args,
        string defaultLocation,
        out object? selectionObject,
        out string location,
        out int position)
    {
        dynamic document = documentObject;
        selectionObject = null;
        location = GetOptionalString(args, "location", defaultLocation).Trim().ToLowerInvariant();

        object? contentObject = null;
        object? paragraphsObject = null;
        object? paragraphObject = null;
        object? paragraphRangeObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var contentEnd = Math.Max(0, (int)content.End - 1);
            switch (location)
            {
                case "start":
                    position = 0;
                    return (object)document.Range(position, position);
                case "end":
                    position = contentEnd;
                    return (object)document.Range(position, position);
                case "selection":
                    selectionObject = GetDocumentSelection(document);
                    var selectionRange = (object)((dynamic)selectionObject).Range;
                    position = (int)((dynamic)selectionRange).End;
                    return selectionRange;
                case "position":
                    position = GetOptionalNullableInteger(args, "characterPosition", 0, contentEnd) ??
                               throw new ArgumentException("Dla location=position podaj characterPosition.");
                    return (object)document.Range(position, position);
                case "before-paragraph":
                case "after-paragraph":
                    paragraphsObject = document.Paragraphs;
                    dynamic paragraphs = paragraphsObject;
                    var paragraphCount = (int)paragraphs.Count;
                    var paragraphIndex = GetOptionalNullableInteger(args, "paragraph", 1, paragraphCount) ??
                                         throw new ArgumentException($"Dla location={location} podaj paragraph.");
                    paragraphObject = paragraphs.Item(paragraphIndex);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    dynamic paragraphRange = paragraphRangeObject;
                    position = location == "before-paragraph"
                        ? (int)paragraphRange.Start
                        : Math.Min(contentEnd, (int)paragraphRange.End);
                    return (object)document.Range(position, position);
                default:
                    throw new ArgumentException("location musi mieć wartość start, end, selection, position, before-paragraph albo after-paragraph.");
            }
        }
        finally
        {
            ReleaseCom(paragraphRangeObject);
            ReleaseCom(paragraphObject);
            ReleaseCom(paragraphsObject);
            ReleaseCom(contentObject);
        }
    }

    private static object GetFootnoteInsertionPoint(
        object documentObject,
        JsonElement args,
        out object? selectionObject,
        out string location,
        out int position)
    {
        dynamic document = documentObject;
        selectionObject = null;
        location = GetOptionalString(args, "location", "after-text").Trim().ToLowerInvariant();

        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var contentEnd = Math.Max(0, (int)content.End - 1);
            if (location == "selection")
            {
                selectionObject = GetDocumentSelection(document);
                var selectionRange = (object)((dynamic)selectionObject).Range;
                position = (int)((dynamic)selectionRange).End;
                return selectionRange;
            }
            if (location == "end")
            {
                position = contentEnd;
                return (object)document.Range(position, position);
            }
            if (location == "position")
            {
                position = GetOptionalNullableInteger(args, "characterPosition", 0, contentEnd) ??
                           throw new ArgumentException("Dla location=position podaj characterPosition.");
                return (object)document.Range(position, position);
            }
            if (location is not ("before-text" or "after-text"))
            {
                throw new ArgumentException("location musi mieć wartość selection, end, position, before-text albo after-text.");
            }

            var anchorText = NormalizeForWord(GetRequiredString(args, "anchorText"));
            if (anchorText.Length == 0) throw new ArgumentException("anchorText nie może być pusty.");
            var occurrence = GetOptionalInteger(args, "occurrence", 1, 1, 10_000);
            var matchCase = GetOptionalBoolean(args, "matchCase", true);
            // Plain-text offsets diverge from native positions after TOC/fields.
            var matches = FindNativeTextMatches(documentObject, anchorText, matchCase,
                wholeWord: false, maxMatches: occurrence, contextCharacters: 0, includePresentation: false);
            if (matches.Count < occurrence)
            {
                throw new InvalidOperationException($"Nie znaleziono wystąpienia {occurrence} tekstu kotwicy „{anchorText}”.");
            }
            var found = matches[occurrence - 1];
            position = location == "after-text" ? found.End : found.Start;
            return (object)document.Range(position, position);
        }
        finally
        {
            ReleaseCom(contentObject);
        }
    }

    private static int UpdateTablesOfContentsCore(dynamic tocs, int? tableIndex, bool pageNumbersOnly)
    {
        var count = (int)tocs.Count;
        if (count == 0)
        {
            throw new InvalidOperationException("Dokument nie zawiera spisu treści.");
        }
        if (tableIndex.HasValue && tableIndex.Value > count)
        {
            throw new ArgumentOutOfRangeException("table", $"Dokument zawiera {count} spisów treści.");
        }

        var first = tableIndex ?? 1;
        var last = tableIndex ?? count;
        var updated = 0;
        for (var index = first; index <= last; index++)
        {
            object? tocObject = null;
            try
            {
                tocObject = tocs.Item(index);
                dynamic toc = tocObject;
                if (!pageNumbersOnly) toc.Update();
                toc.UpdatePageNumbers();
                updated++;
            }
            finally
            {
                ReleaseCom(tocObject);
            }
        }
        return updated;
    }

    private static void ConfigureSectionPageNumbers(
        dynamic section,
        string location,
        int alignment,
        bool restart,
        int startAt,
        bool skipFirstPage,
        bool hasPreviousSection)
    {
        object? pageSetupObject = null;
        object? headersFootersObject = null;
        object? primaryObject = null;
        object? firstPageObject = null;
        object? evenPageObject = null;
        object? pageNumbersObject = null;
        object? evenPageNumbersObject = null;
        var operation = "read page setup";
        try
        {
            pageSetupObject = section.PageSetup;
            dynamic pageSetup = pageSetupObject;
            operation = "set DifferentFirstPageHeaderFooter";
            pageSetup.DifferentFirstPageHeaderFooter = skipFirstPage ? -1 : 0;
            operation = "read OddAndEvenPagesHeaderFooter";
            var oddAndEvenPages = Convert.ToBoolean(pageSetup.OddAndEvenPagesHeaderFooter);

            operation = "read header/footer variants";
            headersFootersObject = location == "header" ? section.Headers : section.Footers;
            dynamic headersFooters = headersFootersObject;
            primaryObject = headersFooters.Item(WdHeaderFooterPrimary);
            firstPageObject = headersFooters.Item(WdHeaderFooterFirstPage);
            evenPageObject = headersFooters.Item(WdHeaderFooterEvenPages);
            dynamic primary = primaryObject;
            dynamic firstPage = firstPageObject;
            dynamic evenPage = evenPageObject;
            operation = "unlink primary header/footer";
            EnsureIndependentHeaderFooter(primary, hasPreviousSection);
            if (skipFirstPage)
            {
                operation = "unlink first-page header/footer";
                EnsureIndependentHeaderFooter(firstPage, hasPreviousSection);
            }
            if (oddAndEvenPages)
            {
                operation = "unlink even-page header/footer";
                EnsureIndependentHeaderFooter(evenPage, hasPreviousSection);
            }
            operation = "clear primary page numbers";
            ClearPageNumbers(primary);
            if (skipFirstPage)
            {
                operation = "clear first-page page numbers";
                ClearPageNumbers(firstPage);
            }
            if (oddAndEvenPages)
            {
                operation = "clear even-page page numbers";
                ClearPageNumbers(evenPage);
            }

            operation = "configure primary page numbers";
            pageNumbersObject = primary.PageNumbers;
            dynamic pageNumbers = pageNumbersObject;
            pageNumbers.RestartNumberingAtSection = restart;
            pageNumbers.StartingNumber = restart && skipFirstPage ? Math.Max(0, startAt - 1) : startAt;
            pageNumbers.Add(alignment, !skipFirstPage);
            pageNumbers.RestartNumberingAtSection = restart;
            pageNumbers.StartingNumber = restart && skipFirstPage ? Math.Max(0, startAt - 1) : startAt;

            if (oddAndEvenPages)
            {
                operation = "configure even-page page numbers";
                evenPageNumbersObject = evenPage.PageNumbers;
                dynamic evenPageNumbers = evenPageNumbersObject;
                evenPageNumbers.RestartNumberingAtSection = restart;
                evenPageNumbers.StartingNumber = restart && skipFirstPage ? Math.Max(0, startAt - 1) : startAt;
                evenPageNumbers.Add(alignment, true);
                evenPageNumbers.RestartNumberingAtSection = restart;
                evenPageNumbers.StartingNumber = restart && skipFirstPage ? Math.Max(0, startAt - 1) : startAt;
            }
        }
        catch (COMException error)
        {
            throw new InvalidOperationException(
                $"Word odrzucił krok numeracji: {operation} (HRESULT 0x{error.HResult:X8}).", error);
        }
        finally
        {
            ReleaseCom(evenPageNumbersObject);
            ReleaseCom(pageNumbersObject);
            ReleaseCom(evenPageObject);
            ReleaseCom(firstPageObject);
            ReleaseCom(primaryObject);
            ReleaseCom(headersFootersObject);
            ReleaseCom(pageSetupObject);
        }
    }

    private static void ClearPageNumbersInSection(dynamic section, string location, bool hasPreviousSection)
    {
        object? headersFootersObject = null;
        try
        {
            headersFootersObject = location == "header" ? section.Headers : section.Footers;
            dynamic headersFooters = headersFootersObject;
            foreach (var index in new[] { WdHeaderFooterPrimary, WdHeaderFooterFirstPage, WdHeaderFooterEvenPages })
            {
                object? headerFooterObject = null;
                try
                {
                    headerFooterObject = headersFooters.Item(index);
                    dynamic headerFooter = headerFooterObject;
                    EnsureIndependentHeaderFooter(headerFooter, hasPreviousSection);
                    ClearPageNumbers(headerFooter);
                }
                finally
                {
                    ReleaseCom(headerFooterObject);
                }
            }
        }
        finally
        {
            ReleaseCom(headersFootersObject);
        }
    }

    private static void SetSectionPageNumberStart(
        dynamic sections,
        int sectionIndex,
        string location,
        int startAt,
        bool skipFirstPage)
    {
        object? sectionObject = null;
        object? headersFootersObject = null;
        object? primaryObject = null;
        object? pageNumbersObject = null;
        try
        {
            sectionObject = sections.Item(sectionIndex);
            dynamic section = sectionObject;
            headersFootersObject = location == "header" ? section.Headers : section.Footers;
            primaryObject = ((dynamic)headersFootersObject).Item(WdHeaderFooterPrimary);
            pageNumbersObject = ((dynamic)primaryObject).PageNumbers;
            dynamic pageNumbers = pageNumbersObject;
            pageNumbers.RestartNumberingAtSection = true;
            pageNumbers.StartingNumber = skipFirstPage ? Math.Max(0, startAt - 1) : startAt;
        }
        finally
        {
            ReleaseCom(pageNumbersObject);
            ReleaseCom(primaryObject);
            ReleaseCom(headersFootersObject);
            ReleaseCom(sectionObject);
        }
    }

    private static void LinkSectionPageNumbersToPrevious(dynamic section, string location)
    {
        object? pageSetupObject = null;
        object? headersFootersObject = null;
        try
        {
            pageSetupObject = section.PageSetup;
            ((dynamic)pageSetupObject).DifferentFirstPageHeaderFooter = 0;
            headersFootersObject = location == "header" ? section.Headers : section.Footers;
            dynamic headersFooters = headersFootersObject;
            foreach (var index in new[]
                     {
                         WdHeaderFooterPrimary,
                         WdHeaderFooterFirstPage,
                         WdHeaderFooterEvenPages,
                     })
            {
                object? headerFooterObject = null;
                try
                {
                    headerFooterObject = headersFooters.Item(index);
                    SetHeaderFooterLinkVerified((dynamic)headerFooterObject, linked: true);
                }
                finally
                {
                    ReleaseCom(headerFooterObject);
                }
            }
        }
        finally
        {
            ReleaseCom(headersFootersObject);
            ReleaseCom(pageSetupObject);
        }
    }

    private static void EnsureIndependentHeaderFooter(dynamic headerFooter, bool hasPreviousSection)
    {
        if (!hasPreviousSection) return;

        SetHeaderFooterLinkVerified(headerFooter, linked: false);
    }

    private static void SetHeaderFooterLinkVerified(dynamic headerFooter, bool linked)
    {
        var requested = linked ? -1 : 0;
        for (var attempt = 0; attempt < 3; attempt++)
        {
            try
            {
                headerFooter.LinkToPrevious = requested;
                if (Convert.ToBoolean(headerFooter.LinkToPrevious) == linked) return;
            }
            catch (COMException) when (attempt < 2)
            {
                // This property assignment is idempotent. Retry only after
                // verifying that Word did not apply it before reporting 4605;
                // never replay the enclosing page-number command.
                try
                {
                    if (Convert.ToBoolean(headerFooter.LinkToPrevious) == linked) return;
                }
                catch (COMException) { }
            }

            if (attempt < 2) Thread.Sleep(75 * (attempt + 1));
        }

        throw new InvalidOperationException(linked
            ? "Word nie połączył nagłówka lub stopki z poprzednią sekcją."
            : "Word nie odłączył nagłówka lub stopki od poprzedniej sekcji.");
    }

    private static PageNumberVerification VerifyPageNumberConfiguration(
        object documentObject,
        string location,
        bool enabled,
        int startSection,
        int startAt,
        bool skipFirstPage,
        bool clearEarlierSections)
    {
        dynamic document = documentObject;
        object? sectionsObject = null;
        try
        {
            sectionsObject = document.Sections;
            dynamic sections = sectionsObject;
            var sectionCount = (int)sections.Count;
            var earlierCleared = true;
            for (var index = 1; index <= sectionCount; index++)
            {
                object? sectionObject = null;
                object? headersFootersObject = null;
                object? pageSetupObject = null;
                try
                {
                    sectionObject = sections.Item(index);
                    dynamic section = sectionObject;
                    headersFootersObject = location == "header" ? section.Headers : section.Footers;
                    dynamic headersFooters = headersFootersObject;
                    var totalPageNumbers = 0;
                    foreach (var headerFooterIndex in new[]
                             {
                                 WdHeaderFooterPrimary,
                                 WdHeaderFooterFirstPage,
                                 WdHeaderFooterEvenPages,
                             })
                    {
                        object? headerFooterObject = null;
                        object? pageNumbersObject = null;
                        try
                        {
                            headerFooterObject = headersFooters.Item(headerFooterIndex);
                            pageNumbersObject = ((dynamic)headerFooterObject).PageNumbers;
                            totalPageNumbers += (int)((dynamic)pageNumbersObject).Count;
                        }
                        finally
                        {
                            ReleaseCom(pageNumbersObject);
                            ReleaseCom(headerFooterObject);
                        }
                    }

                    if (index < startSection)
                    {
                        if (clearEarlierSections && totalPageNumbers != 0)
                        {
                            earlierCleared = false;
                            throw new InvalidOperationException(
                                $"Sekcja {index} nadal zawiera pole numeru strony.");
                        }
                        continue;
                    }

                    if (!enabled)
                    {
                        if (totalPageNumbers != 0)
                        {
                            throw new InvalidOperationException(
                                $"Sekcja {index} nadal zawiera numer strony mimo wyłączenia numeracji.");
                        }
                        continue;
                    }

                    object? primaryObject = null;
                    object? primaryPageNumbersObject = null;
                    try
                    {
                        primaryObject = headersFooters.Item(WdHeaderFooterPrimary);
                        if (index == startSection && index > 1 &&
                            Convert.ToBoolean(((dynamic)primaryObject).LinkToPrevious))
                        {
                            throw new InvalidOperationException(
                                $"Stopka lub nagłówek sekcji {index} nadal jest połączony z poprzednią sekcją.");
                        }
                        primaryPageNumbersObject = ((dynamic)primaryObject).PageNumbers;
                        if ((int)((dynamic)primaryPageNumbersObject).Count < 1)
                        {
                            throw new InvalidOperationException(
                                $"Sekcja {index} nie zawiera oczekiwanego numeru strony.");
                        }
                        if (index == startSection &&
                            !Convert.ToBoolean(((dynamic)primaryPageNumbersObject).RestartNumberingAtSection))
                        {
                            throw new InvalidOperationException(
                                "Word nie włączył rozpoczęcia numeracji w wybranej sekcji.");
                        }
                    }
                    finally
                    {
                        ReleaseCom(primaryPageNumbersObject);
                        ReleaseCom(primaryObject);
                    }

                    pageSetupObject = section.PageSetup;
                    if (index == startSection &&
                        Convert.ToBoolean(((dynamic)pageSetupObject).DifferentFirstPageHeaderFooter) != skipFirstPage)
                    {
                        throw new InvalidOperationException(
                            "Word ustawił inną regułę pomijania pierwszej strony sekcji.");
                    }
                }
                finally
                {
                    ReleaseCom(pageSetupObject);
                    ReleaseCom(headersFootersObject);
                    ReleaseCom(sectionObject);
                }
            }

            int? adjustedStartNumber = null;
            if (enabled)
            {
                object? startSectionObject = null;
                object? sectionRangeObject = null;
                object? pageRangeObject = null;
                try
                {
                    startSectionObject = sections.Item(startSection);
                    sectionRangeObject = ((dynamic)startSectionObject).Range;
                    var start = (int)((dynamic)sectionRangeObject).Start;
                    pageRangeObject = document.Range(start, Math.Min(start + 1, (int)((dynamic)sectionRangeObject).End));
                    adjustedStartNumber = Convert.ToInt32(
                        ((dynamic)pageRangeObject).Information[WdActiveEndAdjustedPageNumber]);
                    var expected = skipFirstPage ? Math.Max(0, startAt - 1) : startAt;
                    if (adjustedStartNumber.Value != expected)
                    {
                        throw new InvalidOperationException(
                            $"Word rozpoczął numerację od {adjustedStartNumber.Value} zamiast {expected}.");
                    }
                }
                finally
                {
                    ReleaseCom(pageRangeObject);
                    ReleaseCom(sectionRangeObject);
                    ReleaseCom(startSectionObject);
                }
            }

            return new PageNumberVerification(earlierCleared, adjustedStartNumber);
        }
        finally
        {
            ReleaseCom(sectionsObject);
        }
    }

    private static void ClearPageNumbers(dynamic headerFooter)
    {
        object? pageNumbersObject = null;
        try
        {
            pageNumbersObject = headerFooter.PageNumbers;
            dynamic pageNumbers = pageNumbersObject;
            for (var index = (int)pageNumbers.Count; index >= 1; index--)
            {
                object? pageNumberObject = null;
                try
                {
                    pageNumberObject = pageNumbers.Item(index);
                    ((dynamic)pageNumberObject).Delete();
                }
                finally
                {
                    ReleaseCom(pageNumberObject);
                }
            }
        }
        finally
        {
            ReleaseCom(pageNumbersObject);
        }
    }

    private static bool HasPreviousSection(int sectionIndex) => sectionIndex > 1;

    private static int GetDocumentPageCount(object documentObject, bool includeFootnotes)
    {
        dynamic document = documentObject;
        object? content = null;
        try
        {
            content = document.Content;
            // wdNumberOfPagesInDocument counts the complete laid-out document,
            // including pages occupied by notes. Unlike ComputeStatistics it
            // does not update saved document statistics merely to read a count.
            return Math.Max(1, Convert.ToInt32(((dynamic)content).Information[4]));
        }
        finally { ReleaseCom(content); }
    }

    private static Dictionary<int, List<object>> GetFootnotesByPage(object documentObject, int totalPages)
    {
        dynamic document = documentObject;
        object? footnotesObject = null;
        var result = new Dictionary<int, List<object>>();
        try
        {
            footnotesObject = document.Footnotes;
            dynamic footnotes = footnotesObject;
            var count = (int)footnotes.Count;
            for (var index = 1; index <= count; index++)
            {
                object? footnoteObject = null;
                object? referenceRangeObject = null;
                object? noteRangeObject = null;
                try
                {
                    footnoteObject = footnotes.Item(index);
                    dynamic footnote = footnoteObject;
                    referenceRangeObject = footnote.Reference;
                    noteRangeObject = footnote.Range;
                    var position = (int)((dynamic)referenceRangeObject).Start;
                    var page = FindPageForPosition(documentObject, position, totalPages);
                    if (!result.TryGetValue(page, out var pageFootnotes))
                    {
                        pageFootnotes = new List<object>();
                        result.Add(page, pageFootnotes);
                    }
                    pageFootnotes.Add(new
                    {
                        footnote = index,
                        position,
                        reference = NormalizePageText((string)((dynamic)referenceRangeObject).Text),
                        text = NormalizePageText((string)((dynamic)noteRangeObject).Text),
                    });
                }
                finally
                {
                    ReleaseCom(noteRangeObject);
                    ReleaseCom(referenceRangeObject);
                    ReleaseCom(footnoteObject);
                }
            }
            return result;
        }
        finally
        {
            ReleaseCom(footnotesObject);
        }
    }

    private static int GetSectionCount(object documentObject)
    {
        dynamic document = documentObject;
        object? sectionsObject = null;
        try
        {
            sectionsObject = document.Sections;
            return (int)((dynamic)sectionsObject).Count;
        }
        finally
        {
            ReleaseCom(sectionsObject);
        }
    }

    private static object GetPageStart(object documentObject, int page)
    {
        dynamic document = documentObject;
        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            return (object)((dynamic)contentObject).GoTo(WdGoToPage, WdGoToAbsolute, page, Type.Missing);
        }
        finally
        {
            ReleaseCom(contentObject);
        }
    }

    private static int FindPageForPosition(object documentObject, int position, int totalPages)
    {
        var result = 1;
        for (var page = 2; page <= totalPages; page++)
        {
            object? pageRangeObject = null;
            try
            {
                pageRangeObject = GetPageStart(documentObject, page);
                var start = (int)((dynamic)pageRangeObject).Start;
                if (start > position) break;
                result = page;
            }
            finally
            {
                ReleaseCom(pageRangeObject);
            }
        }
        return result;
    }

    private static int FindTextOccurrence(string source, string value, int occurrence, bool matchCase)
    {
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var start = 0;
        for (var index = 1; index <= occurrence; index++)
        {
            var found = source.IndexOf(value, start, comparison);
            if (found < 0) return -1;
            if (index == occurrence) return found;
            start = found + value.Length;
        }
        return -1;
    }

    private static int BreakTypeId(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "page" => WdPageBreak,
            "section-next-page" => WdSectionBreakNextPage,
            "section-continuous" => WdSectionBreakContinuous,
            "section-even-page" => WdSectionBreakEvenPage,
            "section-odd-page" => WdSectionBreakOddPage,
            _ => throw new ArgumentException("type musi mieć wartość page, section-next-page, section-continuous, section-even-page albo section-odd-page."),
        };
    }

    private static int PageNumberAlignmentId(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "left" => 0,
            "center" => 1,
            "right" => 2,
            "inside" => 3,
            "outside" => 4,
            _ => throw new ArgumentException("alignment musi mieć wartość left, center, right, inside albo outside."),
        };
    }

    private static string NormalizePageText(string text)
    {
        return text.Replace('\r', '\n')
            .Replace('\v', '\n')
            .Replace("\f", string.Empty, StringComparison.Ordinal)
            .Replace("\a", string.Empty, StringComparison.Ordinal)
            .TrimEnd('\n');
    }
}

internal sealed record PageNumberVerification(
    bool EarlierSectionsCleared,
    int? AdjustedStartNumber);
