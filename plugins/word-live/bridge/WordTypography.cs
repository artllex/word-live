using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const string FlexibleLineBreakGuard = "\uFEFF";
    private const int WdMainTextStory = 1;
    private const int WdFootnotesStory = 2;
    private const int WdEndnotesStory = 3;
    private const int WdTextFrameStory = 5;
    private const int WdEvenPagesHeaderStory = 6;
    private const int WdPrimaryHeaderStory = 7;
    private const int WdEvenPagesFooterStory = 8;
    private const int WdPrimaryFooterStory = 9;
    private const int WdFirstPageHeaderStory = 10;
    private const int WdFirstPageFooterStory = 11;
    private const int WdActiveEndPageNumber = 3;
    private const int WdFirstCharacterLineNumber = 10;
    private static readonly int[] BodyTypographyStoryTypes =
    {
        WdMainTextStory,
        WdTextFrameStory,
    };

    private static readonly int[] NoteTypographyStoryTypes =
    {
        WdFootnotesStory,
        WdEndnotesStory,
    };

    private static readonly int[] HeaderFooterTypographyStoryTypes =
    {
        WdEvenPagesHeaderStory,
        WdPrimaryHeaderStory,
        WdEvenPagesFooterStory,
        WdPrimaryFooterStory,
        WdFirstPageHeaderStory,
        WdFirstPageFooterStory,
    };

    internal static bool RunTypographySelfTest()
    {
        const string sample = "A następnie w dokumencie ale nie zawsze prof. Jan, nr 5, 10 kg, 2026 r., 23 sierpnia, A. Nowak i Mieszko I. `for i in items` https://example.pl/a test@example.pl";
        var candidates = PolishNonbreakingSpaceEngine.FindCandidates(
            sample,
            Array.Empty<TextInterval>(),
            includeExtendedConjunctions: true);
        var detectedRules = candidates
            .Select(candidate => candidate.Rule)
            .ToHashSet(StringComparer.Ordinal);
        var technicalIntervals = PolishNonbreakingSpaceEngine.FindTechnicalIntervals(sample);

        return new[]
               {
                   "one-letter-word",
                   "extended-conjunction",
                   "title-or-reference",
                   "number-unit",
                   "year",
                   "date",
                   "initial",
                   "personal-ordinal",
               }.All(detectedRules.Contains) &&
               candidates.All(candidate => sample[candidate.SpaceIndex] == ' ') &&
               candidates.All(candidate => technicalIntervals.All(interval =>
                   candidate.SpaceIndex < interval.Start || candidate.SpaceIndex >= interval.End)) &&
               GetAuditStyleName(null) == string.Empty &&
               GetAuditStyleName("Code") == "Code" &&
               IsVisualLineBreak(1, 7, 1, 8) &&
               IsVisualLineBreak(1, 7, 2, 1) &&
               !IsVisualLineBreak(1, 7, 1, 7) &&
               IsNativeOneLetterCandidate(" ", "a ", "b") &&
               IsNativeOneLetterCandidate("(", "W ", "d") &&
               !IsNativeOneLetterCandidate("ł", "a ", "b") &&
               !IsNativeOneLetterCandidate(" ", "i ", ".") &&
               " " + FlexibleLineBreakGuard == " \uFEFF" &&
               !(" " + FlexibleLineBreakGuard).Contains('\u00A0');
    }

    private static object AuditPolishNonbreakingSpaces(dynamic document, JsonElement args)
    {
        WordPerformance.Repaginate(document);
        var scan = ScanPolishNonbreakingSpaces((object)document, args);
        return new
        {
            document = (string)document.Name,
            action = "audit_polish_nonbreaking_spaces",
            exampleOffset = scan.ExampleOffset,
            totalExamples = scan.TotalExamples,
            truncated = scan.ExamplesTruncated,
            nextExampleOffset = scan.NextExampleOffset,
            scan.Scope,
            compliant = scan.Total == 0,
            issues = scan.Total,
            scan.ByRule,
            scan.ByStory,
            scan.ProtectedRegions,
            scan.Examples,
            pages = GetDocumentPageCount((object)document, includeFootnotes: true),
            trueNonbreakingSpace = "U+00A0",
        };
    }

    private static object AuditPolishLineEndOrphans(dynamic document, JsonElement args)
    {
        WordPerformance.Repaginate(document);
        var scan = ScanPolishLineEndOrphans((object)document, args);
        return new
        {
            document = (string)document.Name,
            action = "audit_polish_line_end_orphans",
            exampleOffset = scan.ExampleOffset,
            totalExamples = scan.TotalExamples,
            truncated = scan.ExamplesTruncated,
            nextExampleOffset = scan.NextExampleOffset,
            scan.Scope,
            compliant = scan.Total == 0,
            actualLineEndOrphans = scan.Total,
            candidatesChecked = scan.CandidatesChecked,
            scan.ByRule,
            scan.ByStory,
            scan.ProtectedRegions,
            scan.Examples,
            pages = GetDocumentPageCount((object)document, includeFootnotes: true),
            layoutAware = true,
            readOnly = true,
        };
    }

    private static object FixPolishLineEndOrphans(dynamic document, JsonElement args)
    {
        var includeNotes = GetOptionalBoolean(args, "includeFootnotesEndnotes", false);
        var includeHeadersFooters = GetOptionalBoolean(args, "includeHeadersFooters", false);
        var maxPasses = GetOptionalInteger(args, "maxPasses", 8, 1, 12);
        var updateTablesOfContents = GetOptionalBoolean(args, "updateTablesOfContents", true);
        var shouldSave = GetOptionalBoolean(args, "save", true);
        var maxExamples = GetOptionalInteger(args, "maxExamples", 50, 0, 500);
        var scanArgs = new PolishLineEndOrphanScanOptions(
            IncludeFootnotesEndnotes: includeNotes,
            IncludeHeadersFooters: includeHeadersFooters,
            MaxExamples: maxExamples);

        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        var layoutPasses = 0;
        var replacements = 0;
        var tablesOfContentsUpdated = 0;

        try
        {
            WordPerformance.Repaginate(document);
            var pagesBefore = GetDocumentPageCount((object)document, includeFootnotes: true);
            var initial = ScanPolishLineEndOrphans((object)document, scanArgs);

            if (initial.Total == 0)
            {
                return new
                {
                    document = (string)document.Name,
                    action = "fix_polish_line_end_orphans",
                    scope = "document",
                    replacements = 0,
                    actualLineEndOrphansBefore = 0,
                    remainingIssues = 0,
                    pagesBefore,
                    pagesAfter = pagesBefore,
                    pageCountChanged = false,
                    layoutPasses = 0,
                    tablesOfContentsUpdated = 0,
                    saved = (bool)document.Saved,
                    visualSpace = "U+0020",
                    lineBreakControl = "U+FEFF ZERO WIDTH NO-BREAK SPACE (Word-compatible legacy control)",
                    zeroWidthNoBreakControlsInserted = 0,
                    usesU00A0 = false,
                    layoutAware = true,
                    atomicUndoRecord = true,
                    visualReviewRecommended = false,
                };
            }

            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: naprawa sierotek");
            undoRecordStarted = true;

            var current = initial;
            while (current.Total > 0 && layoutPasses < maxPasses)
            {
                if (current.RepairTargets.Count != current.Total)
                {
                    throw new InvalidOperationException(
                        "Audyt nie zwrócił jednoznacznej pozycji dla każdej sierotki. Zmian nie zastosowano.");
                }

                changesApplied = true;
                ApplyLineEndOrphanRepairs((object)document, current.RepairTargets);
                replacements += current.RepairTargets.Count;
                layoutPasses++;
                WordPerformance.Repaginate(document);
                current = ScanPolishLineEndOrphans((object)document, scanArgs);
            }

            if (current.Total > 0)
            {
                throw new InvalidOperationException(
                    $"Po {maxPasses} przebiegach pozostało {current.Total} sierotek. Zmiany zostaną wycofane.");
            }

            if (updateTablesOfContents)
            {
                tablesOfContentsUpdated = UpdateAllTablesOfContentsIfPresent((object)document);
                if (tablesOfContentsUpdated > 0)
                {
                    WordPerformance.Repaginate(document);
                    current = ScanPolishLineEndOrphans((object)document, scanArgs);
                    while (current.Total > 0 && layoutPasses < maxPasses)
                    {
                        if (current.RepairTargets.Count != current.Total)
                        {
                            throw new InvalidOperationException(
                                "Po aktualizacji spisu treści audyt nie zwrócił jednoznacznych pozycji. Zmiany zostaną wycofane.");
                        }

                        changesApplied = true;
                        ApplyLineEndOrphanRepairs((object)document, current.RepairTargets);
                        replacements += current.RepairTargets.Count;
                        layoutPasses++;
                        WordPerformance.Repaginate(document);
                        current = ScanPolishLineEndOrphans((object)document, scanArgs);
                    }
                }
            }

            WordPerformance.Repaginate(document);
            var final = ScanPolishLineEndOrphans((object)document, scanArgs);
            if (final.Total > 0)
            {
                throw new InvalidOperationException(
                    $"Kontrola końcowa nadal wykrywa {final.Total} sierotek. Zmiany zostaną wycofane.");
            }

            var pagesAfter = GetDocumentPageCount((object)document, includeFootnotes: true);
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoRecordStarted = false;

            if (shouldSave)
            {
                document.Save();
            }

            return new
            {
                document = (string)document.Name,
                action = "fix_polish_line_end_orphans",
                scope = "document",
                replacements,
                actualLineEndOrphansBefore = initial.Total,
                initial.ByStory,
                initial.ProtectedRegions,
                initial.Examples,
                remainingIssues = final.Total,
                remainingExamples = final.Examples,
                pagesBefore,
                pagesAfter,
                pageCountChanged = pagesBefore != pagesAfter,
                layoutPasses,
                tablesOfContentsUpdated,
                saved = (bool)document.Saved,
                visualSpace = "U+0020",
                lineBreakControl = "U+FEFF ZERO WIDTH NO-BREAK SPACE (Word-compatible legacy control)",
                zeroWidthNoBreakControlsInserted = replacements,
                usesU00A0 = false,
                layoutAware = true,
                atomicUndoRecord = true,
                visualReviewRecommended = replacements > 0 || pagesBefore != pagesAfter,
            };
        }
        catch (Exception error)
        {
            if (undoRecordStarted)
            {
                try { ((dynamic)undoRecordObject!).EndCustomRecord(); }
                catch { }
            }
            if (changesApplied)
            {
                try { document.Undo(1); }
                catch { }
            }
            throw new InvalidOperationException(
                "Naprawa sierotek nie przeszła kontroli bezpieczeństwa i została automatycznie wycofana. Dokumentu nie zapisano.",
                error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static TypographyScanSummary ScanPolishNonbreakingSpaces(
        object documentObject,
        JsonElement args)
    {
        dynamic document = documentObject;
        var scope = GetOptionalString(args, "scope", "document").Trim().ToLowerInvariant();
        if (scope is not ("document" or "selection"))
        {
            throw new ArgumentException("scope musi mieć wartość document albo selection.");
        }

        var includeExtendedConjunctions = GetOptionalBoolean(args, "includeExtendedConjunctions", true);
        var includeNotes = GetOptionalBoolean(args, "includeFootnotesEndnotes", true);
        var includeHeadersFooters = GetOptionalBoolean(args, "includeHeadersFooters", true);
        var maxExamples = GetOptionalInteger(args, "maxExamples", 50, 0, 500);
        var summary = new TypographyScanSummary(scope, maxExamples,
            GetOptionalInteger(args, "exampleOffset", 0, 0, int.MaxValue));
        var totalPages = GetDocumentPageCount(documentObject, includeFootnotes: true);

        if (scope == "selection")
        {
            object? selectionObject = null;
            object? rangeObject = null;
            try
            {
                selectionObject = GetDocumentSelection(document);
                rangeObject = ((dynamic)selectionObject).Range;
                var storyType = SafeStoryType(rangeObject, WdMainTextStory);
                ScanTypographyRange(
                    documentObject,
                    rangeObject,
                    storyType,
                    "selection",
                    includeExtendedConjunctions,
                    totalPages,
                    summary);
            }
            finally
            {
                ReleaseCom(rangeObject);
                ReleaseCom(selectionObject);
            }

            return summary;
        }

        var storyTypes = new List<int>(BodyTypographyStoryTypes);
        if (includeNotes) storyTypes.AddRange(NoteTypographyStoryTypes);
        if (includeHeadersFooters) storyTypes.AddRange(HeaderFooterTypographyStoryTypes);

        foreach (var storyType in storyTypes.Distinct())
        {
            object? rangeObject = TryGetFirstStoryRange(documentObject, storyType);
            var linkedRange = 0;
            while (rangeObject is not null && linkedRange < 1_000)
            {
                object? nextRangeObject = null;
                try
                {
                    linkedRange++;
                    ScanTypographyRange(
                        documentObject,
                        rangeObject,
                        storyType,
                        StoryName(storyType, linkedRange),
                        includeExtendedConjunctions,
                        totalPages,
                        summary);
                    try { nextRangeObject = ((dynamic)rangeObject).NextStoryRange; }
                    catch (COMException) { nextRangeObject = null; }
                }
                finally
                {
                    ReleaseCom(rangeObject);
                }

                rangeObject = nextRangeObject;
            }
        }

        return summary;
    }

    private static TypographyScanSummary ScanPolishLineEndOrphans(
        object documentObject,
        JsonElement args)
    {
        var scope = GetOptionalString(args, "scope", "document").Trim().ToLowerInvariant();
        if (scope is not ("document" or "selection"))
        {
            throw new ArgumentException("scope musi mieć wartość document albo selection.");
        }

        return ScanPolishLineEndOrphans(
            documentObject,
            scope,
            GetOptionalBoolean(args, "includeFootnotesEndnotes", true),
            GetOptionalBoolean(args, "includeHeadersFooters", true),
            GetOptionalInteger(args, "maxExamples", 50, 0, 500),
            GetOptionalInteger(args, "exampleOffset", 0, 0, int.MaxValue));
    }

    private static TypographyScanSummary ScanPolishLineEndOrphans(
        object documentObject,
        PolishLineEndOrphanScanOptions options) =>
        ScanPolishLineEndOrphans(
            documentObject,
            "document",
            options.IncludeFootnotesEndnotes,
            options.IncludeHeadersFooters,
            options.MaxExamples);

    private static TypographyScanSummary ScanPolishLineEndOrphans(
        object documentObject,
        string scope,
        bool includeNotes,
        bool includeHeadersFooters,
        int maxExamples, int exampleOffset = 0)
    {
        dynamic document = documentObject;
        var summary = new TypographyScanSummary(scope, maxExamples, exampleOffset);

        if (scope == "selection")
        {
            object? selectionObject = null;
            object? rangeObject = null;
            try
            {
                selectionObject = GetDocumentSelection(document);
                rangeObject = ((dynamic)selectionObject).Range;
                var storyType = SafeStoryType(rangeObject, WdMainTextStory);
                ScanLineEndOrphansRange(
                    documentObject,
                    rangeObject,
                    storyType,
                    1,
                    "selection",
                    summary);
            }
            finally
            {
                ReleaseCom(rangeObject);
                ReleaseCom(selectionObject);
            }

            return summary;
        }

        var storyTypes = new List<int>(BodyTypographyStoryTypes);
        if (includeNotes) storyTypes.AddRange(NoteTypographyStoryTypes);
        if (includeHeadersFooters) storyTypes.AddRange(HeaderFooterTypographyStoryTypes);

        foreach (var storyType in storyTypes.Distinct())
        {
            object? rangeObject = TryGetFirstStoryRange(documentObject, storyType);
            var linkedRange = 0;
            while (rangeObject is not null && linkedRange < 1_000)
            {
                object? nextRangeObject = null;
                try
                {
                    linkedRange++;
                    ScanLineEndOrphansRange(
                        documentObject,
                        rangeObject,
                        storyType,
                        linkedRange,
                        StoryName(storyType, linkedRange),
                        summary);
                    try { nextRangeObject = ((dynamic)rangeObject).NextStoryRange; }
                    catch (COMException) { nextRangeObject = null; }
                }
                finally
                {
                    ReleaseCom(rangeObject);
                }

                rangeObject = nextRangeObject;
            }
        }

        return summary;
    }

    private static void ScanTypographyRange(
        object documentObject,
        object rangeObject,
        int storyType,
        string storyName,
        bool includeExtendedConjunctions,
        int totalPages,
        TypographyScanSummary summary)
    {
        dynamic range = rangeObject;
        var text = (string)range.Text;
        if (string.IsNullOrEmpty(text)) return;

        var rangeStart = (int)range.Start;
        var protectedIntervals = GetProtectedIntervals(documentObject, rangeObject, storyType, text, rangeStart);
        var candidates = PolishNonbreakingSpaceEngine.FindCandidates(
            text,
            protectedIntervals,
            includeExtendedConjunctions);
        summary.ProtectedRegions += protectedIntervals.Count;
        if (candidates.Count == 0) return;

        summary.AddStory(storyName, candidates.Count);
        foreach (var candidate in candidates)
        {
            summary.AddRule(candidate.Rule, 1);
            var absolutePosition = rangeStart + candidate.SpaceIndex;
            int? page = storyType == WdMainTextStory
                ? FindPageForPosition(documentObject, absolutePosition, totalPages)
                : null;
            summary.AddExample(new TypographyIssue(
                candidate.Rule,
                storyName,
                page,
                null,
                absolutePosition,
                PolishNonbreakingSpaceEngine.Context(text, candidate.SpaceIndex)));
        }
    }

    private static void ScanLineEndOrphansRange(
        object documentObject,
        object rangeObject,
        int storyType,
        int linkedRange,
        string storyName,
        TypographyScanSummary summary)
    {
        dynamic range = rangeObject;
        var rangeStart = (int)range.Start;
        var rangeEnd = (int)range.End;
        if (rangeEnd <= rangeStart) return;

        // Range.Text is not position-compatible with Word's native story offsets when the
        // story contains field codes/results (for example an automatic TOC). Find the
        // candidates inside the live Word Range instead, so every reported position is the
        // position whose physical page and visual line are actually inspected.
        var protectedIntervals = GetNativeProtectedIntervals(
            documentObject,
            rangeObject,
            storyType,
            rangeStart,
            rangeEnd);
        var candidates = FindNativeOneLetterCandidates(
            rangeObject,
            rangeStart,
            rangeEnd,
            protectedIntervals);
        summary.ProtectedRegions += protectedIntervals.Count;
        summary.CandidatesChecked += candidates.Count;

        foreach (var candidate in candidates)
        {
            var boundary = GetVisualBoundary(
                rangeObject,
                candidate.LetterPosition,
                candidate.FollowingPosition);
            if (!boundary.IsLineBreak) continue;

            summary.AddRule("one-letter-line-end-orphan", 1);
            summary.AddStory(storyName, 1);
            summary.RepairTargets.Add(new TypographyRepairTarget(
                storyType,
                linkedRange,
                candidate.SpacePosition));
            summary.AddExample(new TypographyIssue(
                "one-letter-line-end-orphan",
                storyName,
                boundary.LeftPage,
                boundary.LeftLine,
                candidate.SpacePosition,
                GetNativeContext(rangeObject, candidate.SpacePosition)));
        }
    }

    private static IReadOnlyList<NativeOneLetterCandidate> FindNativeOneLetterCandidates(
        object parentRangeObject,
        int rangeStart,
        int rangeEnd,
        IReadOnlyList<TextInterval> protectedIntervals)
    {
        var candidates = new List<NativeOneLetterCandidate>();
        var cursor = rangeStart;
        foreach (var interval in protectedIntervals)
        {
            if (interval.Start > cursor)
            {
                AddNativeOneLetterCandidatesFromPlainSegment(
                    parentRangeObject,
                    cursor,
                    interval.Start,
                    rangeStart,
                    rangeEnd,
                    candidates);
            }
            cursor = Math.Max(cursor, interval.End);
        }
        if (cursor < rangeEnd)
        {
            AddNativeOneLetterCandidatesFromPlainSegment(
                parentRangeObject,
                cursor,
                rangeEnd,
                rangeStart,
                rangeEnd,
                candidates);
        }

        return candidates;
    }

    private static void AddNativeOneLetterCandidatesFromPlainSegment(
        object parentRangeObject,
        int segmentStart,
        int segmentEnd,
        int parentStart,
        int parentEnd,
        ICollection<NativeOneLetterCandidate> candidates)
    {
        if (segmentEnd <= segmentStart) return;

        object? segmentRangeObject = null;
        try
        {
            segmentRangeObject = ((dynamic)parentRangeObject).Duplicate;
            dynamic segmentRange = segmentRangeObject;
            segmentRange.SetRange(segmentStart, segmentEnd);
            string text = Convert.ToString((object?)segmentRange.Text) ?? string.Empty;

            if (text.Length != segmentEnd - segmentStart)
            {
                // End-of-cell markers, tracked revisions and a few other native Word
                // structures can return more than one textual character for a single
                // native position. Isolate the small ambiguous area and inspect its
                // positions individually instead of abandoning the complete document.
                if (segmentEnd - segmentStart > 256)
                {
                    var middle = segmentStart + ((segmentEnd - segmentStart) / 2);
                    AddNativeOneLetterCandidatesFromPlainSegment(
                        parentRangeObject,
                        segmentStart,
                        Math.Min(segmentEnd, middle + 2),
                        parentStart,
                        parentEnd,
                        candidates);
                    AddNativeOneLetterCandidatesFromPlainSegment(
                        parentRangeObject,
                        Math.Max(segmentStart, middle - 2),
                        segmentEnd,
                        parentStart,
                        parentEnd,
                        candidates);
                }
                else
                {
                    AddNativeOneLetterCandidatesByPosition(
                        parentRangeObject,
                        segmentStart,
                        segmentEnd,
                        candidates);
                }
                return;
            }

            var segmentCandidates = PolishNonbreakingSpaceEngine.FindCandidates(
                    text,
                    Array.Empty<TextInterval>(),
                    includeExtendedConjunctions: false)
                .Where(candidate => candidate.Rule == "one-letter-word");

            foreach (var candidate in segmentCandidates)
            {
                var spacePosition = segmentStart + candidate.SpaceIndex;
                var letterPosition = spacePosition - 1;
                var followingPosition = spacePosition + 1;
                if (letterPosition < parentStart || followingPosition >= parentEnd) continue;

                var previous = letterPosition > parentStart
                    ? GetNativeCharacter(parentRangeObject, letterPosition - 1)
                    : string.Empty;
                var matchText = GetNativeCharacter(parentRangeObject, letterPosition) +
                                GetNativeCharacter(parentRangeObject, spacePosition);
                var following = GetNativeCharacter(parentRangeObject, followingPosition);
                if (!IsNativeOneLetterCandidate(previous, matchText, following)) continue;

                AddNativeOneLetterCandidate(
                    candidates,
                    letterPosition,
                    spacePosition,
                    followingPosition);
            }
        }
        finally
        {
            ReleaseCom(segmentRangeObject);
        }
    }

    private static bool IsNativeOneLetterCandidate(string previous, string matchText, string following)
    {
        if (matchText.Length != 2 || matchText[1] != ' ' || following.Length == 0) return false;
        if ("aAiIoOuUwWzZ".IndexOf(matchText[0], StringComparison.Ordinal) < 0) return false;
        if (previous.Length > 0 && IsAuditWordCharacter(previous[0])) return false;
        return IsAuditWordCharacter(following[0]) || following[0] == '§';
    }

    private static bool IsAuditWordCharacter(char value) => char.IsLetterOrDigit(value) || value == '_';

    private static void ApplyLineEndOrphanRepairs(
        object documentObject,
        IReadOnlyList<TypographyRepairTarget> repairs)
    {
        foreach (var group in repairs
                     .GroupBy(item => (item.StoryType, item.LinkedRange))
                     .OrderBy(item => item.Key.StoryType)
                     .ThenBy(item => item.Key.LinkedRange))
        {
            object? storyRangeObject = null;
            try
            {
                storyRangeObject = GetLinkedStoryRange(documentObject, group.Key.StoryType, group.Key.LinkedRange)
                    ?? throw new InvalidOperationException(
                        "Nie można ponownie odnaleźć fragmentu dokumentu przed naprawą sierotki.");

                foreach (var repair in group.OrderByDescending(item => item.Position))
                {
                    object? replacementRangeObject = null;
                    try
                    {
                        replacementRangeObject = ((dynamic)storyRangeObject).Duplicate;
                        dynamic replacementRange = replacementRangeObject;
                        replacementRange.SetRange(repair.Position, repair.Position + 1);
                        var actual = Convert.ToString(replacementRange.Text) ?? string.Empty;
                        if (!string.Equals(actual, " ", StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException(
                                $"Kontrola pozycji {repair.Position} nie znalazła oczekiwanej zwykłej spacji. Dokument nie zostanie zapisany.");
                        }

                        // Keep the visible, justifiable U+0020 space. U+FEFF is an invisible
                        // Word-compatible line-break guard placed immediately after it.
                        replacementRange.Text = " " + FlexibleLineBreakGuard;
                    }
                    finally
                    {
                        ReleaseCom(replacementRangeObject);
                    }
                }
            }
            finally
            {
                ReleaseCom(storyRangeObject);
            }
        }
    }

    private static void AddNativeOneLetterCandidatesByPosition(
        object parentRangeObject,
        int segmentStart,
        int segmentEnd,
        ICollection<NativeOneLetterCandidate> candidates)
    {
        if (segmentEnd - segmentStart < 3) return;
        var nativeCharacters = new string[segmentEnd - segmentStart];
        for (var index = 0; index < nativeCharacters.Length; index++)
        {
            nativeCharacters[index] = GetNativeCharacter(parentRangeObject, segmentStart + index);
        }

        for (var index = 0; index + 2 < nativeCharacters.Length; index++)
        {
            var previous = index > 0 ? nativeCharacters[index - 1] : string.Empty;
            var matchText = nativeCharacters[index] + nativeCharacters[index + 1];
            var following = nativeCharacters[index + 2];
            if (!IsNativeOneLetterCandidate(previous, matchText, following)) continue;
            AddNativeOneLetterCandidate(
                candidates,
                segmentStart + index,
                segmentStart + index + 1,
                segmentStart + index + 2);
        }
    }

    private static void AddNativeOneLetterCandidate(
        ICollection<NativeOneLetterCandidate> candidates,
        int letterPosition,
        int spacePosition,
        int followingPosition)
    {
        if (candidates.Any(item => item.SpacePosition == spacePosition)) return;
        candidates.Add(new NativeOneLetterCandidate(letterPosition, spacePosition, followingPosition));
    }

    private static object? GetLinkedStoryRange(object documentObject, int storyType, int linkedRange)
    {
        object? current = TryGetFirstStoryRange(documentObject, storyType);
        for (var index = 1; current is not null && index < linkedRange; index++)
        {
            object? next = null;
            try { next = ((dynamic)current).NextStoryRange; }
            catch (COMException) { next = null; }
            ReleaseCom(current);
            current = next;
        }
        return current;
    }

    private static int UpdateAllTablesOfContentsIfPresent(object documentObject)
    {
        object? tablesOfContentsObject = null;
        try
        {
            tablesOfContentsObject = ((dynamic)documentObject).TablesOfContents;
            dynamic tablesOfContents = tablesOfContentsObject;
            return (int)tablesOfContents.Count == 0
                ? 0
                : UpdateTablesOfContentsCore(tablesOfContents, tableIndex: null, pageNumbersOnly: false);
        }
        finally
        {
            ReleaseCom(tablesOfContentsObject);
        }
    }

    private static string GetNativeCharacter(object parentRangeObject, int position)
    {
        object? characterRangeObject = null;
        try
        {
            characterRangeObject = ((dynamic)parentRangeObject).Duplicate;
            dynamic characterRange = characterRangeObject;
            characterRange.SetRange(position, position + 1);
            return Convert.ToString(characterRange.Text) ?? string.Empty;
        }
        finally
        {
            ReleaseCom(characterRangeObject);
        }
    }

    private static string GetNativeContext(object parentRangeObject, int position)
    {
        object? contextRangeObject = null;
        try
        {
            dynamic parentRange = parentRangeObject;
            var start = Math.Max((int)parentRange.Start, position - 35);
            var end = Math.Min((int)parentRange.End, position + 36);
            contextRangeObject = parentRange.Duplicate;
            dynamic contextRange = contextRangeObject;
            contextRange.SetRange(start, end);
            return (Convert.ToString(contextRange.Text) ?? string.Empty)
                .Replace('\r', ' ')
                .Replace('\n', ' ')
                .Replace('\a', '|');
        }
        finally
        {
            ReleaseCom(contextRangeObject);
        }
    }

    private static IReadOnlyList<TextInterval> GetNativeProtectedIntervals(
        object documentObject,
        object rangeObject,
        int storyType,
        int rangeStart,
        int rangeEnd)
    {
        var intervals = new List<TextInterval>();
        AddNativeFieldIntervals(rangeObject, rangeStart, rangeEnd, intervals);
        AddNativeHyperlinkIntervals(rangeObject, rangeStart, rangeEnd, intervals);
        AddNativeEquationIntervals(rangeObject, rangeStart, rangeEnd, intervals);
        AddNativeCodeParagraphIntervals(rangeObject, rangeStart, rangeEnd, intervals);
        if (storyType == WdMainTextStory)
        {
            AddNativeTableOfContentsIntervals(documentObject, rangeStart, rangeEnd, intervals);
        }
        var structuralIntervals = MergeNativeIntervals(intervals, rangeStart, rangeEnd);
        AddNativeTechnicalIntervals(
            rangeObject,
            rangeStart,
            rangeEnd,
            structuralIntervals,
            intervals);
        return MergeNativeIntervals(intervals, rangeStart, rangeEnd);
    }

    private static void AddNativeTechnicalIntervals(
        object parentRangeObject,
        int rangeStart,
        int rangeEnd,
        IReadOnlyList<TextInterval> structuralIntervals,
        ICollection<TextInterval> intervals)
    {
        var cursor = rangeStart;
        foreach (var interval in structuralIntervals)
        {
            if (interval.Start > cursor)
            {
                AddNativeTechnicalIntervalsFromPlainSegment(
                    parentRangeObject,
                    cursor,
                    interval.Start,
                    intervals);
            }
            cursor = Math.Max(cursor, interval.End);
        }
        if (cursor < rangeEnd)
        {
            AddNativeTechnicalIntervalsFromPlainSegment(
                parentRangeObject,
                cursor,
                rangeEnd,
                intervals);
        }
    }

    private static void AddNativeTechnicalIntervalsFromPlainSegment(
        object parentRangeObject,
        int segmentStart,
        int segmentEnd,
        ICollection<TextInterval> intervals)
    {
        object? segmentRangeObject = null;
        try
        {
            segmentRangeObject = ((dynamic)parentRangeObject).Duplicate;
            dynamic segmentRange = segmentRangeObject;
            segmentRange.SetRange(segmentStart, segmentEnd);
            var text = Convert.ToString(segmentRange.Text) ?? string.Empty;
            foreach (var interval in PolishNonbreakingSpaceEngine.FindTechnicalIntervals(text))
            {
                intervals.Add(new TextInterval(
                    segmentStart + interval.Start,
                    segmentStart + interval.End));
            }
        }
        finally
        {
            ReleaseCom(segmentRangeObject);
        }
    }

    private static void AddNativeFieldIntervals(
        object rangeObject,
        int rangeStart,
        int rangeEnd,
        ICollection<TextInterval> intervals)
    {
        object? fieldsObject = null;
        try
        {
            fieldsObject = ((dynamic)rangeObject).Fields;
            dynamic fields = fieldsObject;
            for (var index = 1; index <= (int)fields.Count; index++)
            {
                object? fieldObject = null;
                object? codeObject = null;
                object? resultObject = null;
                try
                {
                    fieldObject = fields.Item(index);
                    dynamic field = fieldObject;
                    var fieldStart = rangeEnd;
                    var fieldEnd = rangeStart;
                    try
                    {
                        codeObject = field.Code;
                        AddNativeInterval(codeObject, rangeStart, rangeEnd, intervals);
                        dynamic codeRange = codeObject;
                        fieldStart = Math.Min(fieldStart, (int)codeRange.Start - 1);
                        fieldEnd = Math.Max(fieldEnd, (int)codeRange.End);
                    }
                    catch (COMException) { }
                    try
                    {
                        resultObject = field.Result;
                        AddNativeInterval(resultObject, rangeStart, rangeEnd, intervals);
                        dynamic resultRange = resultObject;
                        fieldStart = Math.Min(fieldStart, (int)resultRange.Start);
                        fieldEnd = Math.Max(fieldEnd, (int)resultRange.End + 1);
                    }
                    catch (COMException) { }
                    if (fieldEnd > fieldStart)
                    {
                        intervals.Add(new TextInterval(
                            Math.Max(rangeStart, fieldStart),
                            Math.Min(rangeEnd, fieldEnd)));
                    }
                }
                finally
                {
                    ReleaseCom(resultObject);
                    ReleaseCom(codeObject);
                    ReleaseCom(fieldObject);
                }
            }
        }
        catch (COMException)
        {
            // Some story types do not expose fields.
        }
        finally
        {
            ReleaseCom(fieldsObject);
        }
    }

    private static void AddNativeHyperlinkIntervals(
        object rangeObject,
        int rangeStart,
        int rangeEnd,
        ICollection<TextInterval> intervals)
    {
        object? hyperlinksObject = null;
        try
        {
            hyperlinksObject = ((dynamic)rangeObject).Hyperlinks;
            dynamic hyperlinks = hyperlinksObject;
            for (var index = 1; index <= (int)hyperlinks.Count; index++)
            {
                object? hyperlinkObject = null;
                object? hyperlinkRangeObject = null;
                try
                {
                    hyperlinkObject = hyperlinks.Item(index);
                    hyperlinkRangeObject = ((dynamic)hyperlinkObject).Range;
                    AddNativeInterval(hyperlinkRangeObject, rangeStart, rangeEnd, intervals);
                }
                finally
                {
                    ReleaseCom(hyperlinkRangeObject);
                    ReleaseCom(hyperlinkObject);
                }
            }
        }
        catch (COMException)
        {
            // Hyperlinks are optional in a story range.
        }
        finally
        {
            ReleaseCom(hyperlinksObject);
        }
    }

    private static void AddNativeEquationIntervals(
        object rangeObject,
        int rangeStart,
        int rangeEnd,
        ICollection<TextInterval> intervals)
    {
        object? equationsObject = null;
        try
        {
            equationsObject = ((dynamic)rangeObject).OMaths;
            dynamic equations = equationsObject;
            for (var index = 1; index <= (int)equations.Count; index++)
            {
                object? equationObject = null;
                object? equationRangeObject = null;
                try
                {
                    equationObject = equations.Item(index);
                    equationRangeObject = ((dynamic)equationObject).Range;
                    AddNativeInterval(equationRangeObject, rangeStart, rangeEnd, intervals);
                }
                finally
                {
                    ReleaseCom(equationRangeObject);
                    ReleaseCom(equationObject);
                }
            }
        }
        catch (COMException)
        {
            // Equations are optional in a story range.
        }
        finally
        {
            ReleaseCom(equationsObject);
        }
    }

    private static void AddNativeCodeParagraphIntervals(
        object rangeObject,
        int rangeStart,
        int rangeEnd,
        ICollection<TextInterval> intervals)
    {
        object? paragraphsObject = null;
        try
        {
            paragraphsObject = ((dynamic)rangeObject).Paragraphs;
            dynamic paragraphs = paragraphsObject;
            for (var index = 1; index <= (int)paragraphs.Count; index++)
            {
                object? paragraphObject = null;
                object? paragraphRangeObject = null;
                try
                {
                    paragraphObject = paragraphs.Item(index);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    if (IsCodeLikeRange(paragraphRangeObject))
                    {
                        AddNativeInterval(paragraphRangeObject, rangeStart, rangeEnd, intervals);
                    }
                }
                finally
                {
                    ReleaseCom(paragraphRangeObject);
                    ReleaseCom(paragraphObject);
                }
            }
        }
        catch (COMException)
        {
            // Empty or special stories may not expose paragraphs.
        }
        finally
        {
            ReleaseCom(paragraphsObject);
        }
    }

    private static void AddNativeTableOfContentsIntervals(
        object documentObject,
        int rangeStart,
        int rangeEnd,
        ICollection<TextInterval> intervals)
    {
        object? tablesOfContentsObject = null;
        try
        {
            tablesOfContentsObject = ((dynamic)documentObject).TablesOfContents;
            dynamic tablesOfContents = tablesOfContentsObject;
            for (var index = 1; index <= (int)tablesOfContents.Count; index++)
            {
                object? tableOfContentsObject = null;
                object? tocRangeObject = null;
                try
                {
                    tableOfContentsObject = tablesOfContents.Item(index);
                    tocRangeObject = ((dynamic)tableOfContentsObject).Range;
                    AddNativeInterval(tocRangeObject, rangeStart, rangeEnd, intervals);
                }
                finally
                {
                    ReleaseCom(tocRangeObject);
                    ReleaseCom(tableOfContentsObject);
                }
            }
        }
        catch (COMException)
        {
            // A document without a TOC has nothing to protect.
        }
        finally
        {
            ReleaseCom(tablesOfContentsObject);
        }
    }

    private static void AddNativeInterval(
        object? sourceRangeObject,
        int rangeStart,
        int rangeEnd,
        ICollection<TextInterval> intervals)
    {
        if (sourceRangeObject is null) return;
        dynamic sourceRange = sourceRangeObject;
        var start = Math.Max(rangeStart, (int)sourceRange.Start);
        var end = Math.Min(rangeEnd, (int)sourceRange.End);
        if (end > start) intervals.Add(new TextInterval(start, end));
    }

    private static IReadOnlyList<TextInterval> MergeNativeIntervals(
        IEnumerable<TextInterval> intervals,
        int rangeStart,
        int rangeEnd)
    {
        var ordered = intervals
            .Select(interval => new TextInterval(
                Math.Clamp(interval.Start, rangeStart, rangeEnd),
                Math.Clamp(interval.End, rangeStart, rangeEnd)))
            .Where(interval => interval.End > interval.Start)
            .OrderBy(interval => interval.Start)
            .ThenBy(interval => interval.End)
            .ToArray();
        if (ordered.Length == 0) return Array.Empty<TextInterval>();

        var merged = new List<TextInterval> { ordered[0] };
        for (var index = 1; index < ordered.Length; index++)
        {
            var previous = merged[^1];
            var current = ordered[index];
            if (current.Start <= previous.End)
            {
                merged[^1] = new TextInterval(previous.Start, Math.Max(previous.End, current.End));
            }
            else
            {
                merged.Add(current);
            }
        }
        return merged;
    }

    private static bool IsNativePositionProtected(int position, IReadOnlyList<TextInterval> intervals)
    {
        var low = 0;
        var high = intervals.Count - 1;
        while (low <= high)
        {
            var middle = low + ((high - low) / 2);
            var interval = intervals[middle];
            if (position < interval.Start) high = middle - 1;
            else if (position >= interval.End) low = middle + 1;
            else return true;
        }
        return false;
    }

    private static VisualBoundary GetVisualBoundary(
        object parentRangeObject,
        int leftPosition,
        int rightPosition)
    {
        object? leftRangeObject = null;
        object? rightRangeObject = null;
        try
        {
            leftRangeObject = ((dynamic)parentRangeObject).Duplicate;
            rightRangeObject = ((dynamic)parentRangeObject).Duplicate;
            dynamic leftRange = leftRangeObject;
            dynamic rightRange = rightRangeObject;
            leftRange.SetRange(leftPosition, leftPosition + 1);
            rightRange.SetRange(rightPosition, rightPosition + 1);

            var leftPage = Convert.ToInt32(leftRange.Information[WdActiveEndPageNumber]);
            var rightPage = Convert.ToInt32(rightRange.Information[WdActiveEndPageNumber]);
            var leftLine = Convert.ToInt32(leftRange.Information[WdFirstCharacterLineNumber]);
            var rightLine = Convert.ToInt32(rightRange.Information[WdFirstCharacterLineNumber]);
            return new VisualBoundary(
                leftPage,
                leftLine,
                rightPage,
                rightLine,
                IsVisualLineBreak(leftPage, leftLine, rightPage, rightLine));
        }
        catch (Exception error) when (error is COMException or InvalidCastException or FormatException)
        {
            throw new InvalidOperationException(
                "Word nie udostępnił informacji o rzeczywistych wierszach. Przełącz dokument do widoku Układ wydruku i spróbuj ponownie.",
                error);
        }
        finally
        {
            ReleaseCom(rightRangeObject);
            ReleaseCom(leftRangeObject);
        }
    }

    private static bool IsVisualLineBreak(
        int leftPage,
        int leftLine,
        int rightPage,
        int rightLine) =>
        leftPage != rightPage || leftLine != rightLine;

    private static IReadOnlyList<TextInterval> GetProtectedIntervals(
        object documentObject,
        object rangeObject,
        int storyType,
        string text,
        int rangeStart)
    {
        var intervals = new List<TextInterval>();
        intervals.AddRange(PolishNonbreakingSpaceEngine.FindTechnicalIntervals(text));
        AddFieldIntervals(rangeObject, rangeStart, intervals);
        AddHyperlinkIntervals(rangeObject, rangeStart, intervals);
        AddEquationIntervals(rangeObject, rangeStart, intervals);
        AddCodeParagraphIntervals(rangeObject, rangeStart, intervals);
        if (storyType == WdMainTextStory)
        {
            AddTableOfContentsIntervals(documentObject, rangeStart, text.Length, intervals);
        }
        return PolishNonbreakingSpaceEngine.MergeIntervals(intervals, text.Length);
    }

    private static void AddFieldIntervals(object rangeObject, int rangeStart, ICollection<TextInterval> intervals)
    {
        object? fieldsObject = null;
        try
        {
            fieldsObject = ((dynamic)rangeObject).Fields;
            dynamic fields = fieldsObject;
            for (var index = 1; index <= (int)fields.Count; index++)
            {
                object? fieldObject = null;
                object? codeObject = null;
                object? resultObject = null;
                try
                {
                    fieldObject = fields.Item(index);
                    dynamic field = fieldObject;
                    try
                    {
                        codeObject = field.Code;
                        AddRelativeInterval(codeObject, rangeStart, intervals);
                    }
                    catch (COMException) { }
                    try
                    {
                        resultObject = field.Result;
                        AddRelativeInterval(resultObject, rangeStart, intervals);
                    }
                    catch (COMException) { }
                }
                finally
                {
                    ReleaseCom(resultObject);
                    ReleaseCom(codeObject);
                    ReleaseCom(fieldObject);
                }
            }
        }
        catch (COMException)
        {
            // Some story types do not expose fields.
        }
        finally
        {
            ReleaseCom(fieldsObject);
        }
    }

    private static void AddHyperlinkIntervals(object rangeObject, int rangeStart, ICollection<TextInterval> intervals)
    {
        object? hyperlinksObject = null;
        try
        {
            hyperlinksObject = ((dynamic)rangeObject).Hyperlinks;
            dynamic hyperlinks = hyperlinksObject;
            for (var index = 1; index <= (int)hyperlinks.Count; index++)
            {
                object? hyperlinkObject = null;
                object? hyperlinkRangeObject = null;
                try
                {
                    hyperlinkObject = hyperlinks.Item(index);
                    hyperlinkRangeObject = ((dynamic)hyperlinkObject).Range;
                    AddRelativeInterval(hyperlinkRangeObject, rangeStart, intervals);
                }
                finally
                {
                    ReleaseCom(hyperlinkRangeObject);
                    ReleaseCom(hyperlinkObject);
                }
            }
        }
        catch (COMException)
        {
            // Hyperlinks are optional in a story range.
        }
        finally
        {
            ReleaseCom(hyperlinksObject);
        }
    }

    private static void AddEquationIntervals(object rangeObject, int rangeStart, ICollection<TextInterval> intervals)
    {
        object? equationsObject = null;
        try
        {
            equationsObject = ((dynamic)rangeObject).OMaths;
            dynamic equations = equationsObject;
            for (var index = 1; index <= (int)equations.Count; index++)
            {
                object? equationObject = null;
                object? equationRangeObject = null;
                try
                {
                    equationObject = equations.Item(index);
                    equationRangeObject = ((dynamic)equationObject).Range;
                    AddRelativeInterval(equationRangeObject, rangeStart, intervals);
                }
                finally
                {
                    ReleaseCom(equationRangeObject);
                    ReleaseCom(equationObject);
                }
            }
        }
        catch (COMException)
        {
            // Equations are optional in a story range.
        }
        finally
        {
            ReleaseCom(equationsObject);
        }
    }

    private static void AddCodeParagraphIntervals(object rangeObject, int rangeStart, ICollection<TextInterval> intervals)
    {
        object? paragraphsObject = null;
        try
        {
            paragraphsObject = ((dynamic)rangeObject).Paragraphs;
            dynamic paragraphs = paragraphsObject;
            for (var index = 1; index <= (int)paragraphs.Count; index++)
            {
                object? paragraphObject = null;
                object? paragraphRangeObject = null;
                try
                {
                    paragraphObject = paragraphs.Item(index);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    if (IsCodeLikeRange(paragraphRangeObject))
                    {
                        AddRelativeInterval(paragraphRangeObject, rangeStart, intervals);
                    }
                }
                finally
                {
                    ReleaseCom(paragraphRangeObject);
                    ReleaseCom(paragraphObject);
                }
            }
        }
        catch (COMException)
        {
            // Empty or special stories may not expose paragraphs.
        }
        finally
        {
            ReleaseCom(paragraphsObject);
        }
    }

    private static void AddTableOfContentsIntervals(
        object documentObject,
        int rangeStart,
        int rangeLength,
        ICollection<TextInterval> intervals)
    {
        object? tablesOfContentsObject = null;
        try
        {
            tablesOfContentsObject = ((dynamic)documentObject).TablesOfContents;
            dynamic tablesOfContents = tablesOfContentsObject;
            for (var index = 1; index <= (int)tablesOfContents.Count; index++)
            {
                object? tableOfContentsObject = null;
                object? tocRangeObject = null;
                try
                {
                    tableOfContentsObject = tablesOfContents.Item(index);
                    tocRangeObject = ((dynamic)tableOfContentsObject).Range;
                    dynamic tocRange = tocRangeObject;
                    var localStart = Math.Max(0, (int)tocRange.Start - rangeStart);
                    var localEnd = Math.Min(rangeLength, (int)tocRange.End - rangeStart);
                    if (localEnd > localStart) intervals.Add(new TextInterval(localStart, localEnd));
                }
                finally
                {
                    ReleaseCom(tocRangeObject);
                    ReleaseCom(tableOfContentsObject);
                }
            }
        }
        catch (COMException)
        {
            // A document without a TOC has nothing to protect.
        }
        finally
        {
            ReleaseCom(tablesOfContentsObject);
        }
    }

    private static void AddRelativeInterval(object? sourceRangeObject, int rangeStart, ICollection<TextInterval> intervals)
    {
        if (sourceRangeObject is null) return;
        dynamic sourceRange = sourceRangeObject;
        var start = (int)sourceRange.Start - rangeStart;
        var end = (int)sourceRange.End - rangeStart;
        if (end > start) intervals.Add(new TextInterval(start, end));
    }

    private static bool IsCodeLikeRange(object rangeObject)
    {
        object? styleObject = null;
        object? fontObject = null;
        try
        {
            dynamic range = rangeObject;
            string styleName = string.Empty;
            try
            {
                styleObject = range.Style;
                styleName = GetAuditStyleName(styleObject);
            }
            catch (Exception error) when (error is COMException or InvalidCastException)
            {
                styleName = string.Empty;
            }

            var normalizedStyle = styleName.ToLowerInvariant();
            if (new[] { "code", "kod", "source", "preformatted", "html", "program" }
                .Any(marker => normalizedStyle.Contains(marker, StringComparison.Ordinal)))
            {
                return true;
            }

            try
            {
                fontObject = range.Font;
                var fontName = Convert.ToString(((dynamic)fontObject).Name) ?? string.Empty;
                return new[] { "Consolas", "Courier New", "Cascadia Mono", "Lucida Console", "Source Code Pro" }
                    .Any(name => string.Equals(name, fontName, StringComparison.OrdinalIgnoreCase));
            }
            catch (Exception error) when (error is COMException or InvalidCastException)
            {
                return false;
            }
        }
        finally
        {
            ReleaseCom(fontObject);
            ReleaseCom(styleObject);
        }
    }

    private static string GetAuditStyleName(object? styleObject)
    {
        if (styleObject is null) return string.Empty;
        return Marshal.IsComObject(styleObject)
            ? Convert.ToString(((dynamic)styleObject).NameLocal) ?? string.Empty
            : Convert.ToString(styleObject) ?? string.Empty;
    }

    private static object? TryGetFirstStoryRange(object documentObject, int storyType)
    {
        object? storyRangesObject = null;
        try
        {
            storyRangesObject = ((dynamic)documentObject).StoryRanges;
            return (object?)((dynamic)storyRangesObject).Item(storyType);
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            ReleaseCom(storyRangesObject);
        }
    }

    private static int SafeStoryType(object rangeObject, int fallback)
    {
        try { return Convert.ToInt32(((dynamic)rangeObject).StoryType); }
        catch (Exception error) when (error is COMException or InvalidCastException or FormatException) { return fallback; }
    }

    private static string StoryName(int storyType, int linkedRange)
    {
        var name = storyType switch
        {
            WdMainTextStory => "main-text",
            WdFootnotesStory => "footnotes",
            WdEndnotesStory => "endnotes",
            WdTextFrameStory => "text-frame",
            WdEvenPagesHeaderStory => "even-page-header",
            WdPrimaryHeaderStory => "primary-header",
            WdEvenPagesFooterStory => "even-page-footer",
            WdPrimaryFooterStory => "primary-footer",
            WdFirstPageHeaderStory => "first-page-header",
            WdFirstPageFooterStory => "first-page-footer",
            _ => $"story-{storyType}",
        };
        return linkedRange > 1 ? $"{name}-{linkedRange}" : name;
    }

}

internal sealed class TypographyScanSummary
{
    private readonly int _maxExamples;

    internal TypographyScanSummary(string scope, int maxExamples, int exampleOffset = 0)
    {
        Scope = scope;
        _maxExamples = maxExamples;
        ExampleOffset = exampleOffset;
    }

    internal string Scope { get; }
    internal int ExampleOffset { get; }
    internal int TotalExamples { get; private set; }
    internal bool ExamplesTruncated => TotalExamples - Math.Min(ExampleOffset, TotalExamples) > Examples.Count;
    internal int? NextExampleOffset => ExamplesTruncated && _maxExamples > 0 ? ExampleOffset + Examples.Count : null;
    internal Dictionary<string, int> ByRule { get; } = new(StringComparer.Ordinal);
    internal Dictionary<string, int> ByStory { get; } = new(StringComparer.Ordinal);
    internal List<TypographyIssue> Examples { get; } = new();
    internal List<TypographyRepairTarget> RepairTargets { get; } = new();
    internal int ProtectedRegions { get; set; }
    internal int CandidatesChecked { get; set; }
    internal int Total => ByRule.Values.Sum();

    internal void AddRule(string rule, int count) => ByRule[rule] = ByRule.GetValueOrDefault(rule) + count;
    internal void AddStory(string story, int count) => ByStory[story] = ByStory.GetValueOrDefault(story) + count;
    internal void AddExample(TypographyIssue issue)
    {
        var index = TotalExamples++;
        if (index >= ExampleOffset && Examples.Count < _maxExamples) Examples.Add(issue);
    }
}

internal sealed record TypographyIssue(string Rule, string Story, int? Page, int? Line, int Position, string Context);
internal sealed record TypographyRepairTarget(int StoryType, int LinkedRange, int Position);
internal sealed record PolishLineEndOrphanScanOptions(
    bool IncludeFootnotesEndnotes,
    bool IncludeHeadersFooters,
    int MaxExamples);
internal sealed record VisualBoundary(int LeftPage, int LeftLine, int RightPage, int RightLine, bool IsLineBreak);
internal sealed record NativeOneLetterCandidate(int LetterPosition, int SpacePosition, int FollowingPosition);
internal readonly record struct TextInterval(int Start, int End);
internal sealed record NonbreakingSpaceCandidate(int SpaceIndex, string Rule);

internal static class PolishNonbreakingSpaceEngine
{
    private static readonly RegexOptions DefaultOptions = RegexOptions.Compiled | RegexOptions.CultureInvariant;

    private static readonly (string Rule, Regex Pattern)[] CorePatterns =
    {
        ("one-letter-word", Create(@"(?<![\p{L}\p{N}_])[aAiIoOuUwWzZ](?<space> )(?=[\p{L}\p{N}§])")),
        ("title-or-reference", Create(@"(?<![\p{L}\p{N}_])(?:dr\.?|prof\.|mgr\.?|inż\.|hab\.|lek\.|ks\.|św\.|nr|s\.|rozdz\.|rys\.|tab\.|art\.|ust\.|§)(?<space> )(?=[\p{L}\p{N}§])", RegexOptions.IgnoreCase)),
        ("date", Create(@"(?<!\d)(?:[1-9]|[12]\d|3[01])(?<space> )(?=(?:stycznia|lutego|marca|kwietnia|maja|czerwca|lipca|sierpnia|września|października|listopada|grudnia)(?!\p{L}))", RegexOptions.IgnoreCase)),
        ("year", Create(@"(?<!\d)\d{4}(?<space> )(?=r\.(?!\p{L}))", RegexOptions.IgnoreCase)),
        ("number-unit", Create(@"(?<![\p{L}\p{N}_])\d+(?:[.,]\d+)?(?<space> )(?=(?:kg|g|mg|µg|μg|t|km|m|cm|mm|µm|μm|nm|l|ml|cl|dl|ha|h|min|s|Hz|kHz|MHz|GHz|W|kW|MW|V|kV|A|mA|Pa|kPa|MPa|J|kJ|MJ|N|kN|mol|K|°C|°F|%|‰|zł|PLN|EUR|USD|GBP|€|\$)(?![\p{L}\p{N}_]))")),
        ("initial", Create(@"(?<![\p{L}\p{N}_])\p{Lu}\.(?<space> )(?=\p{Lu})")),
        ("personal-ordinal", Create(@"(?<![\p{L}\p{N}_])\p{Lu}[\p{L}'’\-]*(?<space> )(?=(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII|XIII|XIV|XV|XVI|XVII|XVIII|XIX|XX)(?![\p{L}\p{N}]))")),
    };

    private static readonly (string Rule, Regex Pattern) ExtendedConjunctionPattern =
        ("extended-conjunction", Create(@"(?<![\p{L}\p{N}_])(?:ale|albo|ani|bądź|czy|lecz|lub|oraz|więc)(?<space> )(?=[\p{L}\p{N}§])", RegexOptions.IgnoreCase));

    private static readonly Regex[] TechnicalPatterns =
    {
        Create(@"(?:https?://|www\.)[^\s<>()]+", RegexOptions.IgnoreCase),
        Create(@"(?<![\p{L}\p{N}._%+\-])[\p{L}\p{N}._%+\-]+@[\p{L}\p{N}.\-]+\.[A-Za-z]{2,}(?![\p{L}\p{N}._%+\-])", RegexOptions.IgnoreCase),
        Create(@"[""'](?:[A-Z]:\\|\\\\)[^""'\r\n]+[""']", RegexOptions.IgnoreCase),
        Create(@"(?:[A-Z]:\\|\\\\)[^\s<>:\""|?*]+(?:\\[^\s<>:\""|?*]+)*", RegexOptions.IgnoreCase),
        Create(@"(?<!\p{L})(?:\.{1,2}[\\/]|/)[^\s<>\""']+"),
        Create(@"```.*?```", RegexOptions.Singleline),
        Create(@"`[^`\r\n]+`"),
        Create(@"\b[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9_]+\b"),
        Create(@"\b[0-9A-F]{8}-[0-9A-F]{4}-[1-5][0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\b", RegexOptions.IgnoreCase),
    };

    internal static IReadOnlyList<NonbreakingSpaceCandidate> FindCandidates(
        string text,
        IReadOnlyList<TextInterval> protectedIntervals,
        bool includeExtendedConjunctions)
    {
        var merged = MergeIntervals(protectedIntervals.Concat(FindTechnicalIntervals(text)), text.Length);
        var candidates = new SortedDictionary<int, NonbreakingSpaceCandidate>();
        foreach (var pattern in CorePatterns)
        {
            AddMatches(text, pattern.Rule, pattern.Pattern, merged, candidates);
        }
        if (includeExtendedConjunctions)
        {
            AddMatches(text, ExtendedConjunctionPattern.Rule, ExtendedConjunctionPattern.Pattern, merged, candidates);
        }
        return candidates.Values.ToArray();
    }

    internal static IReadOnlyList<TextInterval> FindTechnicalIntervals(string text)
    {
        var intervals = new List<TextInterval>();
        foreach (var pattern in TechnicalPatterns)
        {
            foreach (Match match in pattern.Matches(text))
            {
                if (match.Success && match.Length > 0)
                {
                    intervals.Add(new TextInterval(match.Index, match.Index + match.Length));
                }
            }
        }
        return MergeIntervals(intervals, text.Length);
    }

    internal static IReadOnlyList<TextInterval> MergeIntervals(IEnumerable<TextInterval> intervals, int textLength)
    {
        var ordered = intervals
            .Select(interval => new TextInterval(
                Math.Clamp(interval.Start, 0, textLength),
                Math.Clamp(interval.End, 0, textLength)))
            .Where(interval => interval.End > interval.Start)
            .OrderBy(interval => interval.Start)
            .ThenBy(interval => interval.End)
            .ToArray();
        if (ordered.Length == 0) return Array.Empty<TextInterval>();

        var merged = new List<TextInterval> { ordered[0] };
        for (var index = 1; index < ordered.Length; index++)
        {
            var previous = merged[^1];
            var current = ordered[index];
            if (current.Start <= previous.End)
            {
                merged[^1] = new TextInterval(previous.Start, Math.Max(previous.End, current.End));
            }
            else
            {
                merged.Add(current);
            }
        }
        return merged;
    }

    internal static string Context(string text, int position)
    {
        var start = Math.Max(0, position - 35);
        var end = Math.Min(text.Length, position + 36);
        return text[start..end]
            .Replace('\r', ' ')
            .Replace('\n', ' ')
            .Replace('\a', '|');
    }

    private static Regex Create(string pattern, RegexOptions extra = RegexOptions.None) =>
        new(pattern, DefaultOptions | extra, TimeSpan.FromSeconds(2));

    private static void AddMatches(
        string text,
        string rule,
        Regex regex,
        IReadOnlyList<TextInterval> protectedIntervals,
        IDictionary<int, NonbreakingSpaceCandidate> candidates)
    {
        foreach (Match match in regex.Matches(text))
        {
            var space = match.Groups["space"];
            if (!space.Success || space.Length != 1 || IsProtected(space.Index, protectedIntervals)) continue;
            if (!candidates.ContainsKey(space.Index))
            {
                candidates.Add(space.Index, new NonbreakingSpaceCandidate(space.Index, rule));
            }
        }
    }

    private static bool IsProtected(int position, IReadOnlyList<TextInterval> intervals)
    {
        var low = 0;
        var high = intervals.Count - 1;
        while (low <= high)
        {
            var middle = low + ((high - low) / 2);
            var interval = intervals[middle];
            if (position < interval.Start) high = middle - 1;
            else if (position >= interval.End) low = middle + 1;
            else return true;
        }
        return false;
    }
}
