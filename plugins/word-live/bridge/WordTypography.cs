using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordLiveBridge;

internal sealed partial class WordController
{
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
    private const int WdAlignParagraphJustify = 3;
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
        var fullOptions = new PolishSpacingRuleOptions(
            IncludeOneLetterWords: true,
            IncludeExtendedConjunctions: true,
            IncludeTitlesReferences: true,
            IncludeStablePairs: true);
        var candidates = PolishFlexibleJoinEngine.FindCandidates(
            sample,
            Array.Empty<TextInterval>(),
            fullOptions);
        var updated = PolishFlexibleJoinEngine.ApplyToString(sample, candidates);

        const string boundSample = "i\u00a0badania oraz\u00a0wyniki dr\u00a0House 10\u00a0kg";
        var migrationCandidates = PolishFlexibleJoinEngine.FindCandidates(
            boundSample,
            Array.Empty<TextInterval>(),
            fullOptions);
        var migrated = PolishFlexibleJoinEngine.ApplyToString(boundSample, migrationCandidates);
        var alreadyJoined = PolishFlexibleJoinEngine.FindCandidates(
            "i \ufeffbadania",
            Array.Empty<TextInterval>(),
            fullOptions);

        return updated.Contains("A \ufeffnastępnie", StringComparison.Ordinal) &&
               updated.Contains("w \ufeffdokumencie", StringComparison.Ordinal) &&
               updated.Contains("ale \ufeffnie", StringComparison.Ordinal) &&
               updated.Contains("prof. \ufeffJan", StringComparison.Ordinal) &&
               updated.Contains("nr \ufeff5", StringComparison.Ordinal) &&
               updated.Contains("10 \ufeffkg", StringComparison.Ordinal) &&
               updated.Contains("2026 \ufeffr.", StringComparison.Ordinal) &&
               updated.Contains("23 \ufeffsierpnia", StringComparison.Ordinal) &&
               updated.Contains("A. \ufeffNowak", StringComparison.Ordinal) &&
               updated.Contains("Mieszko \ufeffI", StringComparison.Ordinal) &&
               updated.Contains("i \ufeffMieszko", StringComparison.Ordinal) &&
               updated.Contains("`for i in items`", StringComparison.Ordinal) &&
               !updated.Contains('\u00a0') &&
               migrated == "i \ufeffbadania oraz \ufeffwyniki dr \ufeffHouse 10 \ufeffkg" &&
               !migrated.Contains('\u00a0') &&
               alreadyJoined.Count == 1 &&
               alreadyJoined[0].SourceText == " \ufeff" &&
               SafeStyleName(null).Length == 0 &&
               candidates.All(candidate => candidate.ReplacementText == " \ufeff");
    }

    private static object AuditPolishFlexibleJoins(dynamic document, JsonElement args)
    {
        document.Repaginate();
        var options = ReadPolishSpacingOptions(args);
        var scan = ScanPolishSpacing((object)document, args, options, apply: false);
        return new
        {
            document = (string)document.Name,
            action = "audit_polish_flexible_joins",
            scan.Scope,
            compliant = scan.Total == 0,
            actualLineEndOrphans = scan.Total,
            scan.ByRule,
            scan.ByStory,
            scan.ProtectedRegions,
            scan.Examples,
            pages = GetDocumentPageCount((object)document, includeFootnotes: true),
            visualSpace = "U+0020",
            lineBreakControl = "U+FEFF ZERO WIDTH NO-BREAK SPACE (Word-compatible legacy control)",
            usesU00A0 = false,
            layoutAware = true,
        };
    }

    private static object ApplyPolishFlexibleJoins(dynamic document, JsonElement args)
    {
        var options = ReadPolishSpacingOptions(args);
        return TransformPolishSpacing(
            document,
            args,
            options,
            action: "apply_polish_flexible_joins",
            undoDescription: "Word Live: elastyczne polskie połączenia");
    }

    private static object TransformPolishSpacing(
        dynamic document,
        JsonElement args,
        PolishSpacingRuleOptions options,
        string action,
        string undoDescription)
    {
        var updateFields = GetOptionalBoolean(args, "updateFields", true);
        var shouldSave = GetOptionalBoolean(args, "save", false);
        object? applicationObject = null;
        object? undoRecordObject = null;
        TypographyScanSummary? applied = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        var layoutPasses = 0;

        try
        {
            document.Repaginate();
            var pagesBefore = GetDocumentPageCount((object)document, includeFootnotes: true);

            // Only visual line endings reported by Word's layout engine are eligible. The first
            // scan is still a complete preflight; replacements are later resolved again from
            // stable story positions instead of keeping live COM ranges that can drift.
            var firstPass = ScanPolishSpacing((object)document, args, options, apply: true);
            applied = new TypographyScanSummary(firstPass.Scope, GetOptionalInteger(args, "maxExamples", 50, 0, 500));
            applied.MergeFrom(firstPass);

            if (firstPass.Total == 0)
            {
                return new
                {
                    document = (string)document.Name,
                    action,
                    firstPass.Scope,
                    replacements = 0,
                    actualLineEndOrphansBefore = 0,
                    remainingIssues = 0,
                    pagesBefore,
                    pagesAfter = pagesBefore,
                    pageCountChanged = false,
                    saved = (bool)document.Saved,
                    visualSpace = "U+0020",
                    lineBreakControl = "U+FEFF ZERO WIDTH NO-BREAK SPACE (Word-compatible legacy control)",
                    usesU00A0 = false,
                    layoutAware = true,
                    layoutPasses = 0,
                    atomicUndoRecord = true,
                    visualReviewRecommended = false,
                };
            }

            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord(undoDescription);
            undoRecordStarted = true;

            var pass = firstPass;
            for (; layoutPasses < 8 && pass.Total > 0; layoutPasses++)
            {
                if (pass.ReplacementRanges.Count == 0)
                {
                    throw new InvalidOperationException(
                        "Word nadal łamie wiersz w miejscu już zabezpieczonym. Użyty mechanizm nie działa w tej wersji Worda.");
                }

                ApplyPreparedTypographyReplacements(document, pass.ReplacementRanges);
                changesApplied = true;
                document.Repaginate();

                pass = ScanPolishSpacing((object)document, args, options, apply: true);
                if (pass.Total > 0) applied.MergeFrom(pass);
            }

            var fieldUpdate = updateFields && changesApplied
                ? UpdateAllWordFields((object)document)
                : new FieldUpdateSummary(0, 0);

            document.Repaginate();
            var pagesAfter = GetDocumentPageCount((object)document, includeFootnotes: true);
            var remaining = ScanPolishSpacing((object)document, args, options, apply: false);
            if (remaining.Total > 0)
            {
                throw new InvalidOperationException(
                    $"Kontrola końcowa wykryła {remaining.Total} niewprowadzonych bezpiecznych zamian.");
            }

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoRecordStarted = false;

            if (shouldSave)
            {
                document.Save();
            }

            return new
            {
                document = (string)document.Name,
                action,
                applied.Scope,
                replacements = applied.ReplacementsPrepared,
                actualLineEndOrphansBefore = firstPass.Total,
                applied.ByRule,
                applied.ByStory,
                applied.ProtectedRegions,
                applied.JustifiedReplacements,
                applied.LegacyNbspReplacements,
                zeroWidthNoBreakControlsInserted = applied.ZeroWidthNoBreakControlsInserted,
                fieldsUpdated = fieldUpdate.Fields,
                tablesOfContentsUpdated = fieldUpdate.TablesOfContents,
                remainingIssues = remaining.Total,
                remainingExamples = remaining.Examples,
                pagesBefore,
                pagesAfter,
                pageCountChanged = pagesBefore != pagesAfter,
                saved = (bool)document.Saved,
                visualSpace = "U+0020",
                lineBreakControl = "U+FEFF ZERO WIDTH NO-BREAK SPACE (Word-compatible legacy control)",
                usesU00A0 = false,
                layoutAware = true,
                layoutPasses,
                atomicUndoRecord = true,
                visualReviewRecommended = applied.JustifiedReplacements > 0 || pagesBefore != pagesAfter,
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
                "Operacja polskich spacji nie przeszła kontroli bezpieczeństwa i została automatycznie wycofana. Dokumentu nie zapisano.",
                error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object UndoWordEdits(dynamic document, JsonElement args)
    {
        var steps = GetOptionalInteger(args, "steps", 1, 1, 100);
        var undone = Convert.ToBoolean(document.Undo(steps));
        return new
        {
            document = (string)document.Name,
            action = "undo",
            stepsRequested = steps,
            undone,
            saved = (bool)document.Saved,
        };
    }

    private static PolishSpacingRuleOptions ReadPolishSpacingOptions(JsonElement args) =>
        new(
            IncludeOneLetterWords: GetOptionalBoolean(args, "includeOneLetterWords", true),
            IncludeExtendedConjunctions: GetOptionalBoolean(args, "includeExtendedConjunctions", false),
            IncludeTitlesReferences: GetOptionalBoolean(args, "includeTitlesReferences", false),
            IncludeStablePairs: false);

    private static TypographyScanSummary ScanPolishSpacing(
        object documentObject,
        JsonElement args,
        PolishSpacingRuleOptions options,
        bool apply)
    {
        dynamic document = documentObject;
        var scope = GetOptionalString(args, "scope", "document").Trim().ToLowerInvariant();
        if (scope is not ("document" or "selection"))
        {
            throw new ArgumentException("scope musi mieć wartość document albo selection.");
        }

        var includeNotes = GetOptionalBoolean(args, "includeFootnotesEndnotes", true);
        var includeHeadersFooters = GetOptionalBoolean(args, "includeHeadersFooters", true);
        var maxExamples = GetOptionalInteger(args, "maxExamples", 50, 0, 500);
        var summary = new TypographyScanSummary(scope, maxExamples);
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
                    1,
                    "selection",
                    options,
                    apply,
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
                        linkedRange,
                        StoryName(storyType, linkedRange),
                        options,
                        apply,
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

    private static void ScanTypographyRange(
        object documentObject,
        object rangeObject,
        int storyType,
        int linkedRange,
        string storyName,
        PolishSpacingRuleOptions options,
        bool apply,
        int totalPages,
        TypographyScanSummary summary)
    {
        dynamic range = rangeObject;
        var parentStart = (int)range.Start;
        var parentEnd = (int)range.End;
        object? paragraphsObject = null;
        try
        {
            paragraphsObject = range.Paragraphs;
            dynamic paragraphs = paragraphsObject;
            for (var paragraphIndex = 1; paragraphIndex <= (int)paragraphs.Count; paragraphIndex++)
            {
                object? paragraphObject = null;
                object? paragraphRangeObject = null;
                object? unitRangeObject = null;
                try
                {
                    paragraphObject = paragraphs.Item(paragraphIndex);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    dynamic paragraphRange = paragraphRangeObject;
                    var unitStart = Math.Max(parentStart, (int)paragraphRange.Start);
                    var unitEnd = Math.Min(parentEnd, (int)paragraphRange.End);
                    if (unitEnd <= unitStart) continue;

                    unitRangeObject = paragraphRange.Duplicate;
                    ((dynamic)unitRangeObject).SetRange(unitStart, unitEnd);
                    ScanTypographyUnit(
                        documentObject,
                        unitRangeObject,
                        storyType,
                        linkedRange,
                        storyName,
                        options,
                        apply,
                        totalPages,
                        summary);
                }
                finally
                {
                    ReleaseCom(unitRangeObject);
                    ReleaseCom(paragraphRangeObject);
                    ReleaseCom(paragraphObject);
                }
            }
        }
        finally
        {
            ReleaseCom(paragraphsObject);
        }
    }

    private static void ScanTypographyUnit(
        object documentObject,
        object rangeObject,
        int storyType,
        int linkedRange,
        string storyName,
        PolishSpacingRuleOptions options,
        bool prepareReplacements,
        int totalPages,
        TypographyScanSummary summary)
    {
        dynamic range = rangeObject;
        var text = (string)range.Text;
        if (string.IsNullOrEmpty(text)) return;

        if (IsProtectedTypographyUnit(documentObject, rangeObject, storyType, text))
        {
            summary.ProtectedRegions++;
            return;
        }

        var technicalIntervals = PolishFlexibleJoinEngine.FindTechnicalIntervals(text);
        var candidates = PolishFlexibleJoinEngine.FindCandidates(
            text,
            technicalIntervals,
            options);
        summary.ProtectedRegions += technicalIntervals.Count;
        if (candidates.Count == 0) return;

        var rangeStart = (int)range.Start;
        foreach (var candidate in candidates)
        {
            object? replacementRangeObject = null;
            try
            {
                var absolutePosition = rangeStart + candidate.SpaceIndex;
                var leftPosition = rangeStart + candidate.SpaceIndex - 1;
                var rightPosition = rangeStart + candidate.RightIndex;
                var boundary = GetVisualBoundary(rangeObject, leftPosition, rightPosition);
                if (!boundary.IsLineBreak) continue;

                replacementRangeObject = range.Duplicate;
                dynamic replacementRange = replacementRangeObject;
                replacementRange.SetRange(absolutePosition, absolutePosition + candidate.SourceText.Length);
                var actual = (string)replacementRange.Text;
                if (!string.Equals(actual, candidate.SourceText, StringComparison.Ordinal))
                {
                    throw new InvalidOperationException(
                        $"Niejednoznaczne mapowanie tekstu Worda w pozycji {absolutePosition}. Nie wprowadzono żadnych zmian.");
                }

                summary.AddRule(candidate.Rule, 1);
                summary.AddStory(storyName, 1);
                if (candidate.SourceText.Contains('\u00a0')) summary.LegacyNbspReplacements++;
                if (!candidate.SourceText.Contains('\ufeff') && candidate.ReplacementText.Contains('\ufeff'))
                {
                    summary.ZeroWidthNoBreakControlsInserted++;
                }
                summary.AddExample(new TypographyIssue(
                    candidate.Rule,
                    storyName,
                    boundary.LeftPage,
                    boundary.LeftLine,
                    absolutePosition,
                    PolishFlexibleJoinEngine.Context(text, candidate.SpaceIndex)));

                try
                {
                    if (Convert.ToInt32(replacementRange.ParagraphFormat.Alignment) == WdAlignParagraphJustify)
                    {
                        summary.JustifiedReplacements++;
                    }
                }
                catch (Exception error) when (error is COMException or InvalidCastException or FormatException)
                {
                    // Mixed paragraph formatting does not prevent safe preflight.
                }

                if (prepareReplacements)
                {
                    if (!string.Equals(candidate.SourceText, candidate.ReplacementText, StringComparison.Ordinal))
                    {
                        summary.ReplacementRanges.Add(new PreparedTypographyReplacement(
                            storyType,
                            linkedRange,
                            absolutePosition,
                            candidate.SourceText,
                            candidate.ReplacementText));
                        summary.ReplacementsPrepared++;
                    }
                }
            }
            finally
            {
                ReleaseCom(replacementRangeObject);
            }
        }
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
                leftPage != rightPage || leftLine != rightLine);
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

    private static void ApplyPreparedTypographyReplacements(
        object documentObject,
        IReadOnlyList<PreparedTypographyReplacement> replacements)
    {
        foreach (var group in replacements
                     .GroupBy(item => (item.StoryType, item.LinkedRange))
                     .OrderBy(item => item.Key.StoryType)
                     .ThenBy(item => item.Key.LinkedRange))
        {
            object? storyRangeObject = null;
            try
            {
                storyRangeObject = GetLinkedStoryRange(documentObject, group.Key.StoryType, group.Key.LinkedRange)
                    ?? throw new InvalidOperationException("Nie można ponownie odnaleźć fragmentu dokumentu przed zamianą.");

                foreach (var prepared in group.OrderByDescending(item => item.Position))
                {
                    object? replacementRangeObject = null;
                    try
                    {
                        replacementRangeObject = ((dynamic)storyRangeObject).Duplicate;
                        dynamic replacementRange = replacementRangeObject;
                        replacementRange.SetRange(
                            prepared.Position,
                            prepared.Position + prepared.SourceText.Length);
                        var actual = (string)replacementRange.Text;
                        if (!string.Equals(actual, prepared.SourceText, StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException(
                                $"Kontrola pozycji nie powiodła się w pozycji {prepared.Position}. Dokument nie zostanie zapisany.");
                        }
                        replacementRange.Text = prepared.ReplacementText;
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

    private static bool IsProtectedTypographyUnit(
        object documentObject,
        object rangeObject,
        int storyType,
        string text)
    {
        if (text.IndexOfAny(new[] { '\u0013', '\u0014', '\u0015' }) >= 0) return true;
        if (IsCodeLikeRange(rangeObject)) return true;
        if (ComCollectionHasItems(rangeObject, "Fields")) return true;
        if (ComCollectionHasItems(rangeObject, "Hyperlinks")) return true;
        if (ComCollectionHasItems(rangeObject, "OMaths")) return true;
        return storyType == WdMainTextStory && RangeIntersectsTableOfContents(documentObject, rangeObject);
    }

    private static bool ComCollectionHasItems(object rangeObject, string propertyName)
    {
        object? collectionObject = null;
        try
        {
            dynamic range = rangeObject;
            collectionObject = propertyName switch
            {
                "Fields" => range.Fields,
                "Hyperlinks" => range.Hyperlinks,
                "OMaths" => range.OMaths,
                _ => null,
            };
            return collectionObject is not null && (int)((dynamic)collectionObject).Count > 0;
        }
        catch (COMException)
        {
            return false;
        }
        finally
        {
            ReleaseCom(collectionObject);
        }
    }

    private static bool RangeIntersectsTableOfContents(object documentObject, object rangeObject)
    {
        object? tablesOfContentsObject = null;
        try
        {
            dynamic range = rangeObject;
            var rangeStart = (int)range.Start;
            var rangeEnd = (int)range.End;
            tablesOfContentsObject = ((dynamic)documentObject).TablesOfContents;
            dynamic tablesOfContents = tablesOfContentsObject;
            for (var index = 1; index <= (int)tablesOfContents.Count; index++)
            {
                object? tocObject = null;
                object? tocRangeObject = null;
                try
                {
                    tocObject = tablesOfContents.Item(index);
                    tocRangeObject = ((dynamic)tocObject).Range;
                    dynamic tocRange = tocRangeObject;
                    if ((int)tocRange.Start < rangeEnd && (int)tocRange.End > rangeStart) return true;
                }
                finally
                {
                    ReleaseCom(tocRangeObject);
                    ReleaseCom(tocObject);
                }
            }
            return false;
        }
        finally
        {
            ReleaseCom(tablesOfContentsObject);
        }
    }

    private static IReadOnlyList<TextInterval> GetProtectedIntervals(
        object documentObject,
        object rangeObject,
        int storyType,
        string text,
        int rangeStart)
    {
        var intervals = new List<TextInterval>();
        intervals.AddRange(PolishFlexibleJoinEngine.FindTechnicalIntervals(text));
        AddFieldIntervals(rangeObject, rangeStart, intervals);
        AddHyperlinkIntervals(rangeObject, rangeStart, intervals);
        AddEquationIntervals(rangeObject, rangeStart, intervals);
        AddCodeParagraphIntervals(rangeObject, rangeStart, intervals);
        if (storyType == WdMainTextStory)
        {
            AddTableOfContentsIntervals(documentObject, rangeStart, text.Length, intervals);
        }
        return PolishFlexibleJoinEngine.MergeIntervals(intervals, text.Length);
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
                styleName = SafeStyleName(styleObject);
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
                if (fontObject is null) return false;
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

    private static string SafeStyleName(object? styleObject)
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

    private static FieldUpdateSummary UpdateAllWordFields(object documentObject)
    {
        var fieldsUpdated = 0;
        foreach (var storyType in BodyTypographyStoryTypes
                     .Concat(NoteTypographyStoryTypes)
                     .Concat(HeaderFooterTypographyStoryTypes)
                     .Distinct())
        {
            object? rangeObject = TryGetFirstStoryRange(documentObject, storyType);
            var linkedRange = 0;
            while (rangeObject is not null && linkedRange < 1_000)
            {
                object? fieldsObject = null;
                object? nextRangeObject = null;
                try
                {
                    linkedRange++;
                    try
                    {
                        fieldsObject = ((dynamic)rangeObject).Fields;
                        dynamic fields = fieldsObject;
                        var count = (int)fields.Count;
                        if (count > 0)
                        {
                            fields.Update();
                            fieldsUpdated += count;
                        }
                    }
                    catch (COMException) { }
                    try { nextRangeObject = ((dynamic)rangeObject).NextStoryRange; }
                    catch (COMException) { nextRangeObject = null; }
                }
                finally
                {
                    ReleaseCom(fieldsObject);
                    ReleaseCom(rangeObject);
                }
                rangeObject = nextRangeObject;
            }
        }

        object? tablesOfContentsObject = null;
        var tablesOfContentsUpdated = 0;
        try
        {
            tablesOfContentsObject = ((dynamic)documentObject).TablesOfContents;
            dynamic tablesOfContents = tablesOfContentsObject;
            for (var index = 1; index <= (int)tablesOfContents.Count; index++)
            {
                object? tocObject = null;
                try
                {
                    tocObject = tablesOfContents.Item(index);
                    dynamic toc = tocObject;
                    toc.Update();
                    toc.UpdatePageNumbers();
                    tablesOfContentsUpdated++;
                }
                finally
                {
                    ReleaseCom(tocObject);
                }
            }
        }
        finally
        {
            ReleaseCom(tablesOfContentsObject);
        }

        return new FieldUpdateSummary(fieldsUpdated, tablesOfContentsUpdated);
    }
}

internal sealed class TypographyScanSummary
{
    private readonly int _maxExamples;

    internal TypographyScanSummary(string scope, int maxExamples)
    {
        Scope = scope;
        _maxExamples = maxExamples;
    }

    internal string Scope { get; }
    internal Dictionary<string, int> ByRule { get; } = new(StringComparer.Ordinal);
    internal Dictionary<string, int> ByStory { get; } = new(StringComparer.Ordinal);
    internal List<TypographyIssue> Examples { get; } = new();
    internal List<PreparedTypographyReplacement> ReplacementRanges { get; } = new();
    internal int ProtectedRegions { get; set; }
    internal int JustifiedReplacements { get; set; }
    internal int LegacyNbspReplacements { get; set; }
    internal int ZeroWidthNoBreakControlsInserted { get; set; }
    internal int ReplacementsPrepared { get; set; }
    internal int Total => ByRule.Values.Sum();

    internal void AddRule(string rule, int count) => ByRule[rule] = ByRule.GetValueOrDefault(rule) + count;
    internal void AddStory(string story, int count) => ByStory[story] = ByStory.GetValueOrDefault(story) + count;
    internal void AddExample(TypographyIssue issue)
    {
        if (Examples.Count < _maxExamples) Examples.Add(issue);
    }

    internal void MergeFrom(TypographyScanSummary other)
    {
        foreach (var item in other.ByRule) AddRule(item.Key, item.Value);
        foreach (var item in other.ByStory) AddStory(item.Key, item.Value);
        ProtectedRegions += other.ProtectedRegions;
        JustifiedReplacements += other.JustifiedReplacements;
        LegacyNbspReplacements += other.LegacyNbspReplacements;
        ZeroWidthNoBreakControlsInserted += other.ZeroWidthNoBreakControlsInserted;
        ReplacementsPrepared += other.ReplacementsPrepared;
        foreach (var example in other.Examples) AddExample(example);
    }
}

internal sealed record TypographyIssue(string Rule, string Story, int? Page, int? Line, int Position, string Context);
internal sealed record VisualBoundary(
    int LeftPage,
    int LeftLine,
    int RightPage,
    int RightLine,
    bool IsLineBreak);
internal sealed record FieldUpdateSummary(int Fields, int TablesOfContents);
internal readonly record struct TextInterval(int Start, int End);
internal sealed record FlexibleJoinCandidate(
    int SpaceIndex,
    int RightIndex,
    string Rule,
    string SourceText,
    string ReplacementText);
internal sealed record PreparedTypographyReplacement(
    int StoryType,
    int LinkedRange,
    int Position,
    string SourceText,
    string ReplacementText);
internal sealed record PolishSpacingRuleOptions(
    bool IncludeOneLetterWords,
    bool IncludeExtendedConjunctions,
    bool IncludeTitlesReferences,
    bool IncludeStablePairs);

internal static class PolishFlexibleJoinEngine
{
    private static readonly RegexOptions DefaultOptions = RegexOptions.Compiled | RegexOptions.CultureInvariant;

    private static readonly (string Rule, Regex Pattern) OneLetterPattern =
        ("one-letter-word", Create(@"(?<![\p{L}\p{N}_])[aAiIoOuUwWzZ](?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=[\p{L}\p{N}§])"));

    private static readonly (string Rule, Regex Pattern) TitlesReferencesPattern =
        ("title-or-reference", Create(@"(?<![\p{L}\p{N}_])(?:dr\.?|prof\.|mgr\.?|inż\.|hab\.|lek\.|ks\.|św\.|nr|s\.|rozdz\.|rys\.|tab\.|art\.|ust\.|§)(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=[\p{L}\p{N}§])", RegexOptions.IgnoreCase));

    private static readonly (string Rule, Regex Pattern)[] StablePairPatterns =
    {
        ("date", Create(@"(?<!\d)(?:[1-9]|[12]\d|3[01])(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=(?:stycznia|lutego|marca|kwietnia|maja|czerwca|lipca|sierpnia|września|października|listopada|grudnia)(?!\p{L}))", RegexOptions.IgnoreCase)),
        ("year", Create(@"(?<!\d)\d{4}(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=r\.(?!\p{L}))", RegexOptions.IgnoreCase)),
        ("number-unit", Create(@"(?<![\p{L}\p{N}_])\d+(?:[.,]\d+)?(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=(?:kg|g|mg|µg|μg|t|km|m|cm|mm|µm|μm|nm|l|ml|cl|dl|ha|h|min|s|Hz|kHz|MHz|GHz|W|kW|MW|V|kV|A|mA|Pa|kPa|MPa|J|kJ|MJ|N|kN|mol|K|°C|°F|%|‰|zł|PLN|EUR|USD|GBP|€|\$)(?![\p{L}\p{N}_]))")),
        ("initial", Create(@"(?<![\p{L}\p{N}_])\p{Lu}\.(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=\p{Lu})")),
        ("personal-ordinal", Create(@"(?<![\p{L}\p{N}_])\p{Lu}[\p{L}'’\-]*(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII|XIII|XIV|XV|XVI|XVII|XVIII|XIX|XX)(?![\p{L}\p{N}]))")),
    };

    private static readonly (string Rule, Regex Pattern) ExtendedConjunctionPattern =
        ("extended-conjunction", Create(@"(?<![\p{L}\p{N}_])(?:ale|albo|ani|bądź|czy|lecz|lub|oraz|więc)(?<space>[ \u00A0])(?<control>[\u2060\uFEFF]*)(?=[\p{L}\p{N}§])", RegexOptions.IgnoreCase));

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

    internal static IReadOnlyList<FlexibleJoinCandidate> FindCandidates(
        string text,
        IReadOnlyList<TextInterval> protectedIntervals,
        PolishSpacingRuleOptions options)
    {
        var merged = MergeIntervals(protectedIntervals.Concat(FindTechnicalIntervals(text)), text.Length);
        var candidates = new SortedDictionary<int, FlexibleJoinCandidate>();
        if (options.IncludeStablePairs)
        {
            foreach (var pattern in StablePairPatterns)
            {
                AddMatches(text, pattern.Rule, pattern.Pattern, merged, candidates);
            }
        }
        if (options.IncludeOneLetterWords)
        {
            AddMatches(text, OneLetterPattern.Rule, OneLetterPattern.Pattern, merged, candidates);
        }
        if (options.IncludeExtendedConjunctions)
        {
            AddMatches(text, ExtendedConjunctionPattern.Rule, ExtendedConjunctionPattern.Pattern, merged, candidates);
        }
        if (options.IncludeTitlesReferences)
        {
            AddMatches(text, TitlesReferencesPattern.Rule, TitlesReferencesPattern.Pattern, merged, candidates);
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

    internal static string ApplyToString(
        string text,
        IEnumerable<FlexibleJoinCandidate> candidates)
    {
        var result = text;
        foreach (var candidate in candidates.OrderByDescending(candidate => candidate.SpaceIndex))
        {
            if (candidate.SpaceIndex < 0 ||
                candidate.SpaceIndex + candidate.SourceText.Length > result.Length ||
                !string.Equals(
                    result.Substring(candidate.SpaceIndex, candidate.SourceText.Length),
                    candidate.SourceText,
                    StringComparison.Ordinal))
            {
                continue;
            }
            result = result.Remove(candidate.SpaceIndex, candidate.SourceText.Length)
                .Insert(candidate.SpaceIndex, candidate.ReplacementText);
        }
        return result;
    }

    internal static string Context(string text, int position)
    {
        var start = Math.Max(0, position - 35);
        var end = Math.Min(text.Length, position + 36);
        return text[start..end]
            .Replace('\r', ' ')
            .Replace('\n', ' ')
            .Replace('\a', '|')
            .Replace("\u00a0", "⟨NBSP⟩", StringComparison.Ordinal)
            .Replace("\u2060", "⟨WJ⟩", StringComparison.Ordinal)
            .Replace("\ufeff", "⟨ZWNBSP⟩", StringComparison.Ordinal);
    }

    private static Regex Create(string pattern, RegexOptions extra = RegexOptions.None) =>
        new(pattern, DefaultOptions | extra, TimeSpan.FromSeconds(2));

    private static void AddMatches(
        string text,
        string rule,
        Regex regex,
        IReadOnlyList<TextInterval> protectedIntervals,
        IDictionary<int, FlexibleJoinCandidate> candidates)
    {
        foreach (Match match in regex.Matches(text))
        {
            var space = match.Groups["space"];
            var control = match.Groups["control"];
            if (!space.Success ||
                space.Length != 1 ||
                IsProtected(space.Index, protectedIntervals)) continue;
            var sourceText = text[space.Index].ToString() + (control.Success ? control.Value : string.Empty);
            if (!candidates.ContainsKey(space.Index))
            {
                candidates.Add(space.Index, new FlexibleJoinCandidate(
                    space.Index,
                    space.Index + sourceText.Length,
                    rule,
                    sourceText,
                    " \ufeff"));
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
