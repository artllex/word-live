using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    internal static bool RunTextReplacementSelfTest()
    {
        var matches = new[]
        {
            new TextMatchSnapshot(1, 100, 110, 2, "realizowac", "... realizowac ...", false),
            new TextMatchSnapshot(2, 250, 260, 3, "realizowac", "... realizowac ...", false),
        };

        var selected = ResolveTextReplacementTargets(
            matches,
            replaceAll: false,
            occurrence: 2,
            expectedStart: 250,
            expectedCount: 2);
        var finalStarts = CalculateFinalReplacementStarts(
            matches,
            replacementLength: "realizować!".Length);

        var staleRangeRejected = false;
        try
        {
            ResolveTextReplacementTargets(
                matches,
                replaceAll: false,
                occurrence: 1,
                expectedStart: 99,
                expectedCount: 2);
        }
        catch (InvalidOperationException)
        {
            staleRangeRejected = true;
        }

        var changedCountRejected = false;
        try
        {
            ResolveTextReplacementTargets(
                matches,
                replaceAll: true,
                occurrence: null,
                expectedStart: null,
                expectedCount: 1);
        }
        catch (InvalidOperationException)
        {
            changedCountRejected = true;
        }

        return selected.Count == 1 &&
               selected[0].Start == 250 &&
               finalStarts.Count == 2 &&
               finalStarts[0] == 100 &&
               finalStarts[1] == 251 &&
               staleRangeRejected &&
               changedCountRejected;
    }

    private static object FindText(dynamic document, JsonElement args)
    {
        var find = NormalizeForWord(GetRequiredString(args, "find"));
        if (find.Length == 0) throw new ArgumentException("find nie może być pusty.");
        var matchCase = GetOptionalBoolean(args, "matchCase", true);
        var wholeWord = GetOptionalBoolean(args, "wholeWord", false);
        var maxMatches = GetOptionalInteger(args, "maxMatches", 100, 1, 500);
        var contextCharacters = GetOptionalInteger(args, "contextCharacters", 45, 0, 250);

        WordPerformance.Repaginate(document);
        var matches = FindNativeTextMatches(
            (object)document,
            find,
            matchCase,
            wholeWord,
            maxMatches + 1,
            contextCharacters);
        var truncated = matches.Count > maxMatches;
        var visible = matches.Take(maxMatches).ToArray();

        return new
        {
            document = (string)document.Name,
            saved = (bool)document.Saved,
            find,
            matchCase,
            wholeWord,
            count = visible.Length,
            truncated,
            matches = visible,
        };
    }

    private static object ReplaceTextSafely(dynamic document, JsonElement args)
    {
        if (args.TryGetProperty("replacements", out _)) return ReplaceTextBatch(document, args);
        var find = NormalizeForWord(GetRequiredString(args, "find"));
        if (find.Length == 0) throw new ArgumentException("find nie może być pusty.");
        var replacement = NormalizeForWord(GetRequiredString(args, "replace"));
        var replaceAll = GetOptionalBoolean(args, "all", true);
        var matchCase = GetOptionalBoolean(args, "matchCase", true);
        var wholeWord = GetOptionalBoolean(args, "wholeWord", false);
        var occurrence = GetOptionalNullableInteger(args, "occurrence", 1, 10_000);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var expectedCount = GetOptionalNullableInteger(args, "expectedCount", 0, 10_000);
        var shouldSave = GetOptionalBoolean(args, "save", true);

        WordPerformance.Repaginate(document);
        var matches = FindNativeTextMatches(
            (object)document,
            find,
            matchCase,
            wholeWord,
            10_001,
            contextCharacters: 0,
            includePresentation: false);
        if (matches.Count > 10_000)
        {
            throw new InvalidOperationException(
                "Znaleziono ponad 10 000 trafień. Zawęź wyszukiwanie, aby bezpiecznie wykonać zamianę.");
        }

        var targets = ResolveTextReplacementTargets(
            matches,
            replaceAll,
            occurrence,
            expectedStart,
            expectedCount);
        if (targets.Count == 0)
        {
            return new
            {
                document = (string)document.Name,
                action = "replace_text",
                saved = (bool)document.Saved,
                details = new
                {
                    replacements = 0,
                    matchesBefore = 0,
                    verified = true,
                    nativeWordFind = true,
                    atomicUndoRecord = false,
                },
            };
        }

        var protectedTarget = targets.FirstOrDefault(item => item.Protected);
        if (protectedTarget is not null)
        {
            throw new InvalidOperationException(
                $"Trafienie {protectedTarget.Occurrence} na pozycji {protectedTarget.Start} znajduje się w chronionym obszarze Worda " +
                "(pole, równanie, hiperłącze albo kontrolka zawartości). Zamiana została zatrzymana przed zmianą dokumentu.");
        }

        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: zweryfikowana zamiana tekstu");
            undoRecordStarted = true;

            foreach (var target in targets.OrderByDescending(item => item.Start))
            {
                object? targetRangeObject = null;
                try
                {
                    targetRangeObject = document.Range(target.Start, target.End);
                    dynamic targetRange = targetRangeObject;
                    var currentText = Convert.ToString(targetRange.Text) ?? string.Empty;
                    if (!string.Equals(currentText, target.Text, StringComparison.Ordinal))
                    {
                        throw new InvalidOperationException(
                            $"Tekst na pozycji {target.Start} zmienił się od ostatniego odczytu. " +
                            "Operacja wymaga ponownego wyszukania trafień.");
                    }

                    changesApplied = true;
                    targetRange.Text = replacement;
                }
                finally
                {
                    ReleaseCom(targetRangeObject);
                }
            }

            var finalStarts = CalculateFinalReplacementStarts(targets, replacement.Length);
            for (var index = 0; index < targets.Count; index++)
            {
                object? verificationRangeObject = null;
                try
                {
                    var finalStart = finalStarts[index];
                    verificationRangeObject = document.Range(finalStart, finalStart + replacement.Length);
                    var actual = Convert.ToString(((dynamic)verificationRangeObject).Text) ?? string.Empty;
                    if (!string.Equals(actual, replacement, StringComparison.Ordinal))
                    {
                        throw new InvalidOperationException(
                            $"Kontrola końcowa nie potwierdziła zamiany na pozycji {finalStart}.");
                    }
                }
                finally
                {
                    ReleaseCom(verificationRangeObject);
                }
            }

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoRecordStarted = false;
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "replace_text",
                saved = (bool)document.Saved,
                details = new
                {
                    replacements = targets.Count,
                    matchesBefore = matches.Count,
                    selectedOccurrences = targets.Select(item => item.Occurrence).ToArray(),
                    originalStarts = targets.Select(item => item.Start).ToArray(),
                    finalStarts,
                    verified = true,
                    nativeWordFind = true,
                    protectedAreasSkipped = matches.Count(item => item.Protected),
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            if (undoRecordStarted)
            {
                try { ((dynamic)undoRecordObject!).EndCustomRecord(); }
                catch { }
            }
            var rollbackVerified = !changesApplied;
            if (changesApplied)
            {
                try
                {
                    document.Undo(1);
                    rollbackVerified = VerifyOriginalTextTargets((object)document, targets);
                }
                catch
                {
                    rollbackVerified = false;
                }
            }
            if (!rollbackVerified)
            {
                throw new InvalidOperationException(
                    $"Nie udało się bezpiecznie zastąpić tekstu ani potwierdzić automatycznego wycofania. " +
                    $"Dokumentu nie zapisano. {error.Message}",
                    error);
            }
            throw new InvalidOperationException(
                $"Nie udało się bezpiecznie zastąpić tekstu. Operacja została wycofana i dokumentu nie zapisano. {error.Message}",
                error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static IReadOnlyList<TextMatchSnapshot> FindNativeTextMatches(
        object documentObject,
        string find,
        bool matchCase,
        bool wholeWord,
        int maxMatches,
        int contextCharacters,
        bool includePresentation = true)
    {
        dynamic document = documentObject;
        object? contentObject = null;
        var results = new List<TextMatchSnapshot>();
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var contentStart = (int)content.Start;
            var contentEnd = (int)content.End;
            var totalPages = includePresentation ? GetDocumentPageCount(documentObject, includeFootnotes: true) : 0;
            var cursor = contentStart;

            while (cursor < contentEnd && results.Count < maxMatches)
            {
                object? searchRangeObject = null;
                object? findObject = null;
                try
                {
                    searchRangeObject = document.Range(cursor, contentEnd);
                    dynamic searchRange = searchRangeObject;
                    findObject = searchRange.Find;
                    dynamic nativeFind = findObject;
                    nativeFind.ClearFormatting();
                    nativeFind.Text = find;
                    nativeFind.Forward = true;
                    nativeFind.Wrap = 0; // wdFindStop
                    nativeFind.Format = false;
                    nativeFind.MatchCase = matchCase;
                    nativeFind.MatchWholeWord = wholeWord;
                    nativeFind.MatchWildcards = false;
                    nativeFind.MatchSoundsLike = false;
                    nativeFind.MatchAllWordForms = false;

                    if (!Convert.ToBoolean(nativeFind.Execute())) break;

                    var start = (int)searchRange.Start;
                    var end = (int)searchRange.End;
                    if (end <= start)
                    {
                        cursor = Math.Max(cursor + 1, start + 1);
                        continue;
                    }

                    var actual = Convert.ToString(searchRange.Text) ?? string.Empty;
                    var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
                    if (!string.Equals(actual, find, comparison))
                    {
                        throw new InvalidOperationException(
                            $"Natywne wyszukiwanie Worda zwróciło nieoczekiwany tekst na pozycji {start}. " +
                            "Zamiana nie jest bezpieczna dla tego wzorca.");
                    }

                    results.Add(new TextMatchSnapshot(
                        results.Count + 1,
                        start,
                        end,
                        includePresentation ? FindPageForPosition(documentObject, start, totalPages) : 0,
                        actual,
                        includePresentation ? ReadTextContext(documentObject, contentStart, contentEnd, start, end, contextCharacters) : string.Empty,
                        IsProtectedTextRange(searchRangeObject)));
                    cursor = end;
                }
                finally
                {
                    ReleaseCom(findObject);
                    ReleaseCom(searchRangeObject);
                }
            }

            return results;
        }
        finally
        {
            ReleaseCom(contentObject);
        }
    }

    private static IReadOnlyList<TextMatchSnapshot> ResolveTextReplacementTargets(
        IReadOnlyList<TextMatchSnapshot> matches,
        bool replaceAll,
        int? occurrence,
        int? expectedStart,
        int? expectedCount)
    {
        if (expectedCount.HasValue && matches.Count != expectedCount.Value)
        {
            throw new InvalidOperationException(
                $"Liczba trafień zmieniła się od ostatniego odczytu: oczekiwano {expectedCount.Value}, znaleziono {matches.Count}. " +
                "Ponownie wywołaj word_find_text.");
        }

        IReadOnlyList<TextMatchSnapshot> selected;
        if (occurrence.HasValue)
        {
            if (occurrence.Value > matches.Count)
            {
                throw new InvalidOperationException(
                    $"Nie istnieje trafienie {occurrence.Value}; znaleziono {matches.Count}.");
            }
            selected = new[] { matches[occurrence.Value - 1] };
        }
        else if (replaceAll)
        {
            selected = matches.ToArray();
        }
        else
        {
            selected = matches.Take(1).ToArray();
        }

        if (expectedStart.HasValue)
        {
            if (selected.Count != 1)
            {
                throw new ArgumentException(
                    "expectedStart może zabezpieczać tylko pojedyncze trafienie. Podaj occurrence albo ustaw all=false.");
            }
            if (selected[0].Start != expectedStart.Value)
            {
                throw new InvalidOperationException(
                    $"Pozycja trafienia zmieniła się od ostatniego odczytu: oczekiwano {expectedStart.Value}, " +
                    $"jest {selected[0].Start}. Ponownie wywołaj word_find_text.");
            }
        }

        return selected;
    }

    private static IReadOnlyList<int> CalculateFinalReplacementStarts(
        IReadOnlyList<TextMatchSnapshot> targets,
        int replacementLength)
    {
        var starts = new List<int>(targets.Count);
        var shift = 0;
        foreach (var target in targets.OrderBy(item => item.Start))
        {
            starts.Add(target.Start + shift);
            shift += replacementLength - (target.End - target.Start);
        }
        return starts;
    }

    private static string ReadTextContext(
        object documentObject,
        int contentStart,
        int contentEnd,
        int matchStart,
        int matchEnd,
        int contextCharacters)
    {
        if (contextCharacters == 0) return string.Empty;
        dynamic document = documentObject;
        object? contextRangeObject = null;
        try
        {
            var start = Math.Max(contentStart, matchStart - contextCharacters);
            var end = Math.Min(contentEnd, matchEnd + contextCharacters);
            contextRangeObject = document.Range(start, end);
            var text = Convert.ToString(((dynamic)contextRangeObject).Text) ?? string.Empty;
            return text.Replace('\r', ' ').Replace('\a', ' ').Trim();
        }
        finally
        {
            ReleaseCom(contextRangeObject);
        }
    }

    private static bool VerifyOriginalTextTargets(
        object documentObject,
        IReadOnlyList<TextMatchSnapshot> targets)
    {
        dynamic document = documentObject;
        foreach (var target in targets)
        {
            object? rangeObject = null;
            try
            {
                rangeObject = document.Range(target.Start, target.End);
                var actual = Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty;
                if (!string.Equals(actual, target.Text, StringComparison.Ordinal)) return false;
            }
            finally
            {
                ReleaseCom(rangeObject);
            }
        }
        return true;
    }

    private static bool IsProtectedTextRange(object rangeObject)
    {
        dynamic range = rangeObject;
        object? fieldsObject = null;
        object? equationsObject = null;
        object? hyperlinksObject = null;
        object? controlsObject = null;
        try
        {
            try
            {
                if (Convert.ToBoolean(range.Information[44]) || // wdInFieldCode
                    Convert.ToBoolean(range.Information[45]) || // wdInFieldResult
                    Convert.ToBoolean(range.Information[46]))   // wdInContentControl
                {
                    return true;
                }
            }
            catch (COMException)
            {
                return true;
            }

            fieldsObject = range.Fields;
            if ((int)((dynamic)fieldsObject).Count > 0) return true;
            equationsObject = range.OMaths;
            if ((int)((dynamic)equationsObject).Count > 0) return true;
            hyperlinksObject = range.Hyperlinks;
            if ((int)((dynamic)hyperlinksObject).Count > 0) return true;
            controlsObject = range.ContentControls;
            return (int)((dynamic)controlsObject).Count > 0;
        }
        catch (COMException)
        {
            return true;
        }
        finally
        {
            ReleaseCom(controlsObject);
            ReleaseCom(hyperlinksObject);
            ReleaseCom(equationsObject);
            ReleaseCom(fieldsObject);
        }
    }
}

internal sealed record TextMatchSnapshot(
    int Occurrence,
    int Start,
    int End,
    int Page,
    string Text,
    string Context,
    bool Protected);
