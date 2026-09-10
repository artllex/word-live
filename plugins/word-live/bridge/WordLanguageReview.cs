using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int WdColorRed = 6;
    private const int WdProofColorAutomatic = 0;
    private const int WdNoHighlight = 0;
    private const string LanguageAuditMasterPrefix = "WordLiveProof_A_";
    private const string LanguageAuditIssuePrefix = "WordLiveProof_I_";

    internal static bool RunLanguageReviewSelfTest()
    {
        var audit = new LanguageAuditMetadata("A1B2C3D4", DateTime.UtcNow, "font-red", "per-page", "document", 2);
        var issue = new LanguageIssueMetadata(
            audit.AuditId, 1, "_WLP_A1B2C3D4_0001", "błond", "błąd", "spelling", "Błąd pisowni.",
            "certain", "word", 10, 15, 6, 1);
        var auditJson = JsonSerializer.Serialize(audit);
        var issueJson = JsonSerializer.Serialize(issue);
        return JsonSerializer.Deserialize<LanguageAuditMetadata>(auditJson)?.AuditId == audit.AuditId &&
               JsonSerializer.Deserialize<LanguageIssueMetadata>(issueJson)?.Replacement == "błąd" &&
               LanguageAuditCommentMode("auto", 12) == "per-issue" &&
               LanguageAuditCommentMode("auto", 13) == "per-page";
    }

    private static object GetLanguageReviewGuide(dynamic document)
    {
        return new
        {
            document = (string)document.Name,
            mode = "language-review",
            workflow = LanguageReviewWorkflow(),
            decisionRule = "Pozostaw czerwone oznaczenie, aby zatwierdzić propozycję. Usuń czerwony kolor ręcznie, aby ją odrzucić.",
            commentPolicy = new
            {
                perIssue = "Dla nielicznych, subiektywnych lub wymagających dyskusji uwag.",
                perPage = "Dla licznych, głównie mechanicznych poprawek, aby nie zaśmiecać dokumentu komentarzami.",
                automatic = "Do 12 uwag: komentarz przy każdej; powyżej 12: jeden zbiorczy komentarz na stronę.",
            },
        };
    }

    private static object GetProofingErrors(dynamic document, JsonElement args)
    {
        var scope = GetOptionalString(args, "scope", "document").Trim().ToLowerInvariant();
        var includeSpelling = GetOptionalBoolean(args, "includeSpelling", true);
        var includeGrammar = GetOptionalBoolean(args, "includeGrammar", true);
        var maxErrors = GetOptionalInteger(args, "maxErrors", 500, 1, 2_000);
        var offset = GetOptionalInteger(args, "offset", 0, 0, int.MaxValue);
        var remainingSkip = offset;
        var totalErrors = 0;
        var maxSuggestions = GetOptionalInteger(args, "maxSuggestions", 5, 0, 20);
        var contextCharacters = GetOptionalInteger(args, "contextCharacters", 45, 0, 250);
        if (!includeSpelling && !includeGrammar) throw new ArgumentException("Włącz includeSpelling lub includeGrammar.");

        object? scopeRangeObject = null;
        object? selectionObject = null;
        var results = new List<object>();
        try
        {
            WordPerformance.Repaginate(document);
            if (scope == "selection")
            {
                selectionObject = GetDocumentSelection(document);
                scopeRangeObject = ((dynamic)selectionObject).Range;
            }
            else if (scope == "document")
            {
                scopeRangeObject = document.Content;
            }
            else
            {
                throw new ArgumentException("scope musi mieć wartość document albo selection.");
            }

            dynamic scopeRange = scopeRangeObject;
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            if (includeSpelling)
            {
                ReadNativeProofingCollection(
                    (object)document,
                    scopeRange.SpellingErrors,
                    "spelling",
                    totalPages,
                    maxErrors,
                    maxSuggestions,
                    contextCharacters,
                    results,
                    ref remainingSkip, ref totalErrors);
            }
            if (includeGrammar)
            {
                ReadNativeProofingCollection(
                    (object)document,
                    scopeRange.GrammaticalErrors,
                    "grammar",
                    totalPages,
                    maxErrors,
                    0,
                    contextCharacters,
                    results,
                    ref remainingSkip, ref totalErrors);
            }

            return new
            {
                document = (string)document.Name,
                scope,
                count = results.Count,
                offset,
                totalErrors,
                truncated = totalErrors - Math.Min(offset, totalErrors) > results.Count,
                nextOffset = totalErrors - Math.Min(offset, totalErrors) > results.Count
                    ? (int?)(offset + results.Count) : null,
                paginationOrder = "spelling-then-grammar; each returned page sorted by start",
                errors = results.OrderBy(item => ((NativeProofingResult)item).Start).ToArray(),
                wordNative = true,
                note = "Word wskazuje zakresy gramatyczne, ale nie zawsze podaje konkretną zamianę; propozycję może doprecyzować model językowy.",
            };
        }
        finally
        {
            ReleaseCom(scopeRangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static void ReadNativeProofingCollection(
        object documentObject,
        object collectionObject,
        string category,
        int totalPages,
        int maxErrors,
        int maxSuggestions,
        int contextCharacters,
        List<object> results,
        ref int remainingSkip, ref int totalErrors)
    {
        dynamic document = documentObject;
        dynamic collection = collectionObject;
        try
        {
            var count = (int)collection.Count;
            totalErrors = checked(totalErrors + count);
            var skipped = Math.Min(remainingSkip, count);
            remainingSkip -= skipped;
            var endIndex = skipped + Math.Min(count - skipped, maxErrors - results.Count);
            for (var index = skipped + 1; index <= endIndex; index++)
            {
                object? rangeObject = null;
                try
                {
                    rangeObject = collection.Item(index);
                    dynamic range = rangeObject;
                    var start = (int)range.Start;
                    var end = (int)range.End;
                    var text = Convert.ToString(range.Text) ?? string.Empty;
                    var suggestions = category == "spelling"
                        ? ReadSpellingSuggestions(rangeObject, maxSuggestions)
                        : Array.Empty<string>();
                    object? contentObject = null;
                    try
                    {
                        contentObject = document.Content;
                        results.Add(new NativeProofingResult(
                            category,
                            start,
                            end,
                            FindPageForPosition(documentObject, start, totalPages),
                            text,
                            ReadTextContext(
                                documentObject,
                                (int)((dynamic)contentObject).Start,
                                (int)((dynamic)contentObject).End,
                                start,
                                end,
                                contextCharacters),
                            suggestions,
                            SafeLanguageId(rangeObject),
                            IsProtectedTextRange(rangeObject)));
                    }
                    finally { ReleaseCom(contentObject); }
                }
                finally { ReleaseCom(rangeObject); }
            }
        }
        finally { ReleaseCom(collectionObject); }
    }

    private static string[] ReadSpellingSuggestions(object rangeObject, int maxSuggestions)
    {
        if (maxSuggestions == 0) return Array.Empty<string>();
        object? suggestionsObject = null;
        var results = new List<string>();
        try
        {
            suggestionsObject = ((dynamic)rangeObject).GetSpellingSuggestions();
            dynamic suggestions = suggestionsObject;
            var count = Math.Min((int)suggestions.Count, maxSuggestions);
            for (var index = 1; index <= count; index++)
            {
                object? suggestionObject = null;
                try
                {
                    suggestionObject = suggestions.Item(index);
                    var name = Convert.ToString(((dynamic)suggestionObject).Name);
                    if (!string.IsNullOrWhiteSpace(name)) results.Add(name);
                }
                finally { ReleaseCom(suggestionObject); }
            }
        }
        catch (COMException)
        {
            return Array.Empty<string>();
        }
        finally { ReleaseCom(suggestionsObject); }
        return results.ToArray();
    }

    private static int? SafeLanguageId(object rangeObject)
    {
        try { return Convert.ToInt32(((dynamic)rangeObject).LanguageID); }
        catch { return null; }
    }

    private static object CreateLanguageAudit(dynamic document, JsonElement args)
    {
        if (!args.TryGetProperty("issues", out var issuesElement) || issuesElement.ValueKind != JsonValueKind.Array)
            throw new ArgumentException("issues musi być tablicą propozycji.");
        if (issuesElement.GetArrayLength() == 0) throw new ArgumentException("issues nie może być puste.");
        if (issuesElement.GetArrayLength() > 500) throw new ArgumentException("Jeden audyt może zawierać najwyżej 500 propozycji.");

        var scope = GetOptionalString(args, "scope", "document").Trim().ToLowerInvariant();
        var markerStyle = GetOptionalString(args, "markerStyle", "font-red").Trim().ToLowerInvariant();
        if (markerStyle is not ("font-red" or "highlight-red"))
            throw new ArgumentException("markerStyle musi mieć wartość font-red albo highlight-red.");
        var requestedCommentMode = GetOptionalString(args, "commentMode", "auto").Trim().ToLowerInvariant();
        var commentMode = LanguageAuditCommentMode(requestedCommentMode, issuesElement.GetArrayLength());
        var shouldSave = GetOptionalBoolean(args, "save", true);
        var existingAudits = ReadLanguageAuditMasters((object)document);
        if (existingAudits.Count > 0)
            throw new InvalidOperationException("Dokument ma już aktywny audyt językowy. Zakończ lub wyczyść go przed utworzeniem następnego.");

        object? scopeRangeObject = null;
        object? selectionObject = null;
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        var previousTrackRevisions = false;
        var previousTrackFormatting = false;
        var trackingStateCaptured = false;
        var auditId = "A" + Guid.NewGuid().ToString("N")[..8].ToUpperInvariant();
        var prepared = new List<PreparedLanguageIssue>();
        try
        {
            if (scope == "selection")
            {
                selectionObject = GetDocumentSelection(document);
                scopeRangeObject = ((dynamic)selectionObject).Range;
            }
            else if (scope == "document")
            {
                scopeRangeObject = document.Content;
            }
            else
            {
                throw new ArgumentException("scope musi mieć wartość document albo selection.");
            }
            var scopeStart = (int)((dynamic)scopeRangeObject).Start;
            var scopeEnd = (int)((dynamic)scopeRangeObject).End;
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            var number = 0;
            foreach (var issueElement in issuesElement.EnumerateArray())
            {
                number++;
                var original = NormalizeForWord(GetRequiredString(issueElement, "original"));
                var replacement = NormalizeForWord(GetRequiredString(issueElement, "replacement"));
                var category = GetRequiredString(issueElement, "category").Trim().ToLowerInvariant();
                var reason = GetRequiredString(issueElement, "reason").Trim();
                var severity = GetOptionalString(issueElement, "severity", "certain").Trim().ToLowerInvariant();
                var source = GetOptionalString(issueElement, "source", "model").Trim().ToLowerInvariant();
                ValidateLanguageIssueValues(original, replacement, category, reason, severity, source);

                var startArgument = GetOptionalNullableInteger(issueElement, "start", 0, int.MaxValue);
                var endArgument = GetOptionalNullableInteger(issueElement, "end", 0, int.MaxValue);
                if (startArgument.HasValue != endArgument.HasValue)
                    throw new ArgumentException($"Propozycja {number}: podaj jednocześnie start i end albo pomiń oba.");
                int start;
                int end;
                if (startArgument.HasValue)
                {
                    start = startArgument.Value;
                    end = endArgument!.Value;
                }
                else
                {
                    var occurrence = GetOptionalInteger(issueElement, "occurrence", 1, 1, 10_000);
                    var matchCase = GetOptionalBoolean(issueElement, "matchCase", true);
                    var matches = FindNativeTextMatches((object)document, original, matchCase, false, 10_001, 45);
                    if (matches.Count > 10_000) throw new InvalidOperationException($"Propozycja {number}: zbyt wiele trafień.");
                    if (occurrence > matches.Count)
                        throw new InvalidOperationException($"Propozycja {number}: znaleziono tylko {matches.Count} trafień tekstu źródłowego.");
                    var match = matches[occurrence - 1];
                    start = match.Start;
                    end = match.End;
                }
                if (end <= start) throw new ArgumentException($"Propozycja {number}: zakres musi zawierać tekst.");
                if (start < scopeStart || end > scopeEnd)
                    throw new InvalidOperationException($"Propozycja {number}: zakres leży poza wybranym zakresem audytu.");

                object? rangeObject = null;
                try
                {
                    rangeObject = document.Range(start, end);
                    var actual = Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty;
                    if (!string.Equals(actual, original, StringComparison.Ordinal))
                        throw new InvalidOperationException($"Propozycja {number}: tekst na pozycji {start} zmienił się.");
                    if (IsProtectedTextRange(rangeObject))
                        throw new InvalidOperationException($"Propozycja {number}: zakres jest chroniony (pole, równanie, hiperłącze lub kontrolka)." );
                    var originalMarker = ReadLanguageMarker(rangeObject, markerStyle);
                    if (originalMarker < 0)
                        throw new InvalidOperationException($"Propozycja {number}: zakres ma mieszane kolory. Użyj mniejszego, jednolicie sformatowanego zakresu.");
                    prepared.Add(new PreparedLanguageIssue(
                        number,
                        start,
                        end,
                        original,
                        replacement,
                        category,
                        reason,
                        severity,
                        source,
                        FindPageForPosition((object)document, start, totalPages),
                        originalMarker,
                        $"_WLP_{auditId}_{number:D4}"));
                }
                finally { ReleaseCom(rangeObject); }
            }
            var ordered = prepared.OrderBy(item => item.Start).ToArray();
            for (var index = 1; index < ordered.Length; index++)
            {
                if (ordered[index].Start < ordered[index - 1].End)
                    throw new InvalidOperationException($"Propozycje {ordered[index - 1].Number} i {ordered[index].Number} nakładają się.");
            }

            applicationObject = document.Application;
            previousTrackRevisions = Convert.ToBoolean(document.TrackRevisions);
            previousTrackFormatting = Convert.ToBoolean(document.TrackFormatting);
            trackingStateCaptured = true;
            document.TrackRevisions = false;
            document.TrackFormatting = false;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: audyt językowy");
            undoStarted = true;

            foreach (var issue in prepared)
            {
                object? rangeObject = null;
                object? bookmarksObject = null;
                object? bookmarkObject = null;
                try
                {
                    rangeObject = document.Range(issue.Start, issue.End);
                    WriteLanguageMarker(rangeObject, markerStyle, WdColorRed);
                    bookmarksObject = document.Bookmarks;
                    bookmarkObject = ((dynamic)bookmarksObject).Add(issue.BookmarkName, rangeObject);
                    changed = true;
                }
                finally
                {
                    ReleaseCom(bookmarkObject);
                    ReleaseCom(bookmarksObject);
                    ReleaseCom(rangeObject);
                }
            }
            AddLanguageAuditComments((object)document, auditId, commentMode, prepared);

            // Word may restore automatic font colour while comment anchors are
            // created. Reapply the approval marker through the bookmarks, which
            // track the exact ranges even if comment creation adjusts them.
            foreach (var issue in prepared)
            {
                object? rangeObject = null;
                try
                {
                    rangeObject = GetLanguageIssueBookmarkRange((object)document, issue.BookmarkName);
                    WriteLanguageMarker(rangeObject, markerStyle, WdColorRed);
                }
                finally { ReleaseCom(rangeObject); }
            }

            var master = new LanguageAuditMetadata(auditId, DateTime.UtcNow, markerStyle, commentMode, scope, prepared.Count);
            AddDocumentVariable((object)document, LanguageAuditMasterPrefix + auditId, JsonSerializer.Serialize(master));
            foreach (var issue in prepared)
            {
                var metadata = new LanguageIssueMetadata(
                    auditId,
                    issue.Number,
                    issue.BookmarkName,
                    NormalizePageText(issue.Original),
                    NormalizePageText(issue.Replacement),
                    issue.Category,
                    issue.Reason,
                    issue.Severity,
                    issue.Source,
                    issue.Start,
                    issue.End,
                    issue.Page,
                    issue.OriginalMarkerValue);
                AddDocumentVariable(
                    (object)document,
                    LanguageAuditIssueVariableName(auditId, issue.Number),
                    JsonSerializer.Serialize(metadata));
            }

            if (!DocumentVariableExists((object)document, LanguageAuditMasterPrefix + auditId) ||
                prepared.Any(issue => !DocumentBookmarkExists((object)document, issue.BookmarkName) ||
                    !IsLanguageIssueBookmarkMarked((object)document, issue.BookmarkName, markerStyle)))
                throw new InvalidOperationException("Kontrola końcowa nie potwierdziła trwałego zapisu audytu.");

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            document.TrackFormatting = previousTrackFormatting;
            document.TrackRevisions = previousTrackRevisions;
            WordPerformance.Repaginate(document);
            if (shouldSave) document.Save();
            return new
            {
                document = (string)document.Name,
                action = "create_language_audit",
                saved = (bool)document.Saved,
                details = new
                {
                    auditId,
                    issues = prepared.Count,
                    markerStyle,
                    markerColor = "red",
                    commentMode,
                    comments = CountLanguageAuditComments((object)document, auditId),
                    persistedInDocument = true,
                    verified = true,
                    atomicUndoRecord = true,
                    proposals = prepared.Select(issue => new
                    {
                        issue = issue.Number,
                        page = issue.Page,
                        original = NormalizePageText(issue.Original),
                        replacement = NormalizePageText(issue.Replacement),
                        issue.Category,
                        issue.Reason,
                        issue.Severity,
                    }).ToArray(),
                    workflow = LanguageReviewWorkflow(),
                },
            };
        }
        catch (Exception error)
        {
            if (undoStarted)
            {
                try { ((dynamic)undoRecordObject!).EndCustomRecord(); } catch { }
                undoStarted = false;
            }
            var rolledBack = !changed;
            if (changed)
            {
                try { rolledBack = Convert.ToBoolean(document.Undo(1)); } catch { rolledBack = false; }
            }
            if (trackingStateCaptured)
            {
                try { document.TrackFormatting = previousTrackFormatting; } catch { }
                try { document.TrackRevisions = previousTrackRevisions; } catch { }
            }
            if (!rolledBack)
                throw new InvalidOperationException("Nie udało się utworzyć audytu ani potwierdzić automatycznego wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie utworzyć audytu. Operacja została wycofana i dokumentu nie zapisano.", error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
            ReleaseCom(scopeRangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object ListLanguageAudits(dynamic document, JsonElement args)
    {
        var requestedAuditId = GetOptionalNullableString(args, "auditId")?.Trim().ToUpperInvariant();
        var issueOffset = GetOptionalInteger(args, "issueOffset", 0, 0, int.MaxValue);
        var maxIssues = GetOptionalInteger(args, "maxIssues", 500, 1, 500);
        WordPerformance.Repaginate(document);
        var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
        var masters = ReadLanguageAuditMasters((object)document)
            .Where(item => requestedAuditId is null || string.Equals(item.AuditId, requestedAuditId, StringComparison.OrdinalIgnoreCase))
            .ToArray();
        var audits = new List<object>();
        foreach (var master in masters)
        {
            var issues = ReadLanguageAuditIssues((object)document, master.AuditId);
            var snapshots = issues.Select(issue => ReadLanguageIssueSnapshot((object)document, master, issue, totalPages)).ToArray();
            audits.Add(new
            {
                auditId = master.AuditId,
                createdUtc = master.CreatedUtc,
                markerStyle = master.MarkerStyle,
                commentMode = master.CommentMode,
                scope = master.Scope,
                originalIssueCount = master.IssueCount,
                remainingIssueCount = snapshots.Length,
                returnedIssueCount = snapshots.Skip(issueOffset).Take(maxIssues).Count(),
                issueOffset,
                truncated = snapshots.Length - Math.Min(issueOffset, snapshots.Length) > maxIssues,
                nextIssueOffset = snapshots.Length - Math.Min(issueOffset, snapshots.Length) > maxIssues
                    ? (int?)(issueOffset + maxIssues) : null,
                pending = snapshots.Count(item => item.Status == "pending"),
                declinedByRemovedMarker = snapshots.Count(item => item.Status == "declined"),
                stale = snapshots.Count(item => item.Status == "stale"),
                comments = CountLanguageAuditComments((object)document, master.AuditId),
                issues = snapshots.Skip(issueOffset).Take(maxIssues).ToArray(),
            });
        }
        if (requestedAuditId is not null && audits.Count == 0)
            throw new InvalidOperationException($"Nie znaleziono aktywnego audytu {requestedAuditId}.");
        return new
        {
            document = (string)document.Name,
            count = audits.Count,
            audits,
            workflow = LanguageReviewWorkflow(),
        };
    }

    private static object ApplyLanguageFixes(dynamic document, JsonElement args)
    {
        var auditId = ResolveLanguageAuditId((object)document, GetOptionalNullableString(args, "auditId"));
        var issueNumbers = ReadOptionalIntegerSet(args, "issues", 1, 500);
        var trackChanges = GetOptionalBoolean(args, "trackChanges", true);
        var leaveTrackChangesEnabled = GetOptionalBoolean(args, "leaveTrackChangesEnabled", false);
        var finalizeDeclined = GetOptionalBoolean(args, "finalizeDeclined", true);
        var shouldSave = GetOptionalBoolean(args, "save", true);
        var master = ReadLanguageAuditMaster((object)document, auditId);
        var issues = ReadLanguageAuditIssues((object)document, auditId);
        if (issueNumbers is not null)
        {
            var known = issues.Select(item => item.Number).ToHashSet();
            var missing = issueNumbers.Where(number => !known.Contains(number)).OrderBy(number => number).ToArray();
            if (missing.Length > 0)
                throw new ArgumentException($"Audyt {auditId} nie zawiera aktywnych propozycji: {string.Join(", ", missing)}.");
        }
        var candidates = new List<(LanguageIssueMetadata Issue, int Start)>();
        var declined = new List<int>();
        var stale = new List<object>();
        foreach (var issue in issues)
        {
            var state = ReadLanguageIssueState((object)document, master, issue, out var currentStart, out var currentText);
            if (state == "declined")
            {
                declined.Add(issue.Number);
                continue;
            }
            if (state == "stale")
            {
                stale.Add(new { issue = issue.Number, currentStart, currentText });
                continue;
            }
            if (issueNumbers is null || issueNumbers.Contains(issue.Number))
                candidates.Add((issue, currentStart ?? issue.OriginalStart));
        }

        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        var previousTrackRevisions = Convert.ToBoolean(document.TrackRevisions);
        var previousTrackFormatting = Convert.ToBoolean(document.TrackFormatting);
        var previousShowRevisions = Convert.ToBoolean(document.ShowRevisions);
        var revisionsBefore = GetDocumentRevisionCount((object)document);
        var applied = new List<int>();
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: zastosuj korektę językową");
            undoStarted = true;
            document.TrackRevisions = false;
            document.TrackFormatting = false;

            foreach (var candidate in candidates)
            {
                object? rangeObject = null;
                try
                {
                    rangeObject = GetLanguageIssueBookmarkRange((object)document, candidate.Issue.BookmarkName);
                    RestoreLanguageMarker(rangeObject, master.MarkerStyle, candidate.Issue.OriginalMarkerValue);
                    changed = true;
                }
                finally { ReleaseCom(rangeObject); }
            }

            document.TrackRevisions = trackChanges;
            document.ShowRevisions = trackChanges || previousShowRevisions;
            foreach (var candidate in candidates.OrderByDescending(item => item.Start))
            {
                object? rangeObject = null;
                try
                {
                    rangeObject = GetLanguageIssueBookmarkRange((object)document, candidate.Issue.BookmarkName);
                    var current = NormalizePageText(Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty).TrimEnd();
                    if (!string.Equals(current, candidate.Issue.Original, StringComparison.Ordinal))
                        throw new InvalidOperationException($"Propozycja {candidate.Issue.Number}: tekst zmienił się tuż przed zastosowaniem.");
                    ((dynamic)rangeObject).Text = NormalizeForWord(candidate.Issue.Replacement);
                    changed = true;
                    var verified = NormalizePageText(Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty).TrimEnd();
                    if (!string.Equals(verified, candidate.Issue.Replacement, StringComparison.Ordinal))
                        throw new InvalidOperationException($"Propozycja {candidate.Issue.Number}: kontrola końcowa nie potwierdziła zamiany.");
                    applied.Add(candidate.Issue.Number);
                }
                finally { ReleaseCom(rangeObject); }
            }

            document.TrackRevisions = false;
            foreach (var number in applied)
            {
                var issue = issues.First(item => item.Number == number);
                DeleteDocumentBookmark((object)document, issue.BookmarkName);
                DeleteDocumentVariable((object)document, LanguageAuditIssueVariableName(auditId, number));
                changed = true;
            }
            if (finalizeDeclined)
            {
                foreach (var number in declined)
                {
                    var issue = issues.First(item => item.Number == number);
                    DeleteDocumentBookmark((object)document, issue.BookmarkName);
                    DeleteDocumentVariable((object)document, LanguageAuditIssueVariableName(auditId, number));
                    changed = true;
                }
            }

            var remaining = ReadLanguageAuditIssues((object)document, auditId);
            if (remaining.Count == 0)
            {
                DeleteLanguageAuditComments((object)document, auditId);
                DeleteDocumentVariable((object)document, LanguageAuditMasterPrefix + auditId);
                changed = true;
            }
            else if (applied.Count > 0 || (finalizeDeclined && declined.Count > 0))
            {
                RebuildLanguageAuditComments((object)document, master, remaining);
                changed = true;
            }
            var revisionsAfter = GetDocumentRevisionCount((object)document);
            if (trackChanges && applied.Count > 0 && revisionsAfter <= revisionsBefore)
                throw new InvalidOperationException("Word nie utworzył oczekiwanych zarejestrowanych zmian.");

            document.TrackFormatting = previousTrackFormatting;
            document.TrackRevisions = leaveTrackChangesEnabled ? true : previousTrackRevisions;
            document.ShowRevisions = trackChanges || previousShowRevisions;
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();
            return new
            {
                document = (string)document.Name,
                action = "apply_language_fixes",
                saved = (bool)document.Saved,
                details = new
                {
                    auditId,
                    applied,
                    appliedCount = applied.Count,
                    declinedByRemovedMarker = finalizeDeclined ? declined.ToArray() : Array.Empty<int>(),
                    stale,
                    pending = remaining.Select(item => item.Number).ToArray(),
                    auditCompleted = remaining.Count == 0,
                    trackChanges,
                    revisionsCreated = Math.Max(0, revisionsAfter - revisionsBefore),
                    leaveTrackChangesEnabled,
                    oneUndoRecord = true,
                    verified = true,
                    workflow = LanguageReviewWorkflow(),
                },
            };
        }
        catch (Exception error)
        {
            if (undoStarted)
            {
                try { ((dynamic)undoRecordObject!).EndCustomRecord(); } catch { }
                undoStarted = false;
            }
            var rolledBack = !changed;
            if (changed)
            {
                try { rolledBack = Convert.ToBoolean(document.Undo(1)); } catch { rolledBack = false; }
            }
            try { document.TrackFormatting = previousTrackFormatting; } catch { }
            try { document.TrackRevisions = previousTrackRevisions; } catch { }
            try { document.ShowRevisions = previousShowRevisions; } catch { }
            if (!rolledBack)
                throw new InvalidOperationException("Nie udało się zastosować korekty ani potwierdzić automatycznego wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie zastosować korekty. Operacja została wycofana i dokumentu nie zapisano.", error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object ClearLanguageAudit(dynamic document, JsonElement args)
    {
        var auditId = ResolveLanguageAuditId((object)document, GetOptionalNullableString(args, "auditId"));
        var shouldSave = GetOptionalBoolean(args, "save", true);
        var master = ReadLanguageAuditMaster((object)document, auditId);
        var issues = ReadLanguageAuditIssues((object)document, auditId);
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        var previousTrackRevisions = Convert.ToBoolean(document.TrackRevisions);
        var previousTrackFormatting = Convert.ToBoolean(document.TrackFormatting);
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: usuń audyt językowy");
            undoStarted = true;
            document.TrackRevisions = false;
            document.TrackFormatting = false;
            foreach (var issue in issues)
            {
                if (DocumentBookmarkExists((object)document, issue.BookmarkName))
                {
                    object? rangeObject = null;
                    try
                    {
                        rangeObject = GetLanguageIssueBookmarkRange((object)document, issue.BookmarkName);
                        if (IsLanguageMarkerPresent(rangeObject, master.MarkerStyle))
                            RestoreLanguageMarker(rangeObject, master.MarkerStyle, issue.OriginalMarkerValue);
                    }
                    finally { ReleaseCom(rangeObject); }
                    DeleteDocumentBookmark((object)document, issue.BookmarkName);
                }
                DeleteDocumentVariable((object)document, LanguageAuditIssueVariableName(auditId, issue.Number));
                changed = true;
            }
            DeleteLanguageAuditComments((object)document, auditId);
            DeleteDocumentVariable((object)document, LanguageAuditMasterPrefix + auditId);
            changed = true;
            document.TrackFormatting = previousTrackFormatting;
            document.TrackRevisions = previousTrackRevisions;
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();
            return new
            {
                document = (string)document.Name,
                action = "clear_language_audit",
                saved = (bool)document.Saved,
                details = new { auditId, removedIssues = issues.Count, textChanged = false, oneUndoRecord = true },
            };
        }
        catch (Exception error)
        {
            if (undoStarted)
            {
                try { ((dynamic)undoRecordObject!).EndCustomRecord(); } catch { }
                undoStarted = false;
            }
            var rolledBack = !changed;
            if (changed)
            {
                try { rolledBack = Convert.ToBoolean(document.Undo(1)); } catch { rolledBack = false; }
            }
            try { document.TrackFormatting = previousTrackFormatting; } catch { }
            try { document.TrackRevisions = previousTrackRevisions; } catch { }
            if (!rolledBack)
                throw new InvalidOperationException("Nie udało się usunąć audytu ani potwierdzić wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie usunąć audytu. Operacja została wycofana.", error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object LanguageReviewWorkflow() => new
    {
        step1 = "Uruchom audyt: Word i model zbierają propozycje bez zmiany treści.",
        step2 = "Przejrzyj czerwone fragmenty i komentarze w Wordzie.",
        step3 = "Pozostaw czerwony kolor, aby zatwierdzić; usuń go ręcznie, aby odrzucić propozycję.",
        step4 = "Poproś o zastosowanie poprawek. Word Live zmieni tylko nadal czerwone pozycje, z rejestrowaniem zmian i jednym cofnięciem.",
    };

    private static string LanguageAuditCommentMode(string requested, int issueCount) => requested switch
    {
        "none" => "none",
        "per-issue" => "per-issue",
        "per-page" => "per-page",
        "auto" => issueCount <= 12 ? "per-issue" : "per-page",
        _ => throw new ArgumentException("commentMode musi mieć wartość none, per-issue, per-page albo auto."),
    };

    private static void ValidateLanguageIssueValues(
        string original,
        string replacement,
        string category,
        string reason,
        string severity,
        string source)
    {
        if (string.IsNullOrWhiteSpace(original)) throw new ArgumentException("original nie może być pusty.");
        if (string.Equals(original, replacement, StringComparison.Ordinal)) throw new ArgumentException("replacement musi różnić się od original.");
        var categories = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        { "spelling", "missing-letter", "repetition", "grammar", "punctuation", "style", "clarity", "other" };
        if (!categories.Contains(category)) throw new ArgumentException($"Nieobsługiwana kategoria: {category}.");
        if (string.IsNullOrWhiteSpace(reason)) throw new ArgumentException("reason nie może być pusty.");
        if (severity is not ("certain" or "review")) throw new ArgumentException("severity musi mieć wartość certain albo review.");
        if (source is not ("word" or "model")) throw new ArgumentException("source musi mieć wartość word albo model.");
    }

    private static int ReadLanguageMarker(object rangeObject, string markerStyle)
    {
        dynamic range = rangeObject;
        if (markerStyle == "highlight-red") return Convert.ToInt32(range.HighlightColorIndex);
        object? fontObject = null;
        try
        {
            fontObject = range.Font;
            return Convert.ToInt32(((dynamic)fontObject).ColorIndex);
        }
        finally { ReleaseCom(fontObject); }
    }

    private static void WriteLanguageMarker(object rangeObject, string markerStyle, int value)
    {
        dynamic range = rangeObject;
        if (markerStyle == "highlight-red")
        {
            range.HighlightColorIndex = value;
            return;
        }
        object? fontObject = null;
        try
        {
            fontObject = range.Font;
            ((dynamic)fontObject).ColorIndex = value;
        }
        finally { ReleaseCom(fontObject); }
    }

    private static bool IsLanguageMarkerPresent(object rangeObject, string markerStyle) =>
        ReadLanguageMarker(rangeObject, markerStyle) == WdColorRed;

    private static bool IsLanguageIssueBookmarkMarked(
        object documentObject,
        string bookmarkName,
        string markerStyle)
    {
        object? rangeObject = null;
        try
        {
            rangeObject = GetLanguageIssueBookmarkRange(documentObject, bookmarkName);
            return IsLanguageMarkerPresent(rangeObject, markerStyle);
        }
        finally { ReleaseCom(rangeObject); }
    }

    private static void RestoreLanguageMarker(object rangeObject, string markerStyle, int originalValue)
    {
        var fallback = markerStyle == "highlight-red" ? WdNoHighlight : WdProofColorAutomatic;
        WriteLanguageMarker(rangeObject, markerStyle, originalValue < 0 ? fallback : originalValue);
    }

    private static void AddLanguageAuditComments(
        object documentObject,
        string auditId,
        string commentMode,
        IReadOnlyList<PreparedLanguageIssue> issues)
    {
        if (commentMode == "none") return;
        dynamic document = documentObject;
        object? commentsObject = null;
        try
        {
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            if (commentMode == "per-issue")
            {
                foreach (var issue in issues)
                {
                    object? rangeObject = null;
                    object? commentObject = null;
                    try
                    {
                        rangeObject = document.Range(issue.Start, issue.End);
                        commentObject = comments.Add(rangeObject, LanguageIssueCommentText(auditId, issue));
                    }
                    finally
                    {
                        ReleaseCom(commentObject);
                        ReleaseCom(rangeObject);
                    }
                }
                return;
            }
            foreach (var group in issues.GroupBy(issue => issue.Page).OrderBy(group => group.Key))
            {
                var first = group.OrderBy(issue => issue.Start).First();
                object? rangeObject = null;
                object? commentObject = null;
                try
                {
                    rangeObject = document.Range(first.Start, first.End);
                    var lines = group.OrderBy(issue => issue.Number).Select(issue =>
                        $"{issue.Number}. „{NormalizePageText(issue.Original)}” → „{NormalizePageText(issue.Replacement)}” ({issue.Category}): {issue.Reason}");
                    var text = $"[Word Live — audyt {auditId}]\rStrona {group.Key}:\r" + string.Join("\r", lines) +
                               "\r\rPozostaw czerwone oznaczenie, aby zatwierdzić; usuń kolor, aby odrzucić.";
                    commentObject = comments.Add(rangeObject, NormalizeForWord(text));
                }
                finally
                {
                    ReleaseCom(commentObject);
                    ReleaseCom(rangeObject);
                }
            }
        }
        finally { ReleaseCom(commentsObject); }
    }

    private static string LanguageIssueCommentText(string auditId, PreparedLanguageIssue issue) => NormalizeForWord(
        $"[Word Live — audyt {auditId}, propozycja {issue.Number}]\r" +
        $"{issue.Category}: „{NormalizePageText(issue.Original)}” → „{NormalizePageText(issue.Replacement)}”.\r" +
        $"{issue.Reason}\r\rPozostaw czerwone oznaczenie, aby zatwierdzić; usuń kolor, aby odrzucić.");

    private static void AddDocumentVariable(object documentObject, string name, string value)
    {
        dynamic document = documentObject;
        object? variablesObject = null;
        object? variableObject = null;
        try
        {
            variablesObject = document.Variables;
            variableObject = ((dynamic)variablesObject).Add(name, value);
        }
        finally
        {
            ReleaseCom(variableObject);
            ReleaseCom(variablesObject);
        }
    }

    private static bool DocumentVariableExists(object documentObject, string name)
    {
        dynamic document = documentObject;
        object? variablesObject = null;
        try
        {
            variablesObject = document.Variables;
            dynamic variables = variablesObject;
            for (var index = 1; index <= (int)variables.Count; index++)
            {
                object? variableObject = null;
                try
                {
                    variableObject = variables.Item(index);
                    if (string.Equals(Convert.ToString(((dynamic)variableObject).Name), name, StringComparison.OrdinalIgnoreCase)) return true;
                }
                finally { ReleaseCom(variableObject); }
            }
            return false;
        }
        finally { ReleaseCom(variablesObject); }
    }

    private static string? ReadDocumentVariable(object documentObject, string name)
    {
        dynamic document = documentObject;
        object? variablesObject = null;
        object? variableObject = null;
        try
        {
            variablesObject = document.Variables;
            dynamic variables = variablesObject;
            for (var index = 1; index <= (int)variables.Count; index++)
            {
                ReleaseCom(variableObject);
                variableObject = variables.Item(index);
                if (string.Equals(Convert.ToString(((dynamic)variableObject).Name), name, StringComparison.OrdinalIgnoreCase))
                    return Convert.ToString(((dynamic)variableObject).Value);
            }
            return null;
        }
        finally
        {
            ReleaseCom(variableObject);
            ReleaseCom(variablesObject);
        }
    }

    private static void DeleteDocumentVariable(object documentObject, string name)
    {
        dynamic document = documentObject;
        object? variablesObject = null;
        try
        {
            variablesObject = document.Variables;
            dynamic variables = variablesObject;
            for (var index = (int)variables.Count; index >= 1; index--)
            {
                object? variableObject = null;
                try
                {
                    variableObject = variables.Item(index);
                    if (string.Equals(Convert.ToString(((dynamic)variableObject).Name), name, StringComparison.OrdinalIgnoreCase))
                    {
                        ((dynamic)variableObject).Delete();
                        return;
                    }
                }
                finally { ReleaseCom(variableObject); }
            }
        }
        finally { ReleaseCom(variablesObject); }
    }

    private static IReadOnlyList<LanguageAuditMetadata> ReadLanguageAuditMasters(object documentObject)
    {
        dynamic document = documentObject;
        object? variablesObject = null;
        var results = new List<LanguageAuditMetadata>();
        try
        {
            variablesObject = document.Variables;
            dynamic variables = variablesObject;
            for (var index = 1; index <= (int)variables.Count; index++)
            {
                object? variableObject = null;
                try
                {
                    variableObject = variables.Item(index);
                    var name = Convert.ToString(((dynamic)variableObject).Name) ?? string.Empty;
                    if (!name.StartsWith(LanguageAuditMasterPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                    var value = Convert.ToString(((dynamic)variableObject).Value);
                    var metadata = value is null ? null : JsonSerializer.Deserialize<LanguageAuditMetadata>(value);
                    if (metadata is not null) results.Add(metadata);
                }
                finally { ReleaseCom(variableObject); }
            }
            return results.OrderBy(item => item.CreatedUtc).ToArray();
        }
        finally { ReleaseCom(variablesObject); }
    }

    private static LanguageAuditMetadata ReadLanguageAuditMaster(object documentObject, string auditId)
    {
        var value = ReadDocumentVariable(documentObject, LanguageAuditMasterPrefix + auditId) ??
                    throw new InvalidOperationException($"Nie znaleziono aktywnego audytu {auditId}.");
        return JsonSerializer.Deserialize<LanguageAuditMetadata>(value) ??
               throw new InvalidOperationException($"Metadane audytu {auditId} są uszkodzone.");
    }

    private static IReadOnlyList<LanguageIssueMetadata> ReadLanguageAuditIssues(object documentObject, string auditId)
    {
        dynamic document = documentObject;
        object? variablesObject = null;
        var results = new List<LanguageIssueMetadata>();
        var prefix = LanguageAuditIssuePrefix + auditId + "_";
        try
        {
            variablesObject = document.Variables;
            dynamic variables = variablesObject;
            for (var index = 1; index <= (int)variables.Count; index++)
            {
                object? variableObject = null;
                try
                {
                    variableObject = variables.Item(index);
                    var name = Convert.ToString(((dynamic)variableObject).Name) ?? string.Empty;
                    if (!name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
                    var value = Convert.ToString(((dynamic)variableObject).Value);
                    var metadata = value is null ? null : JsonSerializer.Deserialize<LanguageIssueMetadata>(value);
                    if (metadata is not null) results.Add(metadata);
                }
                finally { ReleaseCom(variableObject); }
            }
            return results.OrderBy(item => item.Number).ToArray();
        }
        finally { ReleaseCom(variablesObject); }
    }

    private static LanguageIssueSnapshot ReadLanguageIssueSnapshot(
        object documentObject,
        LanguageAuditMetadata master,
        LanguageIssueMetadata issue,
        int totalPages)
    {
        var status = ReadLanguageIssueState(documentObject, master, issue, out var currentStart, out var currentText);
        return new LanguageIssueSnapshot(
            issue.Number,
            currentStart.HasValue ? FindPageForPosition(documentObject, currentStart.Value, totalPages) : issue.PageAtCreation,
            issue.Original,
            issue.Replacement,
            issue.Category,
            issue.Reason,
            issue.Severity,
            issue.Source,
            currentStart,
            currentText,
            status,
            status == "pending");
    }

    private static string ReadLanguageIssueState(
        object documentObject,
        LanguageAuditMetadata master,
        LanguageIssueMetadata issue,
        out int? currentStart,
        out string? currentText)
    {
        currentStart = null;
        currentText = null;
        if (!DocumentBookmarkExists(documentObject, issue.BookmarkName)) return "stale";
        object? rangeObject = null;
        try
        {
            rangeObject = GetLanguageIssueBookmarkRange(documentObject, issue.BookmarkName);
            currentStart = (int)((dynamic)rangeObject).Start;
            currentText = NormalizePageText(Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty).TrimEnd();
            if (!string.Equals(currentText, issue.Original, StringComparison.Ordinal)) return "stale";
            return IsLanguageMarkerPresent(rangeObject, master.MarkerStyle) ? "pending" : "declined";
        }
        finally { ReleaseCom(rangeObject); }
    }

    private static bool DocumentBookmarkExists(object documentObject, string name)
    {
        dynamic document = documentObject;
        object? bookmarksObject = null;
        try
        {
            bookmarksObject = document.Bookmarks;
            return Convert.ToBoolean(((dynamic)bookmarksObject).Exists(name));
        }
        finally { ReleaseCom(bookmarksObject); }
    }

    private static object GetLanguageIssueBookmarkRange(object documentObject, string name)
    {
        dynamic document = documentObject;
        object? bookmarksObject = null;
        object? bookmarkObject = null;
        try
        {
            bookmarksObject = document.Bookmarks;
            if (!Convert.ToBoolean(((dynamic)bookmarksObject).Exists(name)))
                throw new InvalidOperationException($"Brakuje zakładki audytu {name}.");
            bookmarkObject = ((dynamic)bookmarksObject).Item(name);
            return (object)((dynamic)bookmarkObject).Range;
        }
        finally
        {
            ReleaseCom(bookmarkObject);
            ReleaseCom(bookmarksObject);
        }
    }

    private static void DeleteDocumentBookmark(object documentObject, string name)
    {
        dynamic document = documentObject;
        object? bookmarksObject = null;
        object? bookmarkObject = null;
        try
        {
            bookmarksObject = document.Bookmarks;
            if (!Convert.ToBoolean(((dynamic)bookmarksObject).Exists(name))) return;
            bookmarkObject = ((dynamic)bookmarksObject).Item(name);
            ((dynamic)bookmarkObject).Delete();
        }
        finally
        {
            ReleaseCom(bookmarkObject);
            ReleaseCom(bookmarksObject);
        }
    }

    private static string ResolveLanguageAuditId(object documentObject, string? requested)
    {
        var masters = ReadLanguageAuditMasters(documentObject);
        if (!string.IsNullOrWhiteSpace(requested))
        {
            var normalized = requested.Trim().ToUpperInvariant();
            if (masters.All(item => !string.Equals(item.AuditId, normalized, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException($"Nie znaleziono aktywnego audytu {normalized}.");
            return normalized;
        }
        return masters.Count switch
        {
            0 => throw new InvalidOperationException("Dokument nie ma aktywnego audytu językowego."),
            1 => masters[0].AuditId,
            _ => throw new InvalidOperationException("Dokument ma kilka audytów. Podaj auditId."),
        };
    }

    private static string LanguageAuditIssueVariableName(string auditId, int number) =>
        LanguageAuditIssuePrefix + auditId + "_" + number.ToString("D4");

    private static int CountLanguageAuditComments(object documentObject, string auditId)
    {
        dynamic document = documentObject;
        object? commentsObject = null;
        var count = 0;
        try
        {
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            for (var index = 1; index <= (int)comments.Count; index++)
            {
                object? commentObject = null;
                try
                {
                    commentObject = comments.Item(index);
                    if (ReadCommentBody(commentObject).StartsWith($"[Word Live — audyt {auditId}", StringComparison.Ordinal)) count++;
                }
                finally { ReleaseCom(commentObject); }
            }
            return count;
        }
        finally { ReleaseCom(commentsObject); }
    }

    private static void DeleteLanguageAuditComments(object documentObject, string auditId)
    {
        dynamic document = documentObject;
        object? commentsObject = null;
        try
        {
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            for (var index = (int)comments.Count; index >= 1; index--)
            {
                object? commentObject = null;
                try
                {
                    commentObject = comments.Item(index);
                    if (ReadCommentBody(commentObject).StartsWith($"[Word Live — audyt {auditId}", StringComparison.Ordinal))
                        ((dynamic)commentObject).DeleteRecursively();
                }
                finally { ReleaseCom(commentObject); }
            }
        }
        finally { ReleaseCom(commentsObject); }
    }

    private static void RebuildLanguageAuditComments(
        object documentObject,
        LanguageAuditMetadata master,
        IReadOnlyList<LanguageIssueMetadata> issues)
    {
        DeleteLanguageAuditComments(documentObject, master.AuditId);
        if (master.CommentMode == "none") return;
        var totalPages = GetDocumentPageCount(documentObject, includeFootnotes: true);
        var prepared = new List<PreparedLanguageIssue>();
        foreach (var issue in issues)
        {
            if (!DocumentBookmarkExists(documentObject, issue.BookmarkName)) continue;
            object? rangeObject = null;
            try
            {
                rangeObject = GetLanguageIssueBookmarkRange(documentObject, issue.BookmarkName);
                var start = (int)((dynamic)rangeObject).Start;
                var end = (int)((dynamic)rangeObject).End;
                prepared.Add(new PreparedLanguageIssue(
                    issue.Number,
                    start,
                    end,
                    NormalizeForWord(issue.Original),
                    NormalizeForWord(issue.Replacement),
                    issue.Category,
                    issue.Reason,
                    issue.Severity,
                    issue.Source,
                    FindPageForPosition(documentObject, start, totalPages),
                    issue.OriginalMarkerValue,
                    issue.BookmarkName));
            }
            finally { ReleaseCom(rangeObject); }
        }
        AddLanguageAuditComments(documentObject, master.AuditId, master.CommentMode, prepared);
    }

    private static int GetDocumentRevisionCount(object documentObject)
    {
        object? revisionsObject = null;
        try
        {
            revisionsObject = ((dynamic)documentObject).Revisions;
            return (int)((dynamic)revisionsObject).Count;
        }
        finally { ReleaseCom(revisionsObject); }
    }

    private static HashSet<int>? ReadOptionalIntegerSet(JsonElement args, string name, int minimum, int maximum)
    {
        if (!args.TryGetProperty(name, out var value) || value.ValueKind == JsonValueKind.Null) return null;
        if (value.ValueKind != JsonValueKind.Array) throw new ArgumentException($"{name} musi być tablicą liczb.");
        var results = new HashSet<int>();
        foreach (var item in value.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Number || !item.TryGetInt32(out var number) || number < minimum || number > maximum)
                throw new ArgumentException($"Każdy element {name} musi być liczbą od {minimum} do {maximum}.");
            results.Add(number);
        }
        return results;
    }

    private sealed record NativeProofingResult(
        string Category,
        int Start,
        int End,
        int Page,
        string Text,
        string Context,
        IReadOnlyList<string> Suggestions,
        int? LanguageId,
        bool Protected);

    private sealed record PreparedLanguageIssue(
        int Number,
        int Start,
        int End,
        string Original,
        string Replacement,
        string Category,
        string Reason,
        string Severity,
        string Source,
        int Page,
        int OriginalMarkerValue,
        string BookmarkName);

    private sealed record LanguageAuditMetadata(
        string AuditId,
        DateTime CreatedUtc,
        string MarkerStyle,
        string CommentMode,
        string Scope,
        int IssueCount);

    private sealed record LanguageIssueMetadata(
        string AuditId,
        int Number,
        string BookmarkName,
        string Original,
        string Replacement,
        string Category,
        string Reason,
        string Severity,
        string Source,
        int OriginalStart,
        int OriginalEnd,
        int PageAtCreation,
        int OriginalMarkerValue);

    private sealed record LanguageIssueSnapshot(
        int Issue,
        int Page,
        string Original,
        string Replacement,
        string Category,
        string Reason,
        string Severity,
        string Source,
        int? CurrentStart,
        string? CurrentText,
        string Status,
        bool ApprovedByRedMarker);
}
