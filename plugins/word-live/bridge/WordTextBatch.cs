using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private sealed record BatchTextEdit(TextMatchSnapshot Target, string Replacement, int InputIndex);

    private static object ReplaceTextBatch(dynamic document, JsonElement args)
    {
        foreach (var key in new[] { "find", "replace", "all", "occurrence", "expectedStart", "expectedCount", "matchCase", "wholeWord" })
            if (args.TryGetProperty(key, out _)) throw new ArgumentException("Nie łącz replacements z parametrami pojedynczej zamiany.");
        var entries = args.GetProperty("replacements");
        if (entries.ValueKind != JsonValueKind.Array || entries.GetArrayLength() < 1 || entries.GetArrayLength() > 100)
            throw new ArgumentException("replacements musi zawierać od 1 do 100 poprawek.");
        var save = GetOptionalBoolean(args, "save", true);
        var edits = new List<BatchTextEdit>();
        var searches = new Dictionary<(string, bool, bool), IReadOnlyList<TextMatchSnapshot>>();
        WordPerformance.Repaginate(document);
        var inputIndex = 0;
        foreach (var item in entries.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object) throw new ArgumentException("Każda poprawka musi być obiektem.");
            var find = NormalizeForWord(GetRequiredString(item, "find"));
            if (find.Length == 0) throw new ArgumentException("find nie może być pusty.");
            var replacement = NormalizeForWord(GetRequiredString(item, "replace"));
            var start = GetRequiredInteger(item, "expectedStart", 0, int.MaxValue);
            var count = GetRequiredInteger(item, "expectedCount", 1, 10000);
            var occurrence = GetOptionalInteger(item, "occurrence", 1, 1, 10000);
            var matchCase = GetOptionalBoolean(item, "matchCase", true);
            var wholeWord = GetOptionalBoolean(item, "wholeWord", false);
            var key = (find, matchCase, wholeWord);
            if (!searches.TryGetValue(key, out var matches))
            {
                matches = FindNativeTextMatches((object)document, find, matchCase, wholeWord, 10001, 0, false);
                searches.Add(key, matches);
            }
            var selected = ResolveTextReplacementTargets(matches, false, occurrence, start, count).Single();
            if (selected.Protected) throw new InvalidOperationException("Poprawka wskazuje chroniony zakres. Pakiet nie został wykonany.");
            edits.Add(new BatchTextEdit(selected, replacement, ++inputIndex));
        }
        edits = edits.OrderBy(edit => edit.Target.Start).ToList();
        for (var i = 1; i < edits.Count; i++)
            if (edits[i].Target.Start < edits[i - 1].Target.End)
                throw new InvalidOperationException("Zakresy poprawek nachodzą na siebie. Pakiet nie został wykonany.");
        edits = edits.Where(edit => !string.Equals(edit.Target.Text, edit.Replacement, StringComparison.Ordinal)).ToList();
        if (edits.Count == 0)
            return new { document = (string)document.Name, action = "replace_text", saved = (bool)document.Saved,
                details = new { replacements = 0, batch = true, verified = true, atomicUndoRecord = false } };
        var originalTargets = edits.Select(edit => edit.Target).ToArray();
        if (!VerifyOriginalTextTargets((object)document, originalTargets))
            throw new InvalidOperationException("Tekst zmienił się podczas przygotowania pakietu.");
        var documentName = (string)document.Name;
        var beforeSaved = (bool)document.Saved;
        var changed = false;
        var undoStarted = false;
        object? application = null;
        object? undo = null;
        object? previouslyActiveDocument = null;
        try
        {
            application = document.Application;
            previouslyActiveDocument = ((dynamic)application).ActiveDocument;
            // Word's application-level custom Undo record must be opened while
            // the edited document is active, even when another tab was selected.
            document.Activate();
            undo = ((dynamic)application).UndoRecord;
            ((dynamic)undo).StartCustomRecord("Word Live: pakiet poprawek tekstu");
            undoStarted = true;
            foreach (var edit in edits.AsEnumerable().Reverse())
            {
                object? range = null;
                try {
                    range = document.Range(edit.Target.Start, edit.Target.End);
                    if (!string.Equals(Convert.ToString(((dynamic)range).Text), edit.Target.Text, StringComparison.Ordinal) || IsProtectedTextRange(range))
                        throw new InvalidOperationException("Zakres zmienił się przed zapisaniem poprawki.");
                    changed = true;
                    ((dynamic)range).Text = edit.Replacement;
                } finally { ReleaseCom(range); }
            }
            var positions = new List<object>();
            var delta = 0;
            foreach (var edit in edits)
            {
                var finalStart = edit.Target.Start + delta;
                object? range = null;
                try {
                    range = document.Range(finalStart, finalStart + edit.Replacement.Length);
                    if (!string.Equals(Convert.ToString(((dynamic)range).Text) ?? "", edit.Replacement, StringComparison.Ordinal))
                        throw new InvalidOperationException("Kontrola końcowa nie potwierdziła poprawki.");
                } finally { ReleaseCom(range); }
                positions.Add(new { index = edit.InputIndex, originalStart = edit.Target.Start, finalStart });
                delta += edit.Replacement.Length - (edit.Target.End - edit.Target.Start);
            }
            // Prepare the response before saving: subsequent formatting/COM reads
            // cannot turn a successful save into a misleading rollback response.
            var result = new {
                document = documentName, action = "replace_text", saved = save || (!changed && beforeSaved),
                details = new { replacements = edits.Count, batch = true, verified = true,
                    nativeWordFind = true, atomicUndoRecord = true, positions },
            };
            CommitVerifiedEdit(document, undo, ref undoStarted, save);
            return result;
        }
        catch (Exception error)
        {
            var restored = false;
            try {
                if (undoStarted) { ((dynamic)undo!).EndCustomRecord(); undoStarted = false; }
                if (!changed) restored = true;
                else {
                    document.Undo(1);
                    restored = VerifyOriginalTextTargets((object)document, originalTargets);
                }
            } catch { restored = false; }
            throw new InvalidOperationException(restored
                ? "Pakiet nie powiódł się; zmiany wycofano i zweryfikowano. Sprawdź stan zapisu, jeśli błąd wystąpił podczas zapisywania."
                : "Pakiet nie powiódł się i nie potwierdzono pełnego wycofania. Sprawdź dokument przed kolejną edycją.", error);
        }
        finally {
            if (previouslyActiveDocument is not null) {
                try { ((dynamic)previouslyActiveDocument).Activate(); } catch { }
            }
            ReleaseCom(previouslyActiveDocument);
            ReleaseCom(undo);
            ReleaseCom(application);
        }
    }
}
