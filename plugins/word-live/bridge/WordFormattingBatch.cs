using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private sealed record FontBatchTarget(int Start, int End, string Text,
        Dictionary<string, double> Desired, Dictionary<string, double> Before);

    private static double ReadBatchFont(dynamic font, string name) => name switch
    {
        "bold" => Convert.ToDouble(font.Bold),
        "italic" => Convert.ToDouble(font.Italic),
        "fontSize" => Convert.ToDouble(font.Size),
        "fontColor" => Convert.ToDouble(font.Color),
        "underline" => Convert.ToDouble(font.Underline),
        _ => throw new ArgumentException("Nieobsługiwana właściwość pakietu: " + name),
    };

    private static void WriteBatchFont(dynamic font, string name, double value)
    {
        switch (name)
        {
            case "bold": font.Bold = (int)value; break;
            case "italic": font.Italic = (int)value; break;
            case "fontSize": font.Size = (float)value; break;
            case "fontColor": font.Color = (int)value; break;
            case "underline": font.Underline = (int)value; break;
            default: throw new ArgumentException("Nieobsługiwana właściwość pakietu.");
        }
    }

    private static bool CheckFontBatch(object documentObject, IEnumerable<FontBatchTarget> targets, bool original)
    {
        dynamic document = documentObject;
        foreach (var target in targets)
        {
            object? range = null;
            object? font = null;
            try
            {
                range = document.Range(target.Start, target.End);
                if (!string.Equals(Convert.ToString(((dynamic)range).Text), target.Text, StringComparison.Ordinal)) return false;
                font = ((dynamic)range).Font;
                foreach (var property in original ? target.Before : target.Desired)
                    if (Math.Abs(ReadBatchFont((dynamic)font, property.Key) - property.Value) > 0.01) return false;
            }
            finally { ReleaseCom(font); ReleaseCom(range); }
        }
        return true;
    }

    private static object FormatTextBatch(dynamic document, JsonElement args)
    {
        foreach (var property in args.EnumerateObject())
            if (property.Name is not ("document" or "operations" or "save"))
                throw new ArgumentException("Pakiet dopuszcza tylko document, operations i save.");
        var operations = args.GetProperty("operations");
        if (operations.ValueKind != JsonValueKind.Array || operations.GetArrayLength() is < 1 or > 100)
            throw new ArgumentException("operations musi zawierać od 1 do 100 zakresów.");
        var targets = new List<FontBatchTarget>();
        foreach (var operation in operations.EnumerateArray())
        {
            var start = GetOptionalNullableInteger(operation, "expectedStart", 0, int.MaxValue)
                ?? throw new ArgumentException("Podaj expectedStart.");
            var end = GetOptionalNullableInteger(operation, "expectedEnd", 1, int.MaxValue)
                ?? throw new ArgumentException("Podaj expectedEnd.");
            if (end <= start) throw new ArgumentException("Zakres musi być niepusty.");
            var text = GetRequiredString(operation, "expectedText");
            var desired = new Dictionary<string, double>();
            foreach (var property in operation.EnumerateObject())
            {
                switch (property.Name)
                {
                    case "expectedStart": case "expectedEnd": case "expectedText": break;
                    case "bold": case "italic":
                        desired[property.Name] = GetOptionalBoolean(operation, property.Name, false) ? -1 : 0; break;
                    case "fontSize":
                        var size = GetOptionalNullableDouble(operation, "fontSize", 1, 200)
                            ?? throw new ArgumentException("Podaj rozmiar czcionki.");
                        if (size * 2 != Math.Truncate(size * 2)) throw new ArgumentException("Rozmiar musi być wielokrotnością 0,5 punktu.");
                        desired["fontSize"] = size; break;
                    case "fontColor": desired["fontColor"] = ParseHexColor(GetRequiredString(operation, "fontColor"), "fontColor"); break;
                    case "underline":
                        desired["underline"] = GetRequiredString(operation, "underline") switch
                        { "none" => 0, "single" => 1, "double" => 3, _ => throw new ArgumentException("Nieprawidłowe underline.") };
                        break;
                    default: throw new ArgumentException("Nieobsługiwana właściwość pakietu: " + property.Name);
                }
            }
            if (desired.Count == 0) throw new ArgumentException("Każdy zakres wymaga właściwości formatowania.");
            object? range = null;
            object? font = null;
            try
            {
                range = document.Range(start, end);
                if (!string.Equals(Convert.ToString(((dynamic)range).Text), text, StringComparison.Ordinal) || IsProtectedTextRange(range))
                    throw new InvalidOperationException("Zakres zmienił się lub zawiera chronione elementy. Odczytaj go ponownie.");
                font = ((dynamic)range).Font;
                var before = new Dictionary<string, double>();
                foreach (var key in desired.Keys)
                {
                    before[key] = ReadBatchFont((dynamic)font, key);
                    // Mixed formatting cannot be represented by one scalar rollback snapshot.
                    if (before[key] == WdUndefined) throw new ArgumentException("Podziel zakres o mieszanym formatowaniu na jednorodne fragmenty.");
                }
                targets.Add(new FontBatchTarget(start, end, text, desired, before));
            }
            finally { ReleaseCom(font); ReleaseCom(range); }
        }
        targets = targets.OrderBy(target => target.Start).ToList();
        for (var index = 1; index < targets.Count; index++)
            if (targets[index].Start < targets[index - 1].End) throw new ArgumentException("Zakresy pakietu nakładają się.");
        var edits = targets.Where(target => target.Desired.Any(p => Math.Abs(p.Value - target.Before[p.Key]) > 0.01)).ToArray();
        var documentName = (string)document.Name;
        var save = GetOptionalBoolean(args, "save", true);
        if (edits.Length == 0) return new { document = documentName, action = "format_text", saved = (bool)document.Saved,
            details = new { batch = true, formattedRanges = 0, verified = true, atomicUndoRecord = false } };
        object? application = null;
        object? previous = null;
        object? undo = null;
        var started = false;
        var changed = false;
        try
        {
            application = document.Application;
            previous = ((dynamic)application).ActiveDocument;
            document.Activate();
            if (!CheckFontBatch((object)document, targets, true)) throw new InvalidOperationException("Dokument zmienił się przed formatowaniem.");
            undo = ((dynamic)application).UndoRecord;
            ((dynamic)undo).StartCustomRecord("Word Live: pakiet formatowania");
            started = true;
            foreach (var target in edits)
            {
                object? range = null;
                object? font = null;
                try
                {
                    range = document.Range(target.Start, target.End);
                    if (IsProtectedTextRange(range)) throw new InvalidOperationException("Zakres jest chroniony.");
                    font = ((dynamic)range).Font;
                    foreach (var property in target.Desired)
                    {
                        changed = true;
                        WriteBatchFont((dynamic)font, property.Key, property.Value);
                    }
                }
                finally { ReleaseCom(font); ReleaseCom(range); }
            }
            if (!CheckFontBatch((object)document, targets, false)) throw new InvalidOperationException("Weryfikacja formatowania nie powiodła się.");
            var result = new { document = documentName, action = "format_text", saved = save,
                details = new { batch = true, formattedRanges = edits.Length, verified = true, atomicUndoRecord = true,
                    verificationScope = "target text and requested font properties" } };
            CommitVerifiedEdit(document, undo, ref started, save);
            return result;
        }
        catch (Exception error)
        {
            var restored = RollBackVerifiedEdit(document, undo, ref started, changed);
            try { restored = restored && CheckFontBatch((object)document, targets, true); } catch { restored = false; }
            throw new InvalidOperationException(restored
                ? "Pakiet nie powiódł się; przywrócono i sprawdzono formatowanie. Przy błędzie zapisu sprawdź również plik."
                : "Pakiet nie powiódł się; nie potwierdzono pełnego wycofania. Sprawdź dokument.", error);
        }
        finally
        {
            if (previous is not null) { try { ((dynamic)previous).Activate(); } catch { } }
            ReleaseCom(previous); ReleaseCom(undo); ReleaseCom(application);
        }
    }
}
