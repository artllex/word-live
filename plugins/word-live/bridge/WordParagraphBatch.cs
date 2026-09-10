using System.Text.Json;
using System.Xml.Linq;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private sealed record ParagraphBatchTarget(int Start, int End, string Text, string OriginalXml,
        JsonElement Operation, Dictionary<string, double> Desired, string? StyleName, int? StyleId);

    private static string ParagraphBatchXml(object rangeObject)
    {
        // Only the paragraph content/formatting, not volatile package metadata.
        string source = Convert.ToString(((dynamic)rangeObject).WordOpenXML)!;
        return NormalizeParagraphBatchXml(source);
    }

    private static bool RunParagraphBatchSelfTest()
    {
        const string source = "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body><w:p w:rsidR='1111'><w:pPr><w:jc w:val='left'/></w:pPr><w:r><w:t>text</w:t></w:r></w:p></w:body></w:document>";
        var original = NormalizeParagraphBatchXml(source);
        return original.Length > 0
            && original == NormalizeParagraphBatchXml(source.Replace("1111", "2222"))
            && original != NormalizeParagraphBatchXml(source.Replace(">text<", ">changed<"))
            && original != NormalizeParagraphBatchXml(source.Replace("'left'", "'right'"));
    }

    private static string NormalizeParagraphBatchXml(string source)
    {
        var xml = XDocument.Parse(source);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        // Range.WordOpenXML generates fresh rsid session identifiers on each
        // export. They are not formatting or tracked-change content.
        xml.Descendants().Attributes().Where(a => a.Name.Namespace == w
            && a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).Remove();
        return string.Concat(xml.Descendants(w + "body").Elements(w + "p")
            .Select(p => p.ToString(SaveOptions.DisableFormatting)));
    }

    private static double ReadBatchParagraph(dynamic format, string name) => name switch
    {
        "alignment" => Convert.ToDouble(format.Alignment),
        "lineSpacing" => Convert.ToDouble(format.LineSpacingRule),
        "spaceBeforePt" => Convert.ToDouble(format.SpaceBefore),
        "spaceAfterPt" => Convert.ToDouble(format.SpaceAfter),
        "firstLineIndentCm" => Convert.ToDouble(format.FirstLineIndent),
        "leftIndentCm" => Convert.ToDouble(format.LeftIndent),
        "rightIndentCm" => Convert.ToDouble(format.RightIndent),
        "keepWithNext" => Convert.ToDouble(format.KeepWithNext),
        "keepTogether" => Convert.ToDouble(format.KeepTogether),
        "pageBreakBefore" => Convert.ToDouble(format.PageBreakBefore),
        "widowControl" => Convert.ToDouble(format.WidowControl),
        _ => throw new ArgumentException("Nieobsługiwana właściwość akapitu: " + name),
    };

    private static bool CheckParagraphBatch(object documentObject, IEnumerable<ParagraphBatchTarget> targets, bool original)
    {
        dynamic document = documentObject;
        foreach (var target in targets)
        {
            object? range = null;
            object? format = null;
            object? style = null;
            try
            {
                range = document.Range(target.Start, target.End);
                if (!string.Equals(Convert.ToString(((dynamic)range).Text), target.Text, StringComparison.Ordinal)) return false;
                if (original)
                {
                    if (ParagraphBatchXml(range) != target.OriginalXml) return false;
                }
                else if (target.StyleName is not null)
                {
                    style = ((dynamic)range).Style;
                    if (!string.Equals(Convert.ToString(((dynamic)style).NameLocal), target.StyleName, StringComparison.Ordinal)) return false;
                }
                else
                {
                    format = ((dynamic)range).ParagraphFormat;
                    foreach (var property in target.Desired)
                        // Word stores spacing/indents in twentieths of a point.
                        if (Math.Abs(ReadBatchParagraph((dynamic)format, property.Key) - property.Value) > 0.051) return false;
                }
            }
            finally { ReleaseCom(style); ReleaseCom(format); ReleaseCom(range); }
        }
        return true;
    }

    private static object FormatParagraphBatch(dynamic document, JsonElement args, bool styles)
    {
        foreach (var property in args.EnumerateObject())
            if (property.Name is not ("document" or "operations" or "save"))
                throw new ArgumentException("Pakiet dopuszcza tylko document, operations i save.");
        var operations = args.GetProperty("operations");
        if (operations.ValueKind != JsonValueKind.Array || operations.GetArrayLength() is < 1 or > 100)
            throw new ArgumentException("operations musi zawierać od 1 do 100 akapitów.");
        var targets = new List<ParagraphBatchTarget>();
        var save = GetOptionalBoolean(args, "save", true);
        foreach (var operation in operations.EnumerateArray())
        {
            var start = GetOptionalNullableInteger(operation, "expectedStart", 0, int.MaxValue)
                ?? throw new ArgumentException("Podaj expectedStart.");
            var end = GetOptionalNullableInteger(operation, "expectedEnd", 1, int.MaxValue)
                ?? throw new ArgumentException("Podaj expectedEnd.");
            if (end <= start) throw new ArgumentException("Nieprawidłowy zakres akapitu.");
            var text = GetRequiredString(operation, "expectedText");
            foreach (var property in operation.EnumerateObject())
            {
                if (property.Name is "expectedStart" or "expectedEnd" or "expectedText") continue;
                if (styles ? property.Name is not ("style" or "clearDirectFormatting")
                    : property.Name is not ("alignment" or "lineSpacing" or "spaceBeforePt" or "spaceAfterPt"
                        or "firstLineIndentCm" or "leftIndentCm" or "rightIndentCm"
                        or "keepWithNext" or "keepTogether" or "pageBreakBefore" or "widowControl"))
                    throw new ArgumentException("Nieobsługiwana właściwość pakietu: " + property.Name);
            }
            object? range = null;
            object? paragraphs = null;
            object? paragraph = null;
            object? whole = null;
            object? format = null;
            object? duplicate = null;
            object? styleCollection = null;
            object? style = null;
            try
            {
                range = document.Range(start, end);
                paragraphs = ((dynamic)range).Paragraphs;
                if ((int)((dynamic)paragraphs).Count != 1) throw new ArgumentException("Każda operacja musi obejmować jeden pełny akapit.");
                paragraph = ((dynamic)paragraphs).Item(1);
                whole = ((dynamic)paragraph).Range;
                if ((int)((dynamic)whole).Start != start || (int)((dynamic)whole).End != end
                    || !string.Equals(Convert.ToString(((dynamic)range).Text), text, StringComparison.Ordinal)
                    || IsProtectedTextRange(range))
                    throw new InvalidOperationException("Podaj świeży, pełny i niechroniony akapit wraz ze znakiem końca akapitu.");
                var desired = new Dictionary<string, double>();
                int? styleId = null;
                string? styleName = null;
                if (styles)
                {
                    styleId = BuiltInStyleId(GetRequiredString(operation, "style").Trim().ToLowerInvariant());
                    _ = GetOptionalBoolean(operation, "clearDirectFormatting", true);
                    styleCollection = document.Styles;
                    style = ((dynamic)styleCollection).Item(styleId.Value);
                    styleName = Convert.ToString(((dynamic)style).NameLocal);
                }
                else
                {
                    format = ((dynamic)range).ParagraphFormat;
                    duplicate = ((dynamic)format).Duplicate;
                    var changes = ApplyParagraphProperties((dynamic)duplicate, operation);
                    if (changes.Count == 0) throw new ArgumentException("Podaj właściwości akapitu.");
                    foreach (var key in changes) desired[key] = ReadBatchParagraph((dynamic)duplicate, key);
                }
                var originalXml = ParagraphBatchXml(range);
                if (originalXml.Length == 0) throw new InvalidOperationException("Nie można zapisać migawki akapitu.");
                targets.Add(new ParagraphBatchTarget(start, end, text, originalXml, operation.Clone(), desired, styleName, styleId));
            }
            finally
            {
                ReleaseCom(style); ReleaseCom(styleCollection); ReleaseCom(duplicate); ReleaseCom(format);
                ReleaseCom(whole); ReleaseCom(paragraph); ReleaseCom(paragraphs); ReleaseCom(range);
            }
        }
        targets = targets.OrderBy(target => target.Start).ToList();
        for (var index = 1; index < targets.Count; index++)
            if (targets[index].Start < targets[index - 1].End) throw new ArgumentException("Akapity pakietu nakładają się.");
        var documentName = (string)document.Name;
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
            if (!CheckParagraphBatch((object)document, targets, true))
                throw new InvalidOperationException("Akapit zmienił się przed edycją.");
            undo = ((dynamic)application).UndoRecord;
            ((dynamic)undo).StartCustomRecord(styles ? "Word Live: pakiet stylów" : "Word Live: pakiet akapitów");
            started = true;
            foreach (var target in targets)
            {
                object? range = null;
                object? format = null;
                try
                {
                    range = document.Range(target.Start, target.End);
                    if (!string.Equals(Convert.ToString(((dynamic)range).Text), target.Text, StringComparison.Ordinal)
                        || IsProtectedTextRange(range)) throw new InvalidOperationException("Zakres zmienił się przed edycją.");
                    changed = true;
                    if (styles)
                    {
                        ((dynamic)range).Style = target.StyleId!.Value;
                        if (GetOptionalBoolean(target.Operation, "clearDirectFormatting", true))
                            ResetDirectFormattingCore((dynamic)range);
                    }
                    else
                    {
                        format = ((dynamic)range).ParagraphFormat;
                        ApplyParagraphProperties((dynamic)format, target.Operation);
                    }
                }
                finally { ReleaseCom(format); ReleaseCom(range); }
            }
            if (!CheckParagraphBatch((object)document, targets, false))
                throw new InvalidOperationException("Nie potwierdzono formatowania wszystkich akapitów.");
            var result = new { document = documentName, action = styles ? "apply_style" : "format_paragraphs", saved = save,
                details = new { batch = true, formattedParagraphs = targets.Count, verified = true, atomicUndoRecord = true,
                    verificationScope = styles ? "target text and paragraph style" : "target text and requested paragraph properties" } };
            CommitVerifiedEdit(document, undo, ref started, save);
            return result;
        }
        catch (Exception error)
        {
            var needsUndo = changed;
            try { if (CheckParagraphBatch((object)document, targets, true)) needsUndo = false; } catch { }
            var restored = RollBackVerifiedEdit(document, undo, ref started, needsUndo);
            try { restored = restored && CheckParagraphBatch((object)document, targets, true); } catch { restored = false; }
            throw new InvalidOperationException((restored
                ? "Pakiet nie powiódł się; przywrócenie akapitów potwierdzono. Przy błędzie zapisu sprawdź również plik."
                : "Pakiet nie powiódł się; nie potwierdzono pełnego wycofania. Sprawdź dokument.") + " Przyczyna: " + error.Message, error);
        }
        finally
        {
            if (previous is not null) { try { ((dynamic)previous).Activate(); } catch { } }
            ReleaseCom(previous); ReleaseCom(undo); ReleaseCom(application);
        }
    }
}
